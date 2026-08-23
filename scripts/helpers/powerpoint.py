"""Microsoft PowerPoint-native rendering for lecture-note selections on macOS."""

from __future__ import annotations

import platform
import shutil
import subprocess
import tempfile
import time
from pathlib import Path


class PowerPointRenderError(RuntimeError):
    """Raised when PowerPoint cannot provide a faithful selection render."""


_READY_SCRIPT = r'''
on run argv
  set targetName to item 1 of argv
  tell application "Microsoft PowerPoint" to set openNames to name of every presentation
  if openNames contains targetName then return "ready"
  return "missing"
end run
'''

_SELECT_AND_COPY_SCRIPT = r'''
on run argv
  set targetName to item 1 of argv
  set targetSlideNumber to (item 2 of argv) as integer
  set selectedIndexText to item 3 of argv
  set oldDelimiters to AppleScript's text item delimiters
  set AppleScript's text item delimiters to ","
  set selectedIndexes to {}
  repeat with indexText in text items of selectedIndexText
    set end of selectedIndexes to indexText as integer
  end repeat
  set AppleScript's text item delimiters to oldDelimiters

  tell application "Microsoft PowerPoint"
    set openNames to name of every presentation
    if openNames does not contain targetName then error "Scratch presentation is not open"
    activate
    if name of active presentation is not targetName then error "Scratch presentation is not active"
    set targetSlide to slide targetSlideNumber of active presentation
    repeat with shapeIndex from (count of shapes of targetSlide) to 1 by -1
      if selectedIndexes does not contain shapeIndex then delete shape shapeIndex of targetSlide
    end repeat
    if (count of shapes of targetSlide) is not (count of selectedIndexes) then ¬
      error "PowerPoint did not retain the requested number of slide objects"
    set view type of active window to slide view
    go to slide (view of active window) number targetSlideNumber
  end tell

  delay 0.25
  tell application "System Events"
    tell process "Microsoft PowerPoint"
      keystroke "a" using command down
    end tell
  end tell
  delay 0.25

  tell application "Microsoft PowerPoint"
    set targetSelection to selection of active window
    if selection type of targetSelection is not selection type shapes then ¬
      error "PowerPoint did not select the retained slide objects"
    copy shape range (shape range of targetSelection)
    unselect targetSelection
  end tell
  return "copied"
end run
'''

_CLOSE_SCRIPT = r'''
on run argv
  set targetName to item 1 of argv
  tell application "Microsoft PowerPoint"
    set openNames to name of every presentation
    repeat with presentationIndex from 1 to count of openNames
      if item presentationIndex of openNames is targetName then
        close presentation presentationIndex saving no
        return
      end if
    end repeat
  end tell
end run
'''


def _run(command: list[str], *, timeout: float = 30) -> subprocess.CompletedProcess[str]:
    try:
        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            timeout=timeout,
        )
    except subprocess.TimeoutExpired as exc:
        raise PowerPointRenderError(f"Command timed out: {command[0]}") from exc
    if result.returncode != 0:
        detail = (result.stderr or result.stdout).strip()
        raise PowerPointRenderError(f"{command[0]} failed: {detail or result.returncode}")
    return result


def _run_applescript(script: str, *args: str, timeout: float = 20) -> str:
    result = _run(["osascript", "-e", script, "--", *args], timeout=timeout)
    return result.stdout.strip()


def _run_clipboard_helper(
    helper: Path,
    module_cache: Path,
    command: str,
    path: Path,
) -> None:
    _run(
        [
            "swift",
            "-module-cache-path",
            str(module_cache),
            str(helper),
            command,
            str(path),
        ],
        timeout=45,
    )


def _require_powerpoint_toolchain() -> None:
    if platform.system() != "Darwin":
        raise PowerPointRenderError("PowerPoint-native lecture-asset export requires macOS")
    if not Path("/Applications/Microsoft PowerPoint.app").exists():
        raise PowerPointRenderError("Microsoft PowerPoint is not installed in /Applications")
    for executable in ("open", "osascript", "swift", "pdftocairo"):
        if not shutil.which(executable):
            raise PowerPointRenderError(f"Required executable not found: {executable}")


def export_powerpoint_selection(
    pptx_path: Path,
    *,
    slide: int,
    shape_indices: list[int],
    output_png: Path,
    dpi: int,
) -> None:
    """Have PowerPoint select retained scratch shapes and copy them natively."""
    _require_powerpoint_toolchain()
    pptx_path = Path(pptx_path).resolve()
    output_png = Path(output_png).resolve()
    if not pptx_path.exists():
        raise FileNotFoundError(f"Scratch PPTX not found: {pptx_path}")
    if dpi <= 0:
        raise ValueError("DPI must be positive")
    if not shape_indices:
        raise ValueError("Provide at least one PowerPoint shape index")

    helper = Path(__file__).with_name("powerpoint_clipboard.swift")
    if not helper.exists():
        raise PowerPointRenderError(f"Clipboard helper not found: {helper}")

    output_png.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmpdir:
        scratch = Path(tmpdir)
        snapshot = scratch / "clipboard.plist"
        native_pdf = scratch / "selection.pdf"
        module_cache = scratch / "swift-module-cache"
        module_cache.mkdir()
        _run_clipboard_helper(helper, module_cache, "snapshot", snapshot)

        launched = False
        opened = False
        primary_error: BaseException | None = None
        try:
            _run(
                ["open", "-a", "Microsoft PowerPoint", str(pptx_path)],
                timeout=20,
            )
            launched = True
            time.sleep(1)
            deadline = time.monotonic() + 60
            while time.monotonic() < deadline:
                try:
                    if _run_applescript(
                        _READY_SCRIPT, pptx_path.name, timeout=3
                    ) == "ready":
                        opened = True
                        break
                except PowerPointRenderError:
                    pass
                time.sleep(0.25)
            if not opened:
                raise PowerPointRenderError(
                    "PowerPoint did not open the scratch selection within 60 seconds"
                )

            copied = False
            copy_deadline = time.monotonic() + 20
            last_copy_error: PowerPointRenderError | None = None
            while time.monotonic() < copy_deadline:
                try:
                    if _run_applescript(
                        _SELECT_AND_COPY_SCRIPT,
                        pptx_path.name,
                        str(slide),
                        ",".join(map(str, shape_indices)),
                    ) == "copied":
                        copied = True
                        break
                except PowerPointRenderError as exc:
                    last_copy_error = exc
                time.sleep(0.25)
            if not copied:
                raise last_copy_error or PowerPointRenderError(
                    "PowerPoint did not copy the isolated selection"
                )

            pdf_deadline = time.monotonic() + 10
            last_pdf_error: PowerPointRenderError | None = None
            while time.monotonic() < pdf_deadline:
                try:
                    _run_clipboard_helper(
                        helper, module_cache, "write-pdf", native_pdf
                    )
                    break
                except PowerPointRenderError as exc:
                    last_pdf_error = exc
                    time.sleep(0.2)
            if not native_pdf.exists():
                raise last_pdf_error or PowerPointRenderError(
                    "PowerPoint clipboard did not provide a PDF representation"
                )
        except BaseException as exc:
            primary_error = exc
            raise
        finally:
            if launched:
                try:
                    _run_applescript(_CLOSE_SCRIPT, pptx_path.name, timeout=15)
                except PowerPointRenderError:
                    if primary_error is None:
                        raise
            try:
                _run_clipboard_helper(helper, module_cache, "restore", snapshot)
            except PowerPointRenderError:
                if primary_error is None:
                    raise

        prefix = output_png.with_suffix("")
        _run(
            [
                "pdftocairo",
                "-png",
                "-transp",
                "-singlefile",
                "-r",
                str(dpi),
                str(native_pdf),
                str(prefix),
            ],
            timeout=60,
        )
        if not output_png.exists():
            raise PowerPointRenderError("PowerPoint PDF rasterization produced no PNG")
