"""Microsoft PowerPoint-native PNG capture for lecture-note selections on macOS."""

from __future__ import annotations

import hashlib
import platform
import shutil
import subprocess
import tempfile
import time
from pathlib import Path

from PIL import Image, UnidentifiedImageError


class PowerPointRenderError(RuntimeError):
    """Raised when PowerPoint cannot provide a faithful selection render."""


_READY_SCRIPT = r'''
on run argv
  set targetName to item 1 of argv
  tell application "System Events"
    if not (exists process "Microsoft PowerPoint") then return "missing"
  end tell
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

  set targetSlide to missing value
  set originalVisibility to {}
  try
    tell application "Microsoft PowerPoint"
      set openNames to name of every presentation
      if openNames does not contain targetName then error "Target presentation is not open"
      set targetPresentation to missing value
      repeat with presentationIndex from 1 to count of openNames
        if item presentationIndex of openNames is targetName then
          set targetPresentation to presentation presentationIndex
          exit repeat
        end if
      end repeat
      if targetPresentation is missing value then error "Target presentation was not resolved"
      set targetSlide to slide targetSlideNumber of targetPresentation
      repeat with shapeIndex from 1 to count of shapes of targetSlide
        set end of originalVisibility to visible of shape shapeIndex of targetSlide
        if selectedIndexes does not contain shapeIndex then ¬
          set visible of shape shapeIndex of targetSlide to false
      end repeat

      activate
      if name of active presentation is not targetName then ¬
        error "Target presentation is not active"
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
        error "PowerPoint did not select the requested slide objects"
      if (count of shapes of shape range of targetSelection) is not (count of selectedIndexes) then ¬
        error "PowerPoint did not select the requested number of slide objects"
      copy shape range (shape range of targetSelection)
      unselect targetSelection
      repeat with shapeIndex from 1 to count of shapes of targetSlide
        set visible of shape shapeIndex of targetSlide to item shapeIndex of originalVisibility
      end repeat
    end tell
    return "copied"
  on error errorMessage number errorNumber
    tell application "Microsoft PowerPoint"
      if targetSlide is not missing value then
        repeat with shapeIndex from 1 to count of originalVisibility
          try
            set visible of shape shapeIndex of targetSlide to item shapeIndex of originalVisibility
          end try
        end repeat
      end if
    end tell
    error errorMessage number errorNumber
  end try
end run
'''

_SAVE_SINGLE_SHAPE_AS_IMAGE_SCRIPT = r'''
on run argv
  set targetName to item 1 of argv
  set targetSlideNumber to (item 2 of argv) as integer
  set targetShapeIndex to (item 3 of argv) as integer
  set outputPath to item 4 of argv
  set outputFile to outputPath
  tell application "Microsoft PowerPoint"
    set openNames to name of every presentation
    if openNames does not contain targetName then error "Target presentation is not open"
    set targetPresentation to missing value
    repeat with presentationIndex from 1 to count of openNames
      if item presentationIndex of openNames is targetName then
        set targetPresentation to presentation presentationIndex
        exit repeat
      end if
    end repeat
    if targetPresentation is missing value then error "Target presentation was not resolved"
    set targetShape to shape targetShapeIndex of slide targetSlideNumber of targetPresentation
    save as picture targetShape picture type save as PNG file file name outputFile
  end tell
  return "saved"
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


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _normalize_powerpoint_image(source: Path, output_png: Path) -> None:
    """Store PowerPoint's exact native raster pixels in the required PNG container."""
    try:
        with Image.open(source) as image:
            image.load()
            if image.format == "PNG":
                shutil.copyfile(source, output_png)
            else:
                image.convert("RGBA").save(output_png, format="PNG")
    except UnidentifiedImageError as exc:
        raise PowerPointRenderError(
            "PowerPoint native Save as Picture returned an unsupported image"
        ) from exc


def _require_powerpoint_toolchain() -> None:
    if platform.system() != "Darwin":
        raise PowerPointRenderError("PowerPoint-native lecture-asset export requires macOS")
    if not Path("/Applications/Microsoft PowerPoint.app").exists():
        raise PowerPointRenderError("Microsoft PowerPoint is not installed in /Applications")
    for executable in ("open", "osascript", "swift"):
        if not shutil.which(executable):
            raise PowerPointRenderError(f"Required executable not found: {executable}")


def export_powerpoint_selection(
    pptx_path: Path,
    *,
    slide: int,
    shape_indices: list[int],
    output_png: Path,
) -> str:
    """Copy requested PowerPoint objects and store their exact appearance as PNG."""
    _require_powerpoint_toolchain()
    pptx_path = Path(pptx_path).resolve()
    output_png = Path(output_png).resolve()
    if not pptx_path.exists():
        raise FileNotFoundError(f"Target PPTX not found: {pptx_path}")
    if not shape_indices:
        raise ValueError("Provide at least one PowerPoint shape index")

    helper = Path(__file__).with_name("powerpoint_clipboard.swift")
    if not helper.exists():
        raise PowerPointRenderError(f"Clipboard helper not found: {helper}")

    source_digest = _sha256(pptx_path)
    output_png.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmpdir:
        scratch = Path(tmpdir)
        snapshot = scratch / "clipboard.plist"
        native_png = scratch / "selection.png"
        module_cache = scratch / "swift-module-cache"
        module_cache.mkdir()
        _run_clipboard_helper(helper, module_cache, "snapshot", snapshot)
        capture_method = "clipboard-png"

        launched = False
        opened = False
        primary_error: BaseException | None = None
        try:
            if _run_applescript(
                _READY_SCRIPT, pptx_path.name, timeout=3
            ) == "ready":
                raise PowerPointRenderError(
                    "Close the target deck in PowerPoint before exporting a lecture asset"
                )
            _run(
                ["open", "-a", "Microsoft PowerPoint", str(pptx_path)],
                timeout=20,
            )
            launched = True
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
                    "PowerPoint did not open the target deck within 60 seconds"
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

            png_deadline = time.monotonic() + 10
            last_png_error: PowerPointRenderError | None = None
            while time.monotonic() < png_deadline:
                try:
                    _run_clipboard_helper(
                        helper, module_cache, "write-png", native_png
                    )
                    break
                except PowerPointRenderError as exc:
                    last_png_error = exc
                    time.sleep(0.2)
            if not native_png.exists() and len(shape_indices) == 1:
                capture_method = "save-as-picture"
                office_sandbox = (
                    Path.home()
                    / "Library"
                    / "Containers"
                    / "com.microsoft.Powerpoint"
                    / "Data"
                )
                if not office_sandbox.is_dir():
                    raise PowerPointRenderError(
                        "Microsoft PowerPoint sandbox folder is unavailable for native "
                        "single-shape image export"
                    )
                with tempfile.TemporaryDirectory(
                    prefix="pptx-to-pypptx-", dir=office_sandbox
                ) as office_tmpdir:
                    powerpoint_image = Path(office_tmpdir) / "selection.png"
                    saved = _run_applescript(
                        _SAVE_SINGLE_SHAPE_AS_IMAGE_SCRIPT,
                        pptx_path.name,
                        str(slide),
                        str(shape_indices[0]),
                        str(powerpoint_image),
                        timeout=30,
                    )
                    if saved != "saved":
                        raise PowerPointRenderError(
                            "PowerPoint did not save the selected shape as a native image"
                        )
                    if not powerpoint_image.exists():
                        raise PowerPointRenderError(
                            "PowerPoint native Save as Picture produced no image"
                        )
                    _normalize_powerpoint_image(powerpoint_image, native_png)
            if not native_png.exists():
                detail = (
                    "PowerPoint clipboard did not provide a native PNG representation; "
                    "the native save-as-picture recovery applies only to a single "
                    "selected shape"
                )
                if last_png_error is not None:
                    raise PowerPointRenderError(detail) from last_png_error
                raise PowerPointRenderError(detail)
            if native_png.read_bytes()[:8] != b"\x89PNG\r\n\x1a\n":
                raise PowerPointRenderError(
                    "PowerPoint native image has an invalid PNG signature"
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

        if _sha256(pptx_path) != source_digest:
            raise PowerPointRenderError(
                "PowerPoint changed the source PPTX during lecture-asset capture"
            )
        shutil.copyfile(native_png, output_png)
        if not output_png.exists():
            raise PowerPointRenderError("PowerPoint native PNG capture produced no file")
    return capture_method
