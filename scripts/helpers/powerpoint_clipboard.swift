import AppKit
import Foundation

struct PasteboardSnapshot: Codable {
    let items: [[String: Data]]
}

func fail(_ message: String) -> Never {
    FileHandle.standardError.write(Data((message + "\n").utf8))
    exit(1)
}

guard CommandLine.arguments.count == 3 else {
    fail("usage: powerpoint_clipboard.swift snapshot|write-png|restore <path>")
}

let command = CommandLine.arguments[1]
let path = CommandLine.arguments[2]
let url = URL(fileURLWithPath: path)
let pasteboard = NSPasteboard.general

switch command {
case "snapshot":
    let items: [[String: Data]] = (pasteboard.pasteboardItems ?? []).map { item in
        var stored: [String: Data] = [:]
        for type in item.types {
            if let data = item.data(forType: type) {
                stored[type.rawValue] = data
            }
        }
        return stored
    }
    let encoded = try PropertyListEncoder().encode(PasteboardSnapshot(items: items))
    try encoded.write(to: url, options: Data.WritingOptions.atomic)

case "write-png":
    let candidates: [NSPasteboard.PasteboardType] = [
        .png,
        NSPasteboard.PasteboardType("public.png"),
    ]
    guard let data = candidates.lazy.compactMap({ pasteboard.data(forType: $0) }).first else {
        fail("PowerPoint clipboard does not contain a native PNG representation")
    }
    guard data.starts(with: Data([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])) else {
        fail("PowerPoint clipboard PNG representation has an invalid signature")
    }
    try data.write(to: url, options: Data.WritingOptions.atomic)

case "restore":
    let data = try Data(contentsOf: url)
    let snapshot = try PropertyListDecoder().decode(PasteboardSnapshot.self, from: data)
    let items = snapshot.items.map { stored -> NSPasteboardItem in
        let item = NSPasteboardItem()
        for (rawType, value) in stored {
            item.setData(value, forType: NSPasteboard.PasteboardType(rawType))
        }
        return item
    }
    pasteboard.clearContents()
    if !items.isEmpty && !pasteboard.writeObjects(items) {
        fail("Could not restore the previous clipboard contents")
    }

default:
    fail("unknown command: \(command)")
}
