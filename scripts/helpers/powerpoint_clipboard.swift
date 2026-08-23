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
    fail("usage: powerpoint_clipboard.swift snapshot|write-pdf|restore <path>")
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

case "write-pdf":
    let candidates: [NSPasteboard.PasteboardType] = [
        .pdf,
        NSPasteboard.PasteboardType("Apple PDF pasteboard type"),
        NSPasteboard.PasteboardType("com.adobe.pdf"),
    ]
    guard let data = candidates.lazy.compactMap({ pasteboard.data(forType: $0) }).first else {
        fail("PowerPoint clipboard does not contain a PDF representation")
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
