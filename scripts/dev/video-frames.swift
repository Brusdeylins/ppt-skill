/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  dev/video-frames.swift: the frames of a movie PowerPoint exported, for
**  the maintainer's video check (macOS only, AVFoundation and AppKit of
**  the system, no other tool): one PNG every <step> seconds and a contact
**  sheet of them (sheet-NN.png, 4 x 4 frames each, every frame labelled
**  with its time); with <from> and <to> (seconds) only that span, for a
**  closer look at one transition.
**
**  Usage: swift scripts/dev/video-frames.swift <movie> <out-dir> [step [from to]]
*/

import AVFoundation
import AppKit

let args = CommandLine.arguments
guard args.count >= 3 else {
    FileHandle.standardError.write("usage: swift video-frames.swift <movie> <out-dir> [step]\n".data(using: .utf8)!)
    exit(1)
}
let movie = URL(fileURLWithPath: args[1])
let out = URL(fileURLWithPath: args[2])
let step = args.count > 3 ? Double(args[3]) ?? 0.5 : 0.5
let from = args.count > 5 ? Double(args[4]) ?? 0 : 0
try FileManager.default.createDirectory(at: out, withIntermediateDirectories: true)

let asset = AVURLAsset(url: movie)
let seconds = args.count > 5 ? min(Double(args[5]) ?? 0, CMTimeGetSeconds(asset.duration)) : CMTimeGetSeconds(asset.duration)
let generator = AVAssetImageGenerator(asset: asset)
generator.appliesPreferredTrackTransform = true
generator.requestedTimeToleranceBefore = .zero
generator.requestedTimeToleranceAfter = .zero
generator.maximumSize = CGSize(width: 960, height: 540)

/*  the frames, every `step` seconds  */
var frames: [(String, Double)] = []
var t = from
while t < seconds {
    let image = try generator.copyCGImage(at: CMTime(seconds: t, preferredTimescale: 600), actualTime: nil)
    let file = out.appendingPathComponent(String(format: "frame-%06.2f.png", t))
    let rep = NSBitmapImageRep(cgImage: image)
    try rep.representation(using: .png, properties: [:])!.write(to: file)
    frames.append((file.path, t))
    t += step
}

/*  contact sheets of 4 x 4 frames  */
let cols = 4, rows = 4, tw: CGFloat = 480, th: CGFloat = 270, pad: CGFloat = 6, label: CGFloat = 18
for (n, start) in stride(from: 0, to: frames.count, by: cols * rows).enumerated() {
    let page = Array(frames[start..<min(start + cols * rows, frames.count)])
    let width = CGFloat(cols) * (tw + pad) + pad
    let height = CGFloat(rows) * (th + pad + label) + pad
    let sheet = NSImage(size: NSSize(width: width, height: height))
    sheet.lockFocus()
    NSColor.darkGray.set()
    NSRect(x: 0, y: 0, width: width, height: height).fill()
    for (i, frame) in page.enumerated() {
        let x = pad + CGFloat(i % cols) * (tw + pad)
        let y = height - CGFloat(i / cols + 1) * (th + pad + label)
        NSImage(contentsOfFile: frame.0)?.draw(in: NSRect(x: x, y: y, width: tw, height: th))
        (String(format: "%.2f s", frame.1) as NSString).draw(at: NSPoint(x: x, y: y + th + 2),
            withAttributes: [ .foregroundColor: NSColor.white, .font: NSFont.boldSystemFont(ofSize: 13) ])
    }
    sheet.unlockFocus()
    let file = out.appendingPathComponent(String(format: "sheet-%02d.png", n + 1))
    try NSBitmapImageRep(data: sheet.tiffRepresentation!)!.representation(using: .png, properties: [:])!.write(to: file)
}
print("\(frames.count) frames up to \(String(format: "%.1f", seconds)) s in \(out.path)")
