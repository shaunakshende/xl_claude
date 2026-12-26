// Turns the logo into a picture for the app icon. Usage: swift icon.swift logo.svg out.png
import AppKit

let size = 1024
let bitmap = NSBitmapImageRep(bitmapDataPlanes: nil, pixelsWide: size, pixelsHigh: size, bitsPerSample: 8, samplesPerPixel: 4,
                              hasAlpha: true, isPlanar: false, colorSpaceName: .deviceRGB, bytesPerRow: 0, bitsPerPixel: 0)!
NSGraphicsContext.current = NSGraphicsContext(bitmapImageRep: bitmap)
guard let logo = NSImage(contentsOfFile: CommandLine.arguments[1]), logo.isValid else { fatalError("Can't read the logo.") }
logo.draw(in: NSRect(x: 0, y: 0, width: size, height: size))
try bitmap.representation(using: .png, properties: [:])!.write(to: URL(fileURLWithPath: CommandLine.arguments[2]))
