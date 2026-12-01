import AppKit

// Draw the same geometry at every macOS icon resolution for crisp small icons.
let destination = URL(fileURLWithPath: CommandLine.arguments[1], isDirectory: true)
func color(_ red: Int, _ green: Int, _ blue: Int) -> NSColor {
    NSColor(srgbRed: CGFloat(red) / 255, green: CGFloat(green) / 255,
            blue: CGFloat(blue) / 255, alpha: 1)
}

func rounded(_ x: CGFloat, _ y: CGFloat, _ w: CGFloat, _ h: CGFloat, _ r: CGFloat) -> NSBezierPath {
    NSBezierPath(roundedRect: NSRect(x: x, y: y, width: w, height: h), xRadius: r, yRadius: r)
}

func draw(size: Int) -> Data {
    let bitmap = NSBitmapImageRep(bitmapDataPlanes: nil, pixelsWide: size, pixelsHigh: size, bitsPerSample: 8,
                                  samplesPerPixel: 4, hasAlpha: true, isPlanar: false, colorSpaceName: .deviceRGB,
                                  bytesPerRow: 0, bitsPerPixel: 0)!
    NSGraphicsContext.saveGraphicsState()
    let graphics = NSGraphicsContext(bitmapImageRep: bitmap)!
    NSGraphicsContext.current = graphics
    let context = graphics.cgContext
    context.clear(CGRect(x: 0, y: 0, width: size, height: size))
    let scale = CGFloat(size) / 1024
    context.scaleBy(x: scale, y: scale)

    let tile = rounded(80, 80, 864, 864, 193)
    context.saveGState()
    context.setShadow(offset: CGSize(width: 0, height: -13), blur: 28,
                      color: color(8, 35, 71).withAlphaComponent(0.35).cgColor)
    color(8, 79, 121).setFill()
    tile.fill()
    context.restoreGState()
    NSGradient(starting: color(16, 151, 160), ending: color(17, 52, 121))!.draw(in: tile, angle: -75)
    color(255, 255, 255).withAlphaComponent(0.24).setStroke()
    tile.lineWidth = 3
    tile.stroke()

    // White archive box with a separate lid and a teal mail-label detail.
    context.saveGState()
    context.setShadow(offset: CGSize(width: 0, height: -12), blur: 20,
                      color: color(10, 41, 76).withAlphaComponent(0.45).cgColor)
    color(231, 247, 250).setFill()
    rounded(281, 292, 462, 290, 48).fill()
    color(255, 255, 255).setFill()
    rounded(247, 597, 530, 111, 34).fill()
    context.restoreGState()

    color(6, 92, 130).setFill()
    rounded(428, 456, 168, 48, 24).fill()
    color(38, 147, 164).setFill()
    rounded(459, 397, 106, 21, 10).fill()

    NSGraphicsContext.restoreGraphicsState()
    return bitmap.representation(using: .png, properties: [:])!
}

for base in [16, 32, 128, 256, 512] {
    for scale in [1, 2] {
        let suffix = scale == 2 ? "@2x" : ""
        let file = destination.appendingPathComponent("icon_\(base)x\(base)\(suffix).png")
        try draw(size: base * scale).write(to: file)
    }
}
