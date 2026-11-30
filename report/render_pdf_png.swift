import PDFKit
import AppKit
let args = CommandLine.arguments
let src = URL(fileURLWithPath: args[1]); let out = URL(fileURLWithPath: args[2])
let scale: CGFloat = 4.0
guard let doc = PDFDocument(url: src), let page = doc.page(at: 0) else { exit(1) }
let box = page.bounds(for: .mediaBox)
let w = Int(box.width*scale), h = Int(box.height*scale)
let rep = NSBitmapImageRep(bitmapDataPlanes: nil, pixelsWide: w, pixelsHigh: h, bitsPerSample: 8, samplesPerPixel: 4, hasAlpha: true, isPlanar: false, colorSpaceName: .deviceRGB, bytesPerRow: 0, bitsPerPixel: 0)!
let ctx = NSGraphicsContext(bitmapImageRep: rep)!
NSGraphicsContext.current = ctx
let cg = ctx.cgContext
cg.setFillColor(NSColor.white.cgColor); cg.fill(CGRect(x:0,y:0,width:w,height:h))
cg.scaleBy(x: scale, y: scale)
page.draw(with: .mediaBox, to: cg)
ctx.flushGraphics()
try! rep.representation(using: .png, properties: [:])!.write(to: out)
