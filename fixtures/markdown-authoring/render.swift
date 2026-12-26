// Optional macOS generator for the committed synthetic PNG fixtures.
import AppKit

func color(_ rgb: Int) -> NSColor {
    NSColor(srgbRed: CGFloat(rgb >> 16)/255, green: CGFloat(rgb >> 8 & 255)/255,
            blue: CGFloat(rgb & 255)/255, alpha: 1)
}
let navy = 0x112b45, teal = 0x006e67, white = 0xffffff, pale = 0xe5f6f3
func box(_ x:Int,_ y:Int,_ w:Int,_ h:Int,_ c:Int,_ radius:Int=0) {
    color(c).setFill()
    NSBezierPath(roundedRect:NSRect(x:x,y:y,width:w,height:h),
                 xRadius:CGFloat(radius),yRadius:CGFloat(radius)).fill()
}
func label(_ text:String,_ x:Int,_ y:Int,_ size:Int,_ c:Int,_ bold:Bool=false) {
    (text as NSString).draw(at:NSPoint(x:x,y:y), withAttributes:[
        .font:NSFont.systemFont(ofSize:CGFloat(size),weight:bold ? .bold : .regular),
        .foregroundColor:color(c)])
}
func mark(_ x:Int,_ y:Int) {
    for (i,h) in [20,40,60,38,18].enumerated() {
        box(x+12*i,y+30-h/2,8,h,0x49dac2,4)
    }
}
func render(_ name:String,_ width:Int,_ height:Int,_ draw:()->Void) throws {
    let rep=NSBitmapImageRep(bitmapDataPlanes:nil,pixelsWide:width,pixelsHigh:height,
        bitsPerSample:8,samplesPerPixel:4,hasAlpha:true,isPlanar:false,
        colorSpaceName:.deviceRGB,bytesPerRow:0,bitsPerPixel:0)!
    let context=NSGraphicsContext(bitmapImageRep:rep)!
    NSGraphicsContext.saveGraphicsState()
    context.cgContext.translateBy(x:0,y:CGFloat(height))
    context.cgContext.scaleBy(x:1,y:-1)
    NSGraphicsContext.current=NSGraphicsContext(cgContext:context.cgContext,flipped:true)
    draw()
    NSGraphicsContext.restoreGraphicsState()
    let folder=URL(fileURLWithPath:#filePath).deletingLastPathComponent()
    try rep.representation(using:.png,properties:[:])!.write(to:folder.appendingPathComponent("images/"+name+".png"))
}
try render("company-logo",520,140) {
    box(0,0,520,140,navy)
    mark(38,40)
    label("NORTHSTAR",125,36,53,white,true)
}
func screen(_ name:String,_ title:String,_ status:String,_ rows:[(String,String)],_ button:String) throws {
    try render(name,1100,630) {
        box(0,0,1100,630,0xe4ebf0)
        box(3,3,1094,624,white)
        box(0,0,1100,104,navy)
        mark(40,22)
        label("Northstar Relay",122,30,34,white,true)
        label("TRAINING    /    2.4.0",833,38,20,0x90ebde,true)
        label(title,54,148,42,navy,true)
        label(status,890,165,20,teal,true)
        for (i,row) in rows.enumerated() {
            let y=230+i*86
            label(row.0,57,y+14,26,navy)
            box(434,y,608,64,0xeef3f7,8)
            label(row.1,455,y+14,27,navy,true)
        }
        box(52,504,995,2,0xdbe5ec)
        box(853,539,193,63,teal,10)
        label(button,886,554,25,white,true)
    }
}
try screen("sensor-screen","Check the sensor","IN  PROGRESS",
           [("Sensor status","Connected"),("Current reading","42 units"),("Elapsed time","00:15")],"Stop check")
try screen("restore-screen","Restore configuration","COMPLETE",
           [("Release","2.3.0"),("Site profile","Site A"),("Data store","Local")],"    Close")
for config in [false,true] {
    try render(config ? "configuration-screen" : "installation-screen",1100,630) {
        box(0,0,1100,630,0xe4ebf0)
        box(3,3,1094,624,white)
        box(0,0,1100,104,navy)
        mark(40,22)
        label("Northstar Relay",122,30,34,white,true)
        label("TRAINING    /    2.4.0",833,38,20,0x90ebde,true)
        label(config ? "Configure the relay" : "Choose an installation",54,148,42,navy,true)
        label(config ? "STEP  2  OF  2" : "STEP  1  OF  2",890,165,20,teal,true)
        if config {
            for (i,row) in [("Site profile","Site A"),("Sensor input","USB"),("Data store","Local")].enumerated() {
                let y=230+i*86
                label(row.0,57,y+14,26,navy)
                box(434,y,608,64,0xeef3f7,8)
                label(row.1,455,y+14,27,navy,true)
                label("⌄",985,y+8,31,teal)
            }
        } else {
            box(55,230,990,110,teal,12)
            box(58,233,984,104,pale,10)
            box(85,267,32,32,teal,16)
            box(95,277,12,12,white,6)
            label("Local installation",142,247,29,teal,true)
            label("Store training data on this workstation.",142,290,22,navy)
            label("Destination",56,395,25,navy)
            box(270,380,774,65,0xeef3f7,8)
            label(#"C:\Training\Relay"#,293,396,25,navy)
        }
        box(52,504,995,2,0xdbe5ec)
        box(853,539,193,63,teal,10)
        label(config ? "Save" : "Next",918,554,25,white,true)
    }
}
