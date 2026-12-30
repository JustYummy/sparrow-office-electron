import AppKit
import PDFKit

if CommandLine.arguments.count == 3 && CommandLine.arguments[2] == "--text" {
    guard let pdf = PDFDocument(url:URL(fileURLWithPath: CommandLine.arguments[1])), !pdf.isLocked else { exit(1) }
    print(pdf.string ?? "", terminator:"")
    exit(0)
}
let app = NSApplication.shared
app.setActivationPolicy(.accessory)
guard let document = PDFDocument(url: URL(fileURLWithPath: CommandLine.arguments[1])),
      document.pageCount > 0,
      let job = document.printOperation(for: NSPrintInfo.shared,
                                        scalingMode: .pageScaleDownToFit, autoRotate: true)
else { exit(1) }
job.jobTitle = CommandLine.arguments[2]
job.showsPrintPanel = true
job.showsProgressPanel = true
if CommandLine.arguments.last == "--check" {
    print(document.pageCount)
    exit(0)
}
app.finishLaunching()
app.activate(ignoringOtherApps: true)
print(job.run() ? "printed" : "cancelled")
