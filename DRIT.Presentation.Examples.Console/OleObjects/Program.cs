using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "OleObjects.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var ole = slide.Content.AddOleObject(
    new Position(4, 2, ScreenMeasurementUnit.Centimeter),
    new Size(14, 8, ScreenMeasurementUnit.Centimeter),
    "metrics_workbook");
ole.ProgId = "Excel.Sheet.12";
ole.DisplayName = "metrics.xlsx";
var workbookBytes = new byte[] { 0x50, 0x4B, 0x03, 0x04, 0x14, 0x00, 0x00, 0x00 };
ole.SetEmbeddedContent(workbookBytes, ".xlsx");

presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"OLE object: {ole.DisplayName} ({ole.ProgId}), bytes={ole.GetEmbeddedBytes().Length}");
