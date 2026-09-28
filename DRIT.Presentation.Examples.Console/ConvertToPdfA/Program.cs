using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Export.Pdf;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "ConvertToPdfA.pdf");

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "Archival PDF/A export";
presentation.SaveAsPdf(outputPath, new PdfSaveOptions
{
    Compliance = PdfCompliance.PdfA2b,
    IncludeBookmarks = true,
    CopyDocumentProperties = true
});
Console.WriteLine($"Saved PDF/A-2b: {outputPath}");
