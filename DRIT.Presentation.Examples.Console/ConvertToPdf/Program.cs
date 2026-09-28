using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Export.Pdf;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "ConvertToPdf.pdf");

var presentation = new Presentation();
for (var index = 1; index <= 2; index++)
{
    var slide = presentation.AddSlide();
    slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = $"PDF export slide {index}";
}
presentation.SaveAsPdf(outputPath, new PdfSaveOptions
{
    Compliance = PdfCompliance.Pdf15,
    IncludeBookmarks = true,
    CopyDocumentProperties = true
});
Console.WriteLine($"Saved: {outputPath}");
