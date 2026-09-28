using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Export.Html;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "ConvertToHtml.html");

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "Responsive HTML export";
presentation.SaveAsHtml(outputPath, new HtmlOptions
{
    Responsive = true,
    EmbedImages = true,
    ExportDocumentProperties = true,
    Title = "UrbanRoute briefing"
});
Console.WriteLine($"Saved: {outputPath}");
