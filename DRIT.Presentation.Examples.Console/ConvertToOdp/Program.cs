using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Converted.odp");

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "OpenDocument presentation export";
presentation.Save(outputPath, FormatType.OpenDocumentPresentation);

var loaded = new Presentation(outputPath, FormatType.OpenDocumentPresentation);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Reloaded ODP slides: {loaded.Slides.Count}");
