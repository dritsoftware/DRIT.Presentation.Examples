using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Export.Xps;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "ConvertToXps.xps");

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "XPS export";
var hidden = presentation.AddSlide();
hidden.Hidden = true;

// XPS export takes the same slide selection, notes and font options as PDF export.
presentation.SaveAsXps(outputPath, new XpsSaveOptions { SkipHiddenSlides = true });
Console.WriteLine($"Saved: {outputPath}");
