using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "SlideSize.pptx");

var presentation = new Presentation();
presentation.SlideSize.SetSize(13.333, 7.5, ScreenMeasurementUnit.Inch);
presentation.AddSlide().Content.AddTextBox(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(18, 4, ScreenMeasurementUnit.Centimeter)).Text = "Widescreen slide";
presentation.Save(outputPath);

var loaded = Presentation.Load(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Size: {loaded.SlideSize.Width[ScreenMeasurementUnit.Inch]:0.###} x {loaded.SlideSize.Height[ScreenMeasurementUnit.Inch]:0.###} inches");
