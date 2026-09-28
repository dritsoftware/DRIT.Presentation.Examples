using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
var inputDirectory = Path.Combine(Environment.CurrentDirectory, "In");
Directory.CreateDirectory(outputDirectory);
Directory.CreateDirectory(inputDirectory);
var inputPath = Path.Combine(inputDirectory, "PreservationInput.pptx");
var outputPath = Path.Combine(outputDirectory, "Preservation.pptx");

var source = new Presentation();
var sourceSlide = source.AddSlide();
sourceSlide.Content.AddShape(
    ShapeType.Hexagon,
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(6, 4, ScreenMeasurementUnit.Centimeter),
    "preserved-content").FormattedText.Text = "Original content";
source.Save(inputPath);

var presentation = Presentation.Load(inputPath);
presentation.Slides[0].Content.AddTextBox(
    new Position(10, 2, ScreenMeasurementUnit.Centimeter),
    new Size(8, 4, ScreenMeasurementUnit.Centimeter),
    "new-content").Text = "Added without rebuilding the deck";
presentation.Save(outputPath);

var loaded = Presentation.Load(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Reloaded slides: {loaded.Slides.Count}");
Console.WriteLine($"Reloaded shapes: {loaded.Slides[0].Content.Shapes.Count}");
