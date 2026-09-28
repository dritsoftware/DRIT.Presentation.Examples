using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "SmartArt.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var placeholder = slide.Content.AddShape(
    ShapeType.RoundRect,
    new Position(3, 2, ScreenMeasurementUnit.Centimeter),
    new Size(18, 8, ScreenMeasurementUnit.Centimeter),
    "smartart_fixture_placeholder");
placeholder.FormattedText.Text = "SmartArt inspection requires an authored SmartArt fixture.";
presentation.Save(outputPath);

var loaded = Presentation.Load(outputPath);
var smartArtCount = loaded.Slides.SelectMany(item => item.Content.Shapes).Count(item => item.IsSmartArt);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"SmartArt shapes found: {smartArtCount}");
Console.WriteLine("Load an original SmartArt package through In/SmartArt.pptx to inspect nodes and child nodes.");
