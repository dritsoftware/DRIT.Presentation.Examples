using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;
using System.Linq;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "GeometryPaths.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var badge = slide.Content.AddShape(
    ShapeType.Rectangle,
    new Position(5, 2, ScreenMeasurementUnit.Centimeter),
    new Size(10, 8, ScreenMeasurementUnit.Centimeter),
    "custom_badge");
var path = new GeometryPath()
    .MoveTo(100, 0)
    .LineTo(190, 70)
    .LineTo(155, 180)
    .LineTo(45, 180)
    .LineTo(10, 70)
    .CloseFigure();
badge.SetGeometryPath(path);
badge.Fill.SolidDrawingColor = DrawingColor.FromHex("#F4A261");
badge.FormattedText.Text = "Custom geometry";

presentation.Save(outputPath);
var loaded = Presentation.Load(outputPath);
var loadedPath = loaded.Slides[0].Content.Shapes.First(s => s.Name == "custom_badge").GetGeometryPaths().First();
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Custom path segments: {loadedPath.Segments.Count}");
