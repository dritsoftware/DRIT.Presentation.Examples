using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Shapes.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var solid = slide.Content.AddShape(
    ShapeType.RoundRect,
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(6, 4, ScreenMeasurementUnit.Centimeter),
    "solid");
solid.Fill.SolidDrawingColor = DrawingColor.FromHex("#167D9A");
solid.FormattedText.Text = "Solid";

var gradient = slide.Content.AddShape(
    ShapeType.Ellipse,
    new Position(10, 2, ScreenMeasurementUnit.Centimeter),
    new Size(6, 4, ScreenMeasurementUnit.Centimeter),
    "gradient");
gradient.Fill.Gradient = new GradientFill();
gradient.Fill.Gradient.GradientStops.Add(0m, DrawingColor.FromHex("#F4B942"));
gradient.Fill.Gradient.GradientStops.Add(1m, DrawingColor.FromHex("#D1495B"));
gradient.RotationAngle = 12;
gradient.FormattedText.Text = "Gradient";

var outline = slide.Content.AddShape(
    ShapeType.Hexagon,
    new Position(18, 2, ScreenMeasurementUnit.Centimeter),
    new Size(5, 4, ScreenMeasurementUnit.Centimeter),
    "outline");
outline.Fill.Type = FillType.NoFill;
outline.Line.DrawingColor = DrawingColor.FromHex("#173F5F");
outline.Line.WidthPoints = 2;
outline.FormattedText.Text = "Outline";

presentation.Save(outputPath);
var loaded = Presentation.Load(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Shapes on first slide: {loaded.Slides[0].Content.Shapes.Count}");
