using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "ShapeFills.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var solid = slide.Content.AddShape(ShapeType.Rectangle, 1, 1, 5, 3, ScreenMeasurementUnit.Centimeter, "solid_fill");
solid.Fill.SolidDrawingColor = DrawingColor.FromHex("#247BA0");
solid.FormattedText.Text = "Solid fill";

var gradient = slide.Content.AddShape(ShapeType.RoundRect, 8, 1, 5, 3, ScreenMeasurementUnit.Centimeter, "gradient_fill");
gradient.Fill.Gradient = new GradientFill();
gradient.Fill.Gradient.GradientStops.Add(0m, DrawingColor.FromHex("#F4D35E"));
gradient.Fill.Gradient.GradientStops.Add(1m, DrawingColor.FromHex("#EE964B"));
gradient.FormattedText.Text = "Gradient fill";

var pattern = slide.Content.AddShape(ShapeType.Ellipse, 15, 1, 5, 3, ScreenMeasurementUnit.Centimeter, "pattern_fill");
pattern.Fill.Pattern = new PatternFill
{
    Preset = PatternType.Trellis,
    ForegroundColor = DrawingColor.FromHex("#D1495B"),
    BackgroundColor = DrawingColor.FromHex("#F7F7F2")
};
pattern.FormattedText.Text = "Pattern fill";

presentation.Save(outputPath);
var loaded = Presentation.Load(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Shapes: {loaded.Slides[0].Content.Shapes.Count}");
