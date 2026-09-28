using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;
using DRIT.Presentation.Office.Constraints;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "ShapeEffects.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var effectsShape = slide.Content.AddShape(
    ShapeType.RoundRect,
    new Position(4, 2, ScreenMeasurementUnit.Centimeter),
    new Size(12, 6, ScreenMeasurementUnit.Centimeter),
    "effects_panel");
effectsShape.Fill.SolidDrawingColor = DrawingColor.FromHex("#114B5F");
effectsShape.Line.DrawingColor = DrawingColor.FromHex("#F1F7ED");
effectsShape.Line.WidthPoints = 1.5;
effectsShape.Effects.Shadow.Presets = PresetShadowType.OffsetBottomRight;
effectsShape.Effects.Shadow.Color = DrawingColor.FromHex("#233D4D");
effectsShape.Effects.Shadow.Transparency = 0.25m;
effectsShape.Effects.Glow.DrawingColor = DrawingColor.FromHex("#F4D35E");
effectsShape.Effects.Glow.Size = 4;
effectsShape.Effects.Glow.Transparency = 0.35;
effectsShape.Effects.Reflection.Size = 0.4;
effectsShape.Effects.Reflection.Transparency = 0.5;
effectsShape.Effects.SoftEdges.Size = 1.5;
effectsShape.FormattedText.Text = "A focused review panel";

presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine("Effects: shadow, glow, reflection, and soft edges");
