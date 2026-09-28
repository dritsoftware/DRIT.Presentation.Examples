using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Shape3D.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var cube = slide.Content.AddShape(
    ShapeType.Cube,
    new Position(6, 2, ScreenMeasurementUnit.Centimeter),
    new Size(10, 7, ScreenMeasurementUnit.Centimeter),
    "three_d_cube");
cube.Fill.SolidDrawingColor = DrawingColor.FromHex("#2A9D8F");
cube.Effects.ThreeDRotation.Preset = PresetCameraType.IsometricTopUp;
cube.Effects.ThreeDRotation.XRotation = 18;
cube.Effects.ThreeDRotation.YRotation = 24;
cube.Effects.ThreeDFormat.Material = PresetMaterialType.Metal;
cube.Effects.ThreeDFormat.Lighting = LightRigType.ThreePt;
cube.Effects.ThreeDFormat.LightingAngle = 45;
cube.Effects.ThreeDFormat.TopBevel.Preset = BevelPresetType.Circle;
cube.Effects.ThreeDFormat.TopBevel.Width = 4;
cube.Effects.ThreeDFormat.TopBevel.Height = 3;
cube.FormattedText.Text = "Quarterly model";

presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Camera: {cube.Effects.ThreeDRotation.Preset}");
