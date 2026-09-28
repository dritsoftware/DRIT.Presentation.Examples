using DRIT.Presentation;
using DRIT.Presentation.Animation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;
using System.Drawing;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "MotionPaths.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var waypoint = slide.Content.AddShape(
    ShapeType.Ellipse,
    new Position(3, 3, ScreenMeasurementUnit.Centimeter),
    new DRIT.Presentation.Drawing.Size(3, 3, ScreenMeasurementUnit.Centimeter),
    "moving_waypoint");
waypoint.FormattedText.Text = "Waypoint";

var path = new MotionPath();
path.MoveTo(new PointF(0, 0));
path.LineTo(new PointF(0.35f, 0.1f));
path.CurveTo(new PointF(0.45f, 0.2f), new PointF(0.65f, 0.2f), new PointF(0.8f, 0.35f));
path.End();
var effect = slide.Animation.AddMotionEffect(
    waypoint,
    path,
    EffectTriggerType.OnClick,
    durationMs: 500);

presentation.Save(outputPath);
var reloaded = Presentation.Load(outputPath);
var reloadedEffect = reloaded.Slides[0].Animation[0];
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Motion path commands: {path.Count}");
Console.WriteLine($"Entrance effect created: {effect != null}");
Console.WriteLine("Custom motion-path animation attached: " + (effect.MotionEffect != null));
Console.WriteLine("Reloaded motion path commands: " + ((MotionPath)reloadedEffect.MotionEffect.Path).Count);
