using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;
using System.Linq;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "GroupShapes.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddShape(ShapeType.Rectangle, 2, 2, 6, 3, ScreenMeasurementUnit.Centimeter, "group_candidate_one");
slide.Content.AddShape(ShapeType.Ellipse, 10, 2, 6, 3, ScreenMeasurementUnit.Centimeter, "group_candidate_two");
presentation.Save(outputPath);

var loaded = Presentation.Load(outputPath);
var groupCount = loaded.Slides[0].Content.GroupShapes.Count();
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Loaded group shapes: {groupCount}");
Console.WriteLine("The current public API exposes group enumeration but does not expose group creation.");
