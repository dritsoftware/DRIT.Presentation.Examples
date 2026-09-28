using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Ink.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var shape = slide.Content.AddShape(
    ShapeType.Rectangle,
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(16, 8, ScreenMeasurementUnit.Centimeter),
    "handwritten_note");
var ink = new Ink();
ink.Brush.Color = DrawingColor.FromHex("#E76F51");
ink.Brush.Size = 3.5;
ink.Brush.Opacity = 0.9;
var trace = new InkTrace { Id = "stroke1" };
trace.AddPoint(20, 20, 0.7);
trace.AddPoint(60, 35, 0.8);
trace.AddPoint(100, 20, 0.7);
ink.Traces.Add(trace);
ink.RebuildXmlContent();
shape.SetInk(ink);

presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Ink attached: {shape.Ink != null}; traces: {ink.Traces.Count}; points: {trace.PointCount}");
