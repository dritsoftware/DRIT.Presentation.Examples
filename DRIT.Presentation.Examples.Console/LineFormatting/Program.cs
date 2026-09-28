using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "LineFormatting.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var line = slide.Content.Shapes.AddLine(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(18, 0, ScreenMeasurementUnit.Centimeter),
    "delivery_line");
line.Line.DrawingColor = DrawingColor.FromHex("#3A506B");
line.Line.WidthPoints = 4;
line.Line.DashType = DashType.DashDot;
line.Line.CompoundType = CompoundLine.ThickThin;
line.Line.BeginArrowType = ArrowType.OvalArrow;
line.Line.BeginArrowSize = ArrowSize.ArrowSize3;
line.Line.EndArrowType = ArrowType.Arrow;
line.Line.EndArrowSize = ArrowSize.ArrowSize5;

var lowerLine = slide.Content.Shapes.AddLine(
    new Position(2, 5, ScreenMeasurementUnit.Centimeter),
    new Size(18, 0, ScreenMeasurementUnit.Centimeter),
    "review_line");
lowerLine.Line.DrawingColor = DrawingColor.FromHex("#D1495B");
lowerLine.Line.WidthPoints = 2;
lowerLine.Line.DashType = DashType.LongDash;
lowerLine.Line.JoinType = LineJoinType.Round;

presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Line styles: {line.Line.DashType}, {line.Line.CompoundType}");
