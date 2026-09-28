using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Connectors.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var source = slide.Content.AddShape(ShapeType.Ellipse, 2, 3, 4, 3, ScreenMeasurementUnit.Centimeter, "source_stage");
source.FormattedText.Text = "Draft";
var target = slide.Content.AddShape(ShapeType.RoundRect, 14, 3, 4, 3, ScreenMeasurementUnit.Centimeter, "target_stage");
target.FormattedText.Text = "Approved";

var connector = slide.Content.AddConnector(
    new Position(6, 4, ScreenMeasurementUnit.Centimeter),
    new Size(8, 1, ScreenMeasurementUnit.Centimeter),
    "stage_connector");
connector.ShapeType = ShapeType.BentConnector2;
connector.Connection.StartShapeId = source.Id;
connector.Connection.EndShapeId = target.Id;
connector.Line.DrawingColor = DrawingColor.FromHex("#E76F51");
connector.Line.WidthPoints = 2;
connector.Line.EndArrowType = ArrowType.Arrow;

presentation.Save(outputPath);
var loaded = Presentation.Load(outputPath);
var loadedConnector = loaded.Slides[0].Content.Shapes.GetConnector("stage_connector");
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Connection: {loadedConnector.Connection.StartShapeId} -> {loadedConnector.Connection.EndShapeId}");
