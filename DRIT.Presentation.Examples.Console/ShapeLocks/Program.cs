using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "ShapeLocks.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var shape = slide.Content.AddShape(
    ShapeType.RoundRect,
    new Position(5, 3, ScreenMeasurementUnit.Centimeter),
    new Size(12, 5, ScreenMeasurementUnit.Centimeter),
    "locked_review_card");
shape.FormattedText.Text = "Review card";
var locks = shape.EnableLocks();
locks.NoMove = true;
locks.NoResize = true;
locks.NoRotate = true;
locks.NoTextEdit = true;
locks.NoChangeShapeType = true;

presentation.Save(outputPath);
var loaded = Presentation.Load(outputPath);
var loadedShape = loaded.Slides[0].Content.Shapes.First(s => s.Name == "locked_review_card");
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Locks enabled: {loadedShape.Locks?.HasAnyLock}");
