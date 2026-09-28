using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "TextCoordinates.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var textBox = slide.Content.AddTextBox(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(20, 6, ScreenMeasurementUnit.Centimeter),
    "geometry");
var paragraph = textBox.FormattedText.AddParagraph();
var run = paragraph.AddRun("Coordinate-aware text");

var runPoint = run.GetCoordinates();
var paragraphRectangle = paragraph.GetRect();
presentation.Save(outputPath);

Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Run origin: {runPoint.X:0.##} x {runPoint.Y:0.##} {runPoint.Unit}");
Console.WriteLine($"Paragraph rectangle: {paragraphRectangle.X:0.##}, {paragraphRectangle.Y:0.##}, {paragraphRectangle.Width:0.##}, {paragraphRectangle.Height:0.##}");
