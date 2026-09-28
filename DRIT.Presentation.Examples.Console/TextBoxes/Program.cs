using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "TextBoxes.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var textBox = slide.Content.AddTextBox(
    ShapeType.RoundRect,
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(20, 8, ScreenMeasurementUnit.Centimeter),
    "brief");

var title = textBox.FormattedText.AddParagraph();
title.Alignment = TextAlignType.Center;
title.AddRun("Product brief").Font.Bold = true;
var body = textBox.FormattedText.AddParagraph();
body.AddRun("A text frame can contain multiple paragraphs and independently formatted runs.");

presentation.Save(outputPath);
var loaded = Presentation.Load(outputPath);
var loadedTextBox = loaded.Slides[0].Content.Shapes.OfType<Shape>().First();
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Paragraphs: {loadedTextBox.FormattedText.Paragraphs.Count}");
Console.WriteLine(loadedTextBox.FormattedText.Text);
