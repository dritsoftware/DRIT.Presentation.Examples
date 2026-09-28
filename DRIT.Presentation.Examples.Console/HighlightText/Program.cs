using System.Text.RegularExpressions;
using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "HighlightText.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var textBox = slide.Content.AddTextBox(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(20, 6, ScreenMeasurementUnit.Centimeter),
    "highlights");
textBox.Text = "Important: verify the important deployment settings before publishing.";

var literalMatches = textBox.FormattedText.HighlightText(
    "important",
    DrawingColor.Yellow,
    StringComparison.OrdinalIgnoreCase);
var yearMatches = textBox.FormattedText.HighlightRegex(
    new Regex(@"\b\d{4}\b"),
    DrawingColor.LightGreen);
presentation.Save(outputPath);

Console.WriteLine($"Literal matches highlighted: {literalMatches}");
Console.WriteLine($"Year matches highlighted: {yearMatches}");
Console.WriteLine($"Saved: {outputPath}");
