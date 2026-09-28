using System.Text.RegularExpressions;
using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "RegexFindAndReplace.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var textBox = slide.Content.AddTextBox(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(20, 6, ScreenMeasurementUnit.Centimeter),
    "identifiers");
textBox.Text = "Order AB-204 is assigned to team EU-17.";

var identifierPattern = new Regex(@"\b[A-Z]{2}-\d{3}\b");
var matches = textBox.FormattedText.FindAll(identifierPattern);
var replacements = textBox.FormattedText.Replace(identifierPattern, "[hidden-id]");
presentation.Save(outputPath);

Console.WriteLine($"Identifiers found: {matches.Count}");
Console.WriteLine($"Identifiers replaced: {replacements}");
Console.WriteLine($"Saved: {outputPath}");
