using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "TextColumns.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var textBox = slide.Content.AddTextBox(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(20, 8, ScreenMeasurementUnit.Centimeter),
    "columns");
textBox.FormattedText.ColumnNumber = 2;
textBox.FormattedText.ColumnSpacing = 18;
textBox.FormattedText.Text = "The first column contains the opening paragraph. The second column is reserved for supporting details.";
presentation.Save(outputPath);

Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Authored columns: {textBox.FormattedText.ColumnNumber}");
Console.WriteLine($"Authored spacing: {textBox.FormattedText.ColumnSpacing} points");
Console.WriteLine("Column settings are demonstrated in memory; public round-trip persistence is not yet verified.");
