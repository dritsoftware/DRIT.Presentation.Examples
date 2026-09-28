using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "FindAndReplace.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddTextBox(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(20, 6, ScreenMeasurementUnit.Centimeter),
    "message").Text = "The review team approved the draft. The draft is ready for release.";

var matchesBefore = presentation.FindAll("draft", StringComparison.OrdinalIgnoreCase);
var replacements = presentation.Replace(
    "draft",
    "release brief",
    StringComparison.OrdinalIgnoreCase);
presentation.Save(outputPath);

Console.WriteLine($"Matches before replacement: {matchesBefore.Count}");
Console.WriteLine($"Replacements: {replacements}");
Console.WriteLine($"Saved: {outputPath}");
