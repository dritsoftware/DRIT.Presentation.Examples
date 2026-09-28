using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
var inputDirectory = Path.Combine(Environment.CurrentDirectory, "In");
Directory.CreateDirectory(outputDirectory);
Directory.CreateDirectory(inputDirectory);
var inputPath = Path.Combine(inputDirectory, "TemplatesInput.pptx");
var outputPath = Path.Combine(outputDirectory, "Templates.pptx");

var template = new Presentation();
var slide = template.AddSlide();
slide.Content.AddTextBox(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(18, 4, ScreenMeasurementUnit.Centimeter),
    "template-text").Text = "[[REPORT_TITLE]]";
template.Save(inputPath);

var presentation = Presentation.Load(inputPath);
var replacements = presentation.Slides[0].Replace(
    "[[REPORT_TITLE]]",
    "Operations review",
    StringComparison.Ordinal);
presentation.Save(outputPath);

var loaded = Presentation.Load(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Replacements: {replacements}");
Console.WriteLine($"Text: {loaded.Slides[0].Content.Shapes.OfType<Shape>().First().FormattedText.Text}");
