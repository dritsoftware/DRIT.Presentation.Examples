using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "CharacterFormatting.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var textBox = slide.Content.AddTextBox(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(20, 8, ScreenMeasurementUnit.Centimeter),
    "formatting");
var paragraph = textBox.FormattedText.AddParagraph();
paragraph.AddRun("Bold ").Font.Bold = true;
paragraph.AddRun("italic ").Font.Italic = true;
var underlined = paragraph.AddRun("underlined");
underlined.Font.Underline = UnderlineType.Single;
var accent = paragraph.AddRun(" accent");
accent.Font.Size = 18;
accent.Font.Name = "Arial";
accent.Font.DrawingColor = DrawingColor.Red;
var struck = textBox.FormattedText.AddParagraph().AddRun("Removed from the final wording");
struck.Font.Strikethrough = true;

presentation.Save(outputPath);
var loaded = Presentation.Load(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Text: {loaded.Slides[0].Content.Shapes.OfType<Shape>().First().FormattedText.Text}");
