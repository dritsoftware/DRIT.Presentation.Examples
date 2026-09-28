using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "RightToLeftText.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var textBox = slide.Content.AddTextBox(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(20, 6, ScreenMeasurementUnit.Centimeter),
    "rtl");
var paragraph = textBox.FormattedText.AddParagraph();
paragraph.Format.RightToLeft = true;
paragraph.Format.Alignment = TextAlignType.Right;
paragraph.AddRun("مرحبا بكم في التقرير").Font.Size = 24;

presentation.Save(outputPath);
var loaded = Presentation.Load(outputPath);
var loadedParagraph = loaded.Slides[0].Content.Shapes.OfType<Shape>()
    .First().FormattedText.Paragraphs[0];
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Right-to-left: {loadedParagraph.RightToLeft}");
Console.WriteLine(loadedParagraph.Text);
