using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "ParagraphFormatting.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var textBox = slide.Content.AddTextBox(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(20, 10, ScreenMeasurementUnit.Centimeter),
    "agenda");

var heading = textBox.FormattedText.AddParagraph();
heading.Alignment = TextAlignType.Center;
heading.SpacingAfterPoints = 12;
heading.AddRun("Delivery agenda").Font.Bold = true;

var item = textBox.FormattedText.AddParagraph();
item.Bullet = new DrawingTextBullet { HasBullet = true, Character = '*' };
item.LineSpacing = LineSpacing.Single;
item.AddRun("Confirm the release candidate");

var finalItem = textBox.FormattedText.AddParagraph();
finalItem.Bullet = new DrawingTextBullet { HasBullet = true, Character = '*' };
finalItem.LineSpacing = LineSpacing.Double;
finalItem.AddRun("Publish the customer update");

presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Paragraphs: {textBox.FormattedText.Paragraphs.Count}");
