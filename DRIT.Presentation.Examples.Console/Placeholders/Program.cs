using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Enumerations;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Placeholders.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide(SlideLayoutType.TitleAndContent);

var effectiveTitle = slide.Content.Shapes
    .OfType<Shape>()
    .First(shape => shape.PlaceholderType == PlaceholderType.Title);
var title = slide.Content.Shapes.MaterializeEffectiveShape(
    effectiveTitle,
    EffectiveShapeField.Text);
title.FormattedText.Text = "Quarterly field report";

var effectiveBody = slide.Content.Shapes
    .OfType<Shape>()
    // the content placeholder of Title and Content has no type of its own: it is an object placeholder, as in PowerPoint
    .First(shape => shape.PlaceholderType == PlaceholderType.Object);
var body = slide.Content.Shapes.MaterializeEffectiveShape(
    effectiveBody,
    EffectiveShapeField.Text);
body.FormattedText.Text = "North region exceeded its target.";

presentation.Save(outputPath);
var loaded = Presentation.Load(outputPath);
Console.WriteLine($"Saved: {outputPath}");
foreach (var shape in loaded.Slides[0].Content.Shapes.OfType<Shape>())
{
    if (shape.PlaceholderType.HasValue)
        Console.WriteLine($"{shape.PlaceholderType}: {shape.FormattedText?.Text}");
}
