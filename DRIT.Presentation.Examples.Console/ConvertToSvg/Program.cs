using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Export.Svg;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var pathPattern = Path.Combine(outputDirectory, "slide-{slide}.svg");

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "SVG export";
presentation.SaveAsSvg(pathPattern, new SvgOptions
{
    TextMode = SvgTextMode.Text,
    EmbedImages = true,
    Indent = true
});
Console.WriteLine($"Saved SVG files using: {pathPattern}");
