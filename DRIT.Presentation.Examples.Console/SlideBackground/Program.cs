using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;
using System.Drawing;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "SlideBackground.pptx");

var presentation = new Presentation();
var solidSlide = presentation.AddSlide();
solidSlide.Background = new SlideBackground();
solidSlide.Background.Fill.Type = FillType.SolidFill;
solidSlide.Background.Fill.SolidColor = Color.FromArgb(245, 245, 245);

var gradientSlide = presentation.AddSlide();
gradientSlide.Background = new SlideBackground();
var gradient = new GradientFill();
gradient.GradientStops.Add(0, DrawingColor.FromHex("#264653"));
gradient.GradientStops.Add(1, DrawingColor.FromHex("#E9C46A"));
gradientSlide.Background.Fill.Gradient = gradient;

autoText(gradientSlide, "Gradient background");

autoText(solidSlide, "Solid background");

presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Backgrounds: {presentation.Slides.Count} slides configured");

void autoText(Slide slide, string text)
{
    var box = slide.Content.AddTextBox(2, 2, 14, 3, ScreenMeasurementUnit.Centimeter);
    box.Text = text;
}
