using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Export.Image;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var pathPattern = Path.Combine(outputDirectory, "slide-{slide}.png");

var presentation = new Presentation();
for (var index = 1; index <= 2; index++)
{
    var slide = presentation.AddSlide();
    slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = $"Image export slide {index}";
}
presentation.SaveAsImage(pathPattern, new ImageSaveOptions
{
    Format = ImageFormat.Png,
    Width = 1280,
    DpiX = 150,
    DpiY = 150
});
Console.WriteLine($"Saved images using: {pathPattern}");
