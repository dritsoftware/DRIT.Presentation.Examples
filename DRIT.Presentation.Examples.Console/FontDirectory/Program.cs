using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Export.Image;
using DRIT.Presentation.Export.Pdf;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var fontDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Fonts);
var pdfPath = Path.Combine(outputDirectory, "CustomFonts.pdf");
var imagePattern = Path.Combine(outputDirectory, "custom-fonts-{slide}.png");

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "Font directory export";
presentation.SaveAsPdf(pdfPath, new PdfSaveOptions
{
    FontDirectory = fontDirectory,
    FallbackFontName = "Arial"
});
presentation.SaveAsImage(imagePattern, new ImageSaveOptions
{
    Format = DRIT.Presentation.ImageFormat.Png,
    FontDirectory = fontDirectory,
    FallbackFontName = "Arial"
});

Console.WriteLine($"Font directory: {fontDirectory}");
Console.WriteLine($"Saved PDF: {pdfPath}");
Console.WriteLine($"Saved image pattern: {imagePattern}");
