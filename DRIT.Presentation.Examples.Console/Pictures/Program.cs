using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;
using System.Drawing;
using System.Drawing.Imaging;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var imagePath = Path.Combine(outputDirectory, "original_badge.png");
var outputPath = Path.Combine(outputDirectory, "Pictures.pptx");

using (var bitmap = new Bitmap(320, 180))
using (var graphics = Graphics.FromImage(bitmap))
using (var brush = new SolidBrush(Color.FromArgb(42, 157, 143)))
{
    graphics.Clear(Color.FromArgb(247, 247, 242));
    graphics.FillEllipse(brush, 55, 25, 210, 130);
    bitmap.Save(imagePath, System.Drawing.Imaging.ImageFormat.Png);
}

var presentation = new Presentation();
var slide = presentation.AddSlide();
var picture = slide.Content.AddPicture(
    new Position(3, 2, ScreenMeasurementUnit.Centimeter),
    new DRIT.Presentation.Drawing.Size(18, 10, ScreenMeasurementUnit.Centimeter),
    "badge_picture");
picture.SetImage(imagePath);
picture.Description = "Original generated badge";
picture.Title = "Review badge";

presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Picture metadata: title '{picture.Title}', description '{picture.Description}'");
