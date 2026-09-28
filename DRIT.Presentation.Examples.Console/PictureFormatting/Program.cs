using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;
using System.Drawing;
using System.Drawing.Imaging;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var imagePath = Path.Combine(outputDirectory, "formatting_source.png");
var outputPath = Path.Combine(outputDirectory, "PictureFormatting.pptx");

using (var bitmap = new Bitmap(320, 180))
using (var graphics = Graphics.FromImage(bitmap))
{
    graphics.Clear(Color.FromArgb(238, 108, 77));
    using (var pen = new Pen(Color.FromArgb(42, 157, 143), 18))
        graphics.DrawRectangle(pen, 30, 30, 260, 120);
    bitmap.Save(imagePath, System.Drawing.Imaging.ImageFormat.Png);
}

var presentation = new Presentation();
var slide = presentation.AddSlide();
var picture = slide.Content.AddPicture(
    new Position(3, 2, ScreenMeasurementUnit.Centimeter),
    new DRIT.Presentation.Drawing.Size(18, 10, ScreenMeasurementUnit.Centimeter),
    "formatted_picture");
picture.SetImage(imagePath);
picture.LockAspectRatio = true;
picture.RotationAngle = 7;
picture.Picture.CropLeft = 0.05;
picture.Picture.CropRight = 0.05;
picture.Picture.CropTop = 0.08;
picture.Picture.CropBottom = 0.08;
picture.Fill.PictureFill.Stretch.LeftOffset = 0.03;
picture.Fill.PictureFill.Stretch.RightOffset = 0.03;
picture.Fill.PictureFill.Stretch.TopOffset = 0.04;
picture.Fill.PictureFill.Stretch.BottomOffset = 0.04;
picture.Line.DrawingColor = DrawingColor.FromHex("#264653");
picture.Line.WidthPoints = 2;

presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Crop: {picture.Picture.CropLeft:P0} left, {picture.Picture.CropTop:P0} top");
