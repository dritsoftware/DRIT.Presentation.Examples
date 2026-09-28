using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Media.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var audio = slide.Content.AddAudio(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(4, 3, ScreenMeasurementUnit.Centimeter),
    "narration_audio");
audio.SetContent(new byte[] { 0x52, 0x49, 0x46, 0x46, 0x00, 0x00, 0x00, 0x00 }, ".wav");
audio.Loop = true;
audio.Rewind = true;
audio.FadeInMilliseconds = 200;
audio.FadeOutMilliseconds = 300;
audio.TrimStartMilliseconds = 500;
audio.TrimEndMilliseconds = 5000;
audio.Bookmarks.Add(2000);

var video = slide.Content.AddVideo(
    new Position(8, 2, ScreenMeasurementUnit.Centimeter),
    new Size(12, 7, ScreenMeasurementUnit.Centimeter),
    "demo_video");
video.SetContent(new byte[] { 0x00, 0x00, 0x00, 0x18, 0x66, 0x74, 0x79, 0x70 }, ".mp4");
video.TrimStartMilliseconds = 500;
video.SetPreviewImage(new byte[] { 0x89, 0x50, 0x4E, 0x47 }, ".png");

presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Media shapes: audio={audio.Kind}, video={video.Kind}");
Console.WriteLine($"Audio bytes: {audio.GetBytes().Length}, video preview bytes: {video.GetPreviewBytes().Length}");
