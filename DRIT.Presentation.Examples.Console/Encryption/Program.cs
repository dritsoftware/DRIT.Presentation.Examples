using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Encryption.pptx");
const string password = "Example-password-42";

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "Encrypted presentation";
presentation.Save(outputPath, new PptxSaveOptions
{
    EncryptionMode = PptxEncryptionMode.Ecma376Agile,
    Password = password
});

var loaded = Presentation.Load(outputPath, password);
Console.WriteLine($"Saved encrypted package: {outputPath}");
Console.WriteLine($"Opened with password: {loaded.Slides.Count > 0}");
