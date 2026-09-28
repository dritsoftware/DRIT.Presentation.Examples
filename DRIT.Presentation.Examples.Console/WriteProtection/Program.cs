using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var protectedPath = Path.Combine(outputDirectory, "WriteProtected.pptx");
var clearedPath = Path.Combine(outputDirectory, "WriteProtectionCleared.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "Modify protection example";
presentation.ModifyProtection.SetPassword("modify-only-42");
var authoredProtection = presentation.ModifyProtection.HasPassword;
presentation.Save(protectedPath);

var loaded = Presentation.Load(protectedPath);
var wasProtected = loaded.ModifyProtection.HasPassword;
loaded.RemoveWriteProtection();
loaded.Save(clearedPath);

Console.WriteLine($"Saved protected package: {protectedPath}");
Console.WriteLine($"Modify password authored: {authoredProtection}");
Console.WriteLine($"Protection detected after reload: {wasProtected}");
Console.WriteLine("ModifyProtection is currently exposed as a public model but is not serialized for newly generated packages.");
Console.WriteLine($"Saved cleared package: {clearedPath}");
