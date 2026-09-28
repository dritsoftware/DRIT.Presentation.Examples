using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "VBA.pptm");

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "Macro-enabled presentation";
var module = presentation.VbaProject.Modules.AddModule("RouteMacros");
module.Code = "Sub AnnounceRoute()\r\n    MsgBox \"Route review ready\"\r\nEnd Sub\r\n";
presentation.VbaProject.Description = "Harmless demonstration macro project";
presentation.Save(outputPath);

var loaded = Presentation.Load(outputPath);
var loadedModule = loaded.VbaProject.Modules.FirstOrDefault(item => item.Name == "RouteMacros");
Console.WriteLine($"Saved macro-enabled package: {outputPath}");
Console.WriteLine($"Module: {loadedModule?.Name}; code length: {loadedModule?.Code.Length ?? 0}");
Console.WriteLine("PowerPoint may display a macro security warning when opening the generated PPTM.");
