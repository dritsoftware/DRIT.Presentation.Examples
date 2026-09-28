using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Themes.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "Theme settings";
var theme = presentation.ThemeSettings;
Console.WriteLine($"Original theme: {theme.Name}");
Console.WriteLine($"Original accent 1: {theme.Accent1}");
const string requestedThemeName = "UrbanRoute Theme";
const string requestedAccent1 = "2A9D8F";
theme.Name = requestedThemeName;
theme.MajorLatinFont = "Aptos Display";
theme.MinorLatinFont = "Aptos";
theme.Accent1 = requestedAccent1;
theme.Accent2 = "E76F51";

presentation.Save(outputPath);
var loaded = Presentation.Load(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Requested theme: {requestedThemeName}, accent 1: {requestedAccent1}");
Console.WriteLine($"Reloaded theme: {loaded.ThemeSettings.Name}, accent 1: {loaded.ThemeSettings.Accent1}");
Console.WriteLine("Minimal generated packages currently reload the source theme defaults; use a theme fixture for preservation testing.");
