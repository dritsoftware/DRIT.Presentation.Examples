using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Sections.pptx");

var presentation = new Presentation();
var overview = presentation.AddSlide();
overview.Name = "Overview";
var results = presentation.AddSlide();
results.Name = "Results";
var nextSteps = presentation.AddSlide();
nextSteps.Name = "Next steps";

var opening = presentation.Sections.Add("Opening");
opening.AddSlide(overview);
var delivery = presentation.Sections.Add("Delivery");
delivery.AddSlide(results);
delivery.AddSlide(nextSteps);

var overviewBox = overview.Content.AddTextBox(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(18, 4, ScreenMeasurementUnit.Centimeter));
overviewBox.Text = "Program overview";

presentation.Save(outputPath);
var loaded = Presentation.Load(outputPath);
Console.WriteLine($"Saved: {outputPath}");
foreach (var section in loaded.Sections)
    Console.WriteLine($"{section.Name}: {section.SlideCount} slides");
