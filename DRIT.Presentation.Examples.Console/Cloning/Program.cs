using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Cloning.pptx");

var source = new Presentation();
var sourceSlide = source.AddSlide();
sourceSlide.Name = "Research summary";
var sourceText = sourceSlide.Content.AddTextBox(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(18, 4, ScreenMeasurementUnit.Centimeter));
sourceText.Text = "A slide ready for reuse";

var target = new Presentation();
target.AddClone(sourceSlide);
var localClone = target.AddClone(target.Slides[0]);
localClone.Name = "Research summary copy";

target.Save(outputPath);
var loaded = Presentation.Load(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Cloned slides: {loaded.Slides.Count}");
foreach (var slide in loaded.Slides)
    Console.WriteLine($"  {slide.SlideNumber}: {slide.Name}");
