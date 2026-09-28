using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "GettingStarted.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var title = slide.Content.AddTextBox(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(20, 4, ScreenMeasurementUnit.Centimeter),
    "title");
title.Text = "Northstar Product Brief";

presentation.Save(outputPath);
var loaded = Presentation.Load(outputPath);

Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Slides: {loaded.Slides.Count}");
Console.WriteLine($"Shapes on first slide: {loaded.Slides[0].Content.Shapes.Count}");
