using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Enumerations;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "SlideShow.pptx");

var presentation = new Presentation();
var title = presentation.AddSlide();
title.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "UrbanRoute briefing";
var route = presentation.AddSlide();
route.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "Route review";
var closing = presentation.AddSlide();
closing.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "Next waypoint";

presentation.PresentationSettings.Loop = true;
presentation.PresentationSettings.UseTimings = true;
presentation.PresentationSettings.SlideShowMode = SlideShowType.Browse;
presentation.Properties.Statistics.ReadOnlyRecommended = true;
var customShow = presentation.CustomShows.AddNew("Route briefing");
customShow.Slides.Add(title);
customShow.Slides.Add(route);
presentation.PresentationSettings.ShowCustomShowSlides = true;

presentation.Save(outputPath);
var loaded = Presentation.Load(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Loop: {loaded.PresentationSettings.Loop}, mode: {loaded.PresentationSettings.SlideShowMode}");
Console.WriteLine($"Custom shows: {loaded.CustomShows.Count}, read-only recommendation: {loaded.Properties.Statistics.ReadOnlyRecommended}");
