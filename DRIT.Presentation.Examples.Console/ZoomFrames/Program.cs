using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "ZoomFrames.pptx");

var presentation = new Presentation();
var overview = presentation.AddSlide();
var details = presentation.AddSlide();
var appendix = presentation.AddSlide();
var introduction = presentation.Sections.Add("Introduction");
introduction.AddSlide(overview);
var deepDive = presentation.Sections.Add("Deep Dive");
deepDive.AddSlide(details);
deepDive.AddSlide(appendix);

overview.Content.AddSlideZoomFrame(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(5, 3, ScreenMeasurementUnit.Centimeter),
    details,
    "details_zoom");
overview.Content.AddSectionZoomFrame(
    new Position(8, 2, ScreenMeasurementUnit.Centimeter),
    new Size(5, 3, ScreenMeasurementUnit.Centimeter),
    deepDive,
    "deep_dive_zoom");
overview.Content.AddSummaryZoomFrame(
    new Position(14, 2, ScreenMeasurementUnit.Centimeter),
    new Size(5, 3, ScreenMeasurementUnit.Centimeter),
    presentation.Sections,
    "summary_zoom");

presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Sections: {presentation.Sections.Count}, overview drawings: {overview.Content.Drawings.Count}");
