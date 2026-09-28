using DRIT.Presentation;
using DRIT.Presentation.Chart;
using DRIT.Presentation.Chart.Office;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;
using System.Linq;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var sourcePath = Path.Combine(outputDirectory, "ChartModify.source.pptx");
var outputPath = Path.Combine(outputDirectory, "ChartModify.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var chart = (BarChart)slide.Content.AddChart(
    ChartType.Column,
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(21, 12, ScreenMeasurementUnit.Centimeter),
    "modifiable_chart");
chart.SetCategoryLabels("Q1", "Q2", "Q3", "Q4");
chart.AddSeries("Orion", 4200, 5100, 4800, 6300);
chart.AddTitle();
chart.Title.FormattedText.Text = "Original revenue";
presentation.Save(sourcePath);

var loaded = Presentation.Load(sourcePath);
var loadedChart = (BarChart)loaded.Slides[0].Content.Charts.First();
loadedChart.Title.FormattedText.Text = "Updated revenue";
loadedChart.DataSeries[0].SeriesName = "Updated Orion";
loadedChart.DataSeries[0].SeriesValues = "cache:[5000|6000|7000|8000]";
loadedChart.AddSeries("Vega", 3900, 4700, 5100, 5900);
loaded.Save(outputPath);

var modified = Presentation.Load(outputPath);
var modifiedChart = (BarChart)modified.Slides[0].Content.Charts.First();
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Title: {modifiedChart.Title.FormattedText.Text}");
Console.WriteLine($"Series: {modifiedChart.DataSeries.Count}, first name: {modifiedChart.DataSeries[0].SeriesName}");
