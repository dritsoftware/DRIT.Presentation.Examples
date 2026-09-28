using DRIT.Presentation;
using DRIT.Presentation.Chart;
using DRIT.Presentation.Chart.Office;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;
using System.Linq;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "BarChart.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var chart = (BarChart)slide.Content.AddChart(
    ChartType.Column,
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(21, 12, ScreenMeasurementUnit.Centimeter),
    "quarterly_revenue");
chart.SetCategoryLabels("Q1", "Q2", "Q3", "Q4");
chart.AddSeries("Orion", 4200, 5100, 4800, 6300);
chart.AddSeries("Vega", 3900, 4700, 5100, 5900);
chart.Grouping = BarGrouping.Clustered;
chart.GapWidth = 120;
chart.AddTitle();
chart.Title.FormattedText.Text = "Quarterly revenue";
chart.AddLegend();

presentation.Save(outputPath);
var loadedChart = (BarChart)Presentation.Load(outputPath).Slides[0].Content.Charts.First();
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Series: {loadedChart.DataSeries.Count}, categories: {loadedChart.DataSeries[0].SeriesCategories}");
