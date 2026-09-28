using DRIT.Presentation;
using DRIT.Presentation.Chart;
using DRIT.Presentation.Chart.Office;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;
using System.Linq;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "LineChart.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var chart = (LineChart)slide.Content.AddChart(
    ChartType.Line,
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(21, 12, ScreenMeasurementUnit.Centimeter),
    "quarterly_trend");
chart.SetCategoryLabels("Q1", "Q2", "Q3", "Q4");
chart.AddSeries("Orion", 4200, 5100, 4800, 6300);
chart.AddSeries("Vega", 3900, 4700, 5100, 5900);
chart.Grouping = Grouping.Standard;
chart.AddTitle();
chart.Title.FormattedText.Text = "Quarterly revenue trend";
chart.AddLegend();

var authoredSeriesCount = chart.DataSeries.Count;
presentation.Save(outputPath);
var loadedChart = (LineChart)Presentation.Load(outputPath).Slides[0].Content.Charts.First();
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Authored series: {authoredSeriesCount}, reloaded series: {loadedChart.DataSeries.Count}");
