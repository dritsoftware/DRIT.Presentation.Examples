using DRIT.Presentation;
using DRIT.Presentation.Chart;
using DRIT.Presentation.Chart.Office;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;
using System.Linq;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "ScatterChart.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var chart = (ScatterChart)slide.Content.AddChart(
    ChartType.Scatter,
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(21, 12, ScreenMeasurementUnit.Centimeter),
    "latency_throughput");
chart.AddSeries(
    "Measured requests",
    "cache:[10|25|40|65|90]",
    "cache:[120|260|430|680|920]");
chart.HorizontalValueAxis.Minimum = 0;
chart.HorizontalValueAxis.Maximum = 100;
chart.VerticalValueAxis.Minimum = 0;
chart.VerticalValueAxis.Maximum = 1000;
chart.VerticalValueAxis.NumberFormat = new NumberFormat("0");
chart.AddTitle();
chart.Title.FormattedText.Text = "Latency versus throughput";

presentation.Save(outputPath);
var loadedChart = (ScatterChart)Presentation.Load(outputPath).Slides[0].Content.Charts.First();
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Scatter series: {loadedChart.DataSeries.Count}");
