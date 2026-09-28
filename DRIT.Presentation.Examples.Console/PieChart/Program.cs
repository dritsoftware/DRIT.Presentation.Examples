using DRIT.Presentation;
using DRIT.Presentation.Chart;
using DRIT.Presentation.Chart.Office;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;
using System.Linq;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "PieChart.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var chart = (PieChart)slide.Content.AddChart(
    ChartType.Pie,
    new Position(4, 2, ScreenMeasurementUnit.Centimeter),
    new Size(17, 12, ScreenMeasurementUnit.Centimeter),
    "revenue_share");
chart.SetCategoryLabels("Orion", "Vega", "Lyra", "Nova");
chart.AddSeries("Q4 revenue", 6300, 4200, 3900, 2800);
chart.AngleOfFirstSlice = 35;
chart.PieExplosion = 8;
chart.AddTitle();
chart.Title.FormattedText.Text = "Q4 revenue share";
chart.AddLegend();

presentation.Save(outputPath);
var loadedChart = (PieChart)Presentation.Load(outputPath).Slides[0].Content.Charts.First();
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Slices: {loadedChart.DataSeries[0].SeriesCategories}, first angle: {loadedChart.AngleOfFirstSlice}");
