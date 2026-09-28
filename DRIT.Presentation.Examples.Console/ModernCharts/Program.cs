using DRIT.Presentation;
using DRIT.Presentation.Chart;
using DRIT.Presentation.Chart.Office;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "ModernCharts.pptx");

var presentation = new Presentation();
var chartTypes = new[]
{
    ChartType.Treemap,
    ChartType.Sunburst,
    ChartType.Waterfall,
    ChartType.Funnel,
    ChartType.Histogram
};
foreach (var chartType in chartTypes)
{
    var slide = presentation.AddSlide();
    slide.Content.AddChart(
        chartType,
        new Position(3, 2, ScreenMeasurementUnit.Centimeter),
        new Size(19, 12, ScreenMeasurementUnit.Centimeter),
        chartType + "_chart");
}
presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine("Constructed treemap, sunburst, waterfall, funnel, and histogram chart types.");
Console.WriteLine("The current public API preserves these modern chart types but does not populate their data.");
