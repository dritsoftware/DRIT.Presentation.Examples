using DRIT.Presentation;
using DRIT.Presentation.Chart;
using DRIT.Presentation.Chart.Office;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;
using System.Drawing;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "ChartFormatting.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var chart = (BarChart)slide.Content.AddChart(
    ChartType.Column,
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new DRIT.Presentation.Drawing.Size(21, 12, ScreenMeasurementUnit.Centimeter),
    "formatted_chart");
chart.SetCategoryLabels("Q1", "Q2", "Q3", "Q4");
chart.AddSeries("Revenue", 4200, 5100, 4800, 6300);
chart.AddTitle();
chart.Title.FormattedText.Text = "Revenue by quarter";
chart.AddLegend();
chart.CategoryAxis.MajorGridLines = new Gridlines();
chart.ValueAxis.MajorGridLines = new Gridlines();
chart.ValueAxis.Minimum = 0;
chart.ValueAxis.Maximum = 7000;
chart.ValueAxis.MajorUnits = 1000;
chart.ValueAxis.NumberFormat = new NumberFormat("#,##0");
chart.ValueAxis.AddTitle();
chart.ValueAxis.Title.FormattedText.Text = "Revenue";

var series = chart.DataSeries[0];
series.Fill.SolidColor = Color.FromArgb(42, 157, 143);
series.Border.Type = LineType.SolidLine;
series.Border.WidthPoints = 1.25;
series.AddDataLabels();
series.DataLabels.ShowValue = true;
series.DataLabels.ShowCategoryName = true;
series.DataPoints[0].Fill.SolidColor = Color.FromArgb(231, 111, 81);
series.DataPoints[0].AddDataLabel().ShowValue = true;

presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine("Applied chart title, legend, axis ranges, gridlines, number format, series, and data-label formatting.");
