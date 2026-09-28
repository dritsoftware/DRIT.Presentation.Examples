using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "UnitConversion.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var position = new Position(2, 1, ScreenMeasurementUnit.Centimeter);
var size = new Size(12, 4, ScreenMeasurementUnit.Centimeter);
slide.Content.AddTextBox(position, size, "measurement").Text = "Measurements authored in centimeters";

Console.WriteLine($"Position: {position.X[ScreenMeasurementUnit.Point]:0.##} x {position.Y[ScreenMeasurementUnit.Point]:0.##} points");
Console.WriteLine($"Size: {size.Width[ScreenMeasurementUnit.Inch]:0.##} x {size.Height[ScreenMeasurementUnit.Inch]:0.##} inches");
presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
