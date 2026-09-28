using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Drawing.Mathematics;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "MathShapes.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var equation = slide.Content.AddMathShape(
    new Position(4, 3, ScreenMeasurementUnit.Centimeter),
    new Size(14, 5, ScreenMeasurementUnit.Centimeter),
    "energy_equation");
equation.MathParagraph
    .Add(new MathematicalText("E"))
    .Add(new MathematicalText("="))
    .Add(new MathematicalText("mc").SetSuperscript("2"));

presentation.Save(outputPath);
var loadedEquation = Presentation.Load(outputPath).Slides[0].Content.Shapes.First(shape => shape.Name == "energy_equation");
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Math shape round-tripped: {loadedEquation.IsMathShape}");
