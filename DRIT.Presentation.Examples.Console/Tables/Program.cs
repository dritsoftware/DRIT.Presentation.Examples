using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Enumerations;
using DRIT.Presentation.Office;
using System.Linq;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Tables.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var table = slide.Content.AddTable(
    3, 3,
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(20, 8, ScreenMeasurementUnit.Centimeter),
    "milestone_table");
var values = new[]
{
    new[] { "Milestone", "Owner", "Progress" },
    new[] { "Prototype", "Mina", "Complete" },
    new[] { "Pilot", "Jon", "In review" }
};
for (var row = 0; row < values.Length; row++)
    for (var column = 0; column < values[row].Length; column++)
        table.Rows[row].Cells[column].Text.Text = values[row][column];
table.SetStyle(TableStyleName.MediumStyle2Accent2);
table.Columns[0].WidthEmu = 2800000;
table.Columns[1].WidthEmu = 2200000;

presentation.Save(outputPath);
var loadedTable = Presentation.Load(outputPath).Slides[0].Content.Shapes.OfType<TableShape>().Single();
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Table: {loadedTable.Rows.Count} rows x {loadedTable.Columns.Count} columns");
