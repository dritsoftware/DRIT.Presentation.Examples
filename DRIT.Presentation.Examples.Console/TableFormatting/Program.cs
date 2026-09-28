using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Enumerations;
using DRIT.Presentation.Office;
using System.Drawing;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "TableFormatting.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var table = slide.Content.AddTable(
    3,
    3,
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new DRIT.Presentation.Drawing.Size(20, 8, ScreenMeasurementUnit.Centimeter),
    "formatted_table");
var values = new[]
{
    new[] { "Workstream", "Owner", "Status" },
    new[] { "Discovery", "Mina", "Complete" },
    new[] { "Pilot", "Jon", "In review" }
};
for (var row = 0; row < values.Length; row++)
    for (var column = 0; column < values[row].Length; column++)
        table.Rows[row].Cells[column].Text.Text = values[row][column];

    table.SetStyle(TableStyleName.MediumStyle2Accent1);
table.Rows[0].HeightEmu = 650000;
table.Rows[1].HeightEmu = 550000;
table.Rows[2].HeightEmu = 550000;
table.Columns[0].WidthEmu = 3000000;
table.Columns[1].WidthEmu = 2400000;
foreach (var cell in table.Rows[0].Cells)
{
    cell.Format.Fill.SolidColor = Color.FromArgb(38, 70, 83);
    cell.Format.BottomBorderLine.Type = LineType.SolidLine;
    cell.Format.BottomBorderLine.WidthPoints = 1.5;
    cell.Format.BottomBorderLine.Color = Color.White;
    cell.Text.Paragraphs[0].Alignment = TextAlignType.Center;
}
table.Rows[1].Cells[2].Format.Fill.SolidColor = Color.FromArgb(233, 196, 106);
table.Rows[2].Cells[2].Format.Fill.SolidColor = Color.FromArgb(231, 111, 81);

presentation.Save(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine("Applied table style, row heights, column widths, fills, borders, and alignment.");
