using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;
using System.Linq;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "TableRowsColumns.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
var table = slide.Content.AddTable(
    2,
    2,
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(20, 8, ScreenMeasurementUnit.Centimeter),
    "dynamic_table");

static TableRow CreateRow(params string[] values)
{
    var row = new TableRow();
    foreach (var value in values)
    {
        var cell = new TableCell();
        cell.Text.Text = value;
        row.Cells.Add(cell);
    }
    return row;
}

table.Rows[0].Cells[0].Text.Text = "Item";
table.Rows[0].Cells[1].Text.Text = "Quantity";
table.Rows[1].Cells[0].Text.Text = "Markers";
table.Rows[1].Cells[1].Text.Text = "12";
table.Rows.Insert(1, CreateRow("Notebooks", "8"));
table.Rows.Add(CreateRow("Folders", "5"));
table.Rows.RemoveAt(3);
table.Columns.Insert(1, new TableColumn(2600000));
table.Columns[1].WidthEmu = 2600000;
table.Columns[2].WidthEmu = 2200000;
foreach (var row in table.Rows)
{
    row.Cells.Insert(1, new TableCell());
    row.Cells[1].Text.Text = row == table.Rows[0] ? "Unit" : "Each";
}
table.SetStyle(DRIT.Presentation.Enumerations.TableStyleName.LightStyle2Accent3);

presentation.Save(outputPath);
var loadedTable = Presentation.Load(outputPath).Slides[0].Content.Shapes
    .OfType<TableShape>()
    .Single();
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Final dimensions: {loadedTable.Rows.Count} rows x {loadedTable.Columns.Count} columns");
