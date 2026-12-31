using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var path = Path.Combine(outputDirectory, "LoadUntrustedFiles.pptx");

var source = new Presentation();
source.AddSlide().Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "A file from somebody else";
source.Save(path);

// A PPTX file is a ZIP package. These limits bound what it may expand to and are tighter
// than the defaults, which suits files from unknown senders.
var options = new PptxLoadOptions
{
    PackageLimits = new PackageLimits
    {
        MaxEntries = 2000,
        MaxEntryBytes = 64L * 1024 * 1024,
        MaxTotalBytes = 256L * 1024 * 1024,
        MaxCompressionRatio = 200
    }
};
Load(path, options);

// The same file against a limit that it goes over is refused.
options.PackageLimits.MaxEntries = 1;
Load(path, options);

static void Load(string path, PptxLoadOptions options)
{
    try
    {
        var presentation = Presentation.Load(path, options);

        // Entries that lead to a wrong part are listed instead of stopping the load.
        Console.WriteLine($"Loaded {presentation.Slides.Count} slide(s). Problems found: {presentation.LoadErrors.Count}");
        foreach (var error in presentation.LoadErrors)
        {
            Console.WriteLine($"  {error.Message}");
        }
    }
    catch (InvalidDataException exception)
    {
        Console.WriteLine($"Refused: {exception.Message}");
    }
}
