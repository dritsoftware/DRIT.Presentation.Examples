using DRIT.Presentation;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "SensitivityLabels.pptx");

var presentation = new Presentation();
var label = presentation.SensitivityLabels.Add(
    "public",
    Guid.Parse("11111111-2222-3333-4444-555555555555"),
    true,
    SensitivityLabelAssignmentType.Standard);
label.ContentMarkTypes.Add(SensitivityLabelContentType.Footer);
presentation.Save(outputPath);

var loaded = Presentation.Load(outputPath);
var loadedLabel = loaded.SensitivityLabels.FirstOrDefault();
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Labels: {loaded.SensitivityLabels.Count}");
Console.WriteLine($"Label id: {loadedLabel?.Id}; enabled: {loadedLabel?.IsEnabled}");
Console.WriteLine("The label ID and tenant recognition are metadata; Microsoft Purview applies tenant policy externally.");
