using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "CustomXml.pptx");
const string xml = "<route xmlns=\"urn:urbanroute:example\"><name>North Loop</name><priority>high</priority></route>";

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "Custom XML package part";
presentation.CustomXmlParts.Add(xml);
presentation.Save(outputPath);

var loaded = Presentation.Load(outputPath);
var loadedPart = loaded.CustomXmlParts[0];
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Custom XML parts: {loaded.CustomXmlParts.Count}");
Console.WriteLine($"Contains route: {loadedPart.XmlContent.Contains("North Loop")}");
loaded.CustomXmlParts.Remove(loadedPart);
Console.WriteLine($"After removal: {loaded.CustomXmlParts.Count} parts");
