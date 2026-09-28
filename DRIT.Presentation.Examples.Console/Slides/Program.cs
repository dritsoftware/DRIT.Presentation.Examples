using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Enumerations;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Slides.pptx");

var presentation = new Presentation();
var keynote = presentation.AddSlide(SlideLayoutType.Title);
keynote.Name = "Launch overview";
var details = presentation.AddSlide(SlideLayoutType.TitleAndContent);
details.Name = "Delivery details";
var appendix = presentation.AddSlide(SlideLayoutType.Blank);
appendix.Name = "Appendix";
appendix.Hidden = true;

var appendixId = appendix.SlideId;
presentation.Slides.Remove(appendix);
presentation.Slides.Insert(0, appendix);
var found = presentation.Slides.First(slide => slide.SlideId == appendixId);

presentation.Save(outputPath);
var loaded = Presentation.Load(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"First slide: {loaded.Slides[0].Name}, hidden={loaded.Slides[0].Hidden}");
Console.WriteLine($"Found slide {found.Name} with id {found.SlideId}");
