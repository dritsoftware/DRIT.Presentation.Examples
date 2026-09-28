using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var inputDirectory = Path.Combine(Environment.CurrentDirectory, "In");
Directory.CreateDirectory(inputDirectory);
var inputPath = Path.Combine(inputDirectory, "ReadingInput.pptx");

var source = new Presentation();
var sourceSlide = source.AddSlide();
var sourceText = sourceSlide.Content.AddTextBox(
    new Position(2, 2, ScreenMeasurementUnit.Centimeter),
    new Size(18, 5, ScreenMeasurementUnit.Centimeter),
    "summary");
var paragraph = sourceText.FormattedText.AddParagraph();
paragraph.AddRun("Release readiness");
paragraph = sourceText.FormattedText.AddParagraph();
paragraph.AddRun("Three teams completed the review.");
source.Save(inputPath);

var presentation = Presentation.Load(inputPath);
foreach (var slide in presentation.Slides)
{
    Console.WriteLine($"Slide {slide.SlideNumber}: {slide.Name}");
    foreach (var item in slide.Content.Shapes)
    {
        if (item is Shape shape && shape.FormattedText != null)
        {
            Console.WriteLine($"  {shape.Name}: {shape.FormattedText.Text}");
            foreach (var textParagraph in shape.FormattedText.Paragraphs)
            {
                foreach (var run in textParagraph.Runs)
                    Console.WriteLine($"    Run: {run.Text}");
            }
        }
    }
}
