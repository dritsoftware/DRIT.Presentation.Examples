using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Large.pptx");

var presentation = new Presentation();
for (var index = 1; index <= 8; index++)
{
    var slide = presentation.AddSlide();
    slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = $"Progress example slide {index}";
}
presentation.Save(outputPath, new PptxSaveOptions
{
    ProgressCallback = new ConsoleProgressCallback(),
    InterruptionToken = InterruptionToken.None
});

using (var cancellation = new InterruptionTokenSource())
{
    cancellation.Cancel();
    try
    {
        presentation.Save(Path.Combine(outputDirectory, "Cancelled.pptx"), new PptxSaveOptions
        {
            InterruptionToken = cancellation.Token
        });
    }
    catch (OperationCanceledException)
    {
        Console.WriteLine("Cancellation observed before the second save.");
    }
}

Console.WriteLine($"Saved: {outputPath}");

sealed class ConsoleProgressCallback : IProgressCallback
{
    public void Report(int current, int total, string message)
    {
        Console.WriteLine($"{current}/{total}: {message}");
    }
}
