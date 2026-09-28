using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "SignedWithTwoSignatures.pptx");

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "Signature review workflow";
using (var firstCertificate = CreateSigningCertificate("CN=DRIT.Presentation.Example.Author"))
{
    presentation.SaveSigned(outputPath, new PptxDigitalSignatureSaveOptions
    {
        Certificate = firstCertificate,
        SignerRole = "Author"
    });
}

using (var secondCertificate = CreateSigningCertificate("CN=DRIT.Presentation.Example.Reviewer"))
{
    Presentation.AppendDigitalSignature(outputPath, new PptxDigitalSignatureSaveOptions
    {
        Certificate = secondCertificate,
        SignerRole = "Reviewer"
    });
}

var appendedCount = Presentation.ListDigitalSignatures(outputPath).Count;
Presentation.RemoveDigitalSignatures(outputPath);
var remainingCount = Presentation.ListDigitalSignatures(outputPath).Count;
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Signatures after append: {appendedCount}; after removal: {remainingCount}");

static X509Certificate2 CreateSigningCertificate(string subject)
{
    using (var rsa = RSA.Create(2048))
    {
        var request = new CertificateRequest(subject, rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
        return request.CreateSelfSigned(DateTimeOffset.UtcNow.AddMinutes(-1), DateTimeOffset.UtcNow.AddDays(7));
    }
}
