using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var outputDirectory = Path.Combine(Environment.CurrentDirectory, "Out");
Directory.CreateDirectory(outputDirectory);
var outputPath = Path.Combine(outputDirectory, "Signed.pptx");
if (File.Exists(outputPath))
    File.Delete(outputPath);

var presentation = new Presentation();
var slide = presentation.AddSlide();
slide.Content.AddTextBox(2, 2, 16, 3, ScreenMeasurementUnit.Centimeter).Text = "Digitally signed presentation";
using (var certificate = CreateSigningCertificate("CN=DRIT.Presentation.Example.Author"))
{
    presentation.SaveSigned(outputPath, new PptxDigitalSignatureSaveOptions
    {
        Certificate = certificate,
        SignerRole = "Author"
    });
}

var signatures = Presentation.ListDigitalSignatures(outputPath);
Console.WriteLine($"Saved: {outputPath}");
Console.WriteLine($"Signatures: {signatures.Count}");
Console.WriteLine($"Signer: {signatures[0].Subject}");

static X509Certificate2 CreateSigningCertificate(string subject)
{
    using (var rsa = RSA.Create(2048))
    {
        var request = new CertificateRequest(subject, rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
        return request.CreateSelfSigned(DateTimeOffset.UtcNow.AddMinutes(-1), DateTimeOffset.UtcNow.AddDays(7));
    }
}
