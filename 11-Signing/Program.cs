using System.Security.Cryptography;
using System.Security.Cryptography.Pkcs;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.RegularExpressions;
using Twinpage;

// Twinpage sample: PAdES signatures (PdfOptions.Signature). The key comes from a PKCS#12 file or bytes, from the Windows
// certificate store (CertificateThumbprint), or from your own IExternalSigner (HSM, cloud key vault, smart card, signing
// service). Deferred signing writes the PDF with room for the signature, hands out the digest and puts the signature value in
// later. Signing needs a license key: in trial mode it is refused.
//
// The certificates here are made in memory and are not trusted by PDF readers; use a certificate of a trusted CA in production.
// Levels B-T and above add a timestamp: set TimestampUrl to your RFC 3161 time-stamping service.
Sample.Start(args, "Twinpage: PAdES signatures");
string letter = Sample.Doc("letter.docx");
using RSA key = RSA.Create(2048);
X509Certificate2 certificate = MakeCertificate(key);
byte[] pfx = certificate.Export(X509ContentType.Pfx, "sample-password");

Sample.Title("Signature with a PKCS#12 certificate (B-B, certification: no changes allowed)");
Try(() =>
{
	PdfOptions options = Sample.Pdf();
	options.Signature = new PdfSignature
	{
		Level = SignatureLevel.BB,
		CertificateData = pfx,                     // or CertificatePath = "signer.pfx"
		CertificatePassword = "sample-password",
		Reason = "Delivery plan approved",
		Location = "Riverton",
		Certification = SignatureCertification.NoChanges,
	};
	string output = Sample.Out("letter-signed.pdf");
	Sample.Report("signed", Converter.Convert(letter, output, options));
	Verify(output);
});

Sample.Title("Signature by an external signer (the key stays in the HSM / key vault)");
Try(() =>
{
	PdfOptions options = Sample.Pdf();
	options.Conformance = PdfConformance.PdfA2b;          // signatures and PDF/A go together
	options.Signature = new PdfSignature
	{
		ExternalSigner = new InMemorySigner(certificate, key),
		DigestAlgorithm = DigestAlgorithm.Sha384,
		SignerName = "Alder & Finch Ltd",
	};
	string output = Sample.Out("letter-external-signer.pdf");
	Sample.Report("external signer", Converter.Convert(letter, output, options));
	Verify(output);
});

Sample.Title("Deferred signing: prepare, sign the digest elsewhere, complete");
Try(() =>
{
	var signature = new PdfSignature
	{
		// the server knows only the public certificate: an IExternalSigner that never signs
		ExternalSigner = new CertificateOnly(new X509Certificate2(certificate.Export(X509ContentType.Cert))),
		Deferred = true,
		Reason = "Signed by the customer",
	};
	PdfOptions options = Sample.Pdf();
	options.Signature = signature;
	byte[] prepared;
	using (var ms = new MemoryStream())
	{
		Sample.Report("prepared", Converter.Convert(File.OpenRead(letter), ms, options));
		prepared = ms.ToArray();
	}
	// 1. the server: the digest to sign
	byte[] digest = PdfSigning.GetDigest(prepared, signature);
	// 2. wherever the private key is (the customer's device, a signing service): sign the digest
	byte[] value = key.SignHash(digest, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
	// 3. the server: put the signature value into the PDF
	byte[] signed = PdfSigning.Complete(prepared, value, signature);
	Verify(Sample.Write("letter-deferred.pdf", signed));
});

return Sample.ExitCode;

static void Try(Action action)
{
	try
	{
		action();
	}
	catch (InvalidOperationException e) when (!License.IsLicensed)
	{
		Console.WriteLine("  trial: " + e.Message);
	}
}

static X509Certificate2 MakeCertificate(RSA key)
{
	var request = new CertificateRequest("CN=Alder & Finch sample signer, O=Alder & Finch Ltd, C=GB", key, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
	request.CertificateExtensions.Add(new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature | X509KeyUsageFlags.NonRepudiation, true));
	return request.CreateSelfSigned(DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddYears(1));
}

// Checks the signature of a PDF with .NET: the signed byte ranges against the CMS signature in /Contents.
static void Verify(string path)
{
	byte[] pdf = File.ReadAllBytes(path);
	string text = Encoding.Latin1.GetString(pdf);
	Match range = Regex.Matches(text, @"/ByteRange\s*\[\s*(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s*\]").LastOrDefault();
	if (range == null)
	{
		Sample.ExpectLicensed(false, "a signature in the PDF");
		return;
	}
	int a = int.Parse(range.Groups[1].Value), b = int.Parse(range.Groups[2].Value), c = int.Parse(range.Groups[3].Value), d = int.Parse(range.Groups[4].Value);
	string hex = text.Substring(a + b + 1, c - (a + b) - 2).TrimEnd('0');
	if (hex.Length % 2 == 1)
		hex += "0";
	byte[] signedData = pdf.Skip(a).Take(b).Concat(pdf.Skip(c).Take(d)).ToArray();
	var cms = new SignedCms(new ContentInfo(signedData), detached: true);
	cms.Decode(Convert.FromHexString(hex));
	cms.CheckSignature(verifySignatureOnly: true);   // throws if the document or the signature was changed
	Console.WriteLine("  signature valid: signed by " + cms.SignerInfos[0].Certificate.GetNameInfo(X509NameType.SimpleName, false) +
		", covers " + (b + d).ToString("N0") + " of " + pdf.Length.ToString("N0") + " bytes");
}

/// <summary>An IExternalSigner over a key in memory; in production the Sign call goes to the HSM or key vault.</summary>
sealed class InMemorySigner : IExternalSigner
{
	readonly RSA key;

	public InMemorySigner(X509Certificate2 certificate, RSA key)
	{
		Certificate = certificate;
		this.key = key;
	}

	public X509Certificate2 Certificate { get; }

	public X509Certificate2[] Chain => Array.Empty<X509Certificate2>();

	public byte[] Sign(byte[] digest, string digestAlgorithm)
	{
		return key.SignHash(digest, new HashAlgorithmName(digestAlgorithm.Replace("-", "")), RSASignaturePadding.Pkcs1);
	}
}

/// <summary>The signer's certificate without its key, for deferred signing: the signature value comes later from elsewhere.</summary>
sealed class CertificateOnly : IExternalSigner
{
	public CertificateOnly(X509Certificate2 certificate) => Certificate = certificate;

	public X509Certificate2 Certificate { get; }

	public X509Certificate2[] Chain => Array.Empty<X509Certificate2>();

	public byte[] Sign(byte[] digest, string digestAlgorithm) => throw new InvalidOperationException("deferred: signed elsewhere");
}
