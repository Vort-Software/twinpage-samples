using System.Globalization;
using Twinpage;

// Twinpage sample: pictures and barcodes.
//   images.docx           a picture for a text marker ({{Logo}}), a merge field (Photo), a picture content control (Signature)
//                         and an empty bookmark (Stamp): a MergeImage (with a largest size in points) or plain PNG / JPEG bytes
//   barcode-fields.docx   Word's own MERGEBARCODE / DISPLAYBARCODE fields: QR, Code 128, EAN-13 from the data source, with
//                         \t (text under the code), \s (scale), \f (colour 0xBBGGRR as in Word), \r (rotation)
//   barcode-values.docx   a MergeBarcode as the value: a QR code for a text marker, a Code 128 for a picture control
Sample.Start(args, "Twinpage: pictures and barcodes");
var culture = CultureInfo.GetCultureInfo("en-GB");

Sample.Title("Pictures");
{
	Template template = Template.Load(Sample.MailMerge("images.docx"), new MergeOptions { Markers = { Markers.Braces }, Culture = culture });
	using MergedDocument doc = template.Merge(new Dictionary<string, object>
	{
		["Logo"] = new MergeImage(File.ReadAllBytes(Sample.Image("logo.png")), 180, 60),   // no larger than 180 x 60 pt
		["Photo"] = new MergeImage(File.ReadAllBytes(Sample.Image("photo.png")), 0, 90),    // 90 pt high, width in proportion
		["Signature"] = File.ReadAllBytes(Sample.Image("signature.png")),                   // bytes: fitted into the control's frame
		["Stamp"] = new MergeImage(File.ReadAllBytes(Sample.Image("logo.png")), 60, 0),
	});
	Sample.Warnings(doc);
	Sample.Report("employee card", doc.Save(Sample.Out("images.pdf"), Sample.Pdf()));
}

Sample.Title("MERGEBARCODE and DISPLAYBARCODE fields (data from a Word data document)");
{
	Template template = Template.Load(Sample.MailMerge("barcode-fields.docx"), new MergeOptions { Culture = culture });
	using MergedDocument doc = template.Merge(Sample.ReadWordTable(Sample.MailMerge("barcode-fields-data.docx")).Rows[0]);
	Sample.Warnings(doc);
	Sample.Report("product label", doc.Save(Sample.Out("barcode-fields.pdf"), Sample.Pdf()));
}

Sample.Title("Barcodes as values: MergeBarcode");
{
	Template template = Template.Load(Sample.MailMerge("barcode-values.docx"), new MergeOptions { Markers = { Markers.Braces }, Culture = culture });
	using MergedDocument doc = template.Merge(new Dictionary<string, object>
	{
		// QR, Code128, Code39, EAN13, EAN8, UPCA, ITF14, NW7, DataMatrix, PDF417, Aztec, GS1-128 - drawn as vector pictures
		["Pay"] = new MergeBarcode("QR", "BCD\n002\n1\nSCT\n\nAlder & Finch Ltd\nDE89370400440532013000\nEUR125.50\n\n\nInvoice 2026-0815")
		{
			Height = 80,
			Options = "ecl=M",             // renderer parameters: ecl (QR error correction), color, bgcolor, qz (quiet zone)...
		},
		["Track"] = new MergeBarcode("Code128", "RT1234567890GB") { ShowText = true, Height = 40 },
	});
	Sample.Warnings(doc);
	Sample.Report("receipt", doc.Save(Sample.Out("barcode-values.pdf"), Sample.Pdf()));
}

return Sample.ExitCode;
