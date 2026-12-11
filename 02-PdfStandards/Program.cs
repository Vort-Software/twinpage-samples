using Twinpage;

// Twinpage sample: PDF/A (archiving), PDF/UA (accessibility), PDF/X (print) and Factur-X / ZUGFeRD (e-invoices) from Word.
//
// The level is PdfOptions.Conformance. It is fixed before the layout starts: tagged levels (PDF/A-xa, PDF/UA) build the structure
// tree from the document (headings, lists, tables, alternative text of pictures), and the transparency rules of a level shape
// the output. A trial (no license key) writes page images, so the claims are checked only with a key.
//   --icc FILE   a CMYK ICC profile of the press for PDF/X-4 (e.g. a FOGRA39 profile); without it the sample uses sRGB
Sample.Start(args, "Twinpage: PDF/A, PDF/UA, PDF/X, Factur-X");
string report = Sample.Doc("report.docx");

Sample.Title("PDF/A: archiving");
foreach (PdfConformance level in new[] { PdfConformance.PdfA1b, PdfConformance.PdfA2b, PdfConformance.PdfA2u, PdfConformance.PdfA3b })
{
	string output = Sample.Out("report-" + level + ".pdf");
	PdfOptions options = Sample.Pdf();
	options.Conformance = level;
	Sample.Report(level.ToString(), Converter.Convert(report, output, options));
	Sample.ExpectLicensed(Sample.PdfContains(output, "pdfaid:part"), level + ": PDF/A identification in the XMP metadata");
}

Sample.Title("PDF/A-3b with attached files");
{
	// PDF/A-3 (and plain PDF) may carry any files: the source document, data for machines, a spreadsheet...
	string output = Sample.Out("report-PdfA3b-attachments.pdf");
	PdfOptions options = Sample.Pdf();
	options.Conformance = PdfConformance.PdfA3b;
	options.Attachments.Add(new PdfAttachment("report.docx", File.ReadAllBytes(report)) { Description = "The Word document this PDF was made from" });
	options.Attachments.Add(new PdfAttachment("figures.csv", System.Text.Encoding.UTF8.GetBytes("quarter;orders\nQ1;182\nQ2;236\nQ3;214\nQ4;291\n"))
	{
		MimeType = "text/csv",
	});
	Sample.Report("PDF/A-3b + 2 files", Converter.Convert(report, output, options));
	Sample.ExpectLicensed(Sample.PdfContains(output, "/EmbeddedFile"), "embedded files");
}

Sample.Title("PDF/UA: accessible PDF (tagged, reading order, alternative text)");
{
	// PDF/UA-1 together with PDF/A-2a: Accessible = true adds the PDF/UA marking to a level
	string output = Sample.Out("report-PdfA2a-UA1.pdf");
	PdfOptions options = Sample.Pdf();
	options.Conformance = PdfConformance.PdfA2a;
	options.Accessible = true;
	Sample.Report("PDF/A-2a + PDF/UA-1", Converter.Convert(report, output, options));
	Sample.ExpectLicensed(Sample.PdfContains(output, "pdfuaid:part"), "PDF/UA identification");
	Sample.ExpectLicensed(Sample.PdfContains(output, "/StructTreeRoot"), "structure tree (tags)");

	// PDF/UA-1 alone, and PDF/UA-2 (PDF 2.0, cannot be combined with PDF/A)
	foreach (PdfConformance level in new[] { PdfConformance.PdfUA1, PdfConformance.PdfUA2 })
	{
		output = Sample.Out("report-" + level + ".pdf");
		options = Sample.Pdf();
		options.Conformance = level;
		Sample.Report(level.ToString(), Converter.Convert(report, output, options));
		Sample.ExpectLicensed(Sample.PdfContains(output, "pdfuaid:part"), level + ": PDF/UA identification");
	}
}

Sample.Title("PDF/X: print");
{
	// PDF/X-1a and PDF/X-3 can name a registered printing condition; PDF/X-4 embeds the ICC profile of the output intent
	string output = Sample.Out("report-PdfX1a_2003.pdf");
	PdfOptions options = Sample.Pdf();
	options.Conformance = PdfConformance.PdfX1a_2003;
	// the characterized printing conditions Twinpage knows are named as in the ICC registry, e.g. "ISO Coated" (FOGRA27),
	// other press profiles are given as a file (PDF/X-4 below)
	options.RegistryName = "ISO Coated";
	Sample.Report("PDF/X-1a:2003 (ISO Coated)", Converter.Convert(report, output, options));
	Sample.ExpectLicensed(Sample.PdfContains(output, "/GTS_PDFXVersion"), "PDF/X version key");

	string icc = Sample.Option(args, "--icc");
	string srgb = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "spool", "drivers", "color", "sRGB Color Space Profile.icm");
	if (icc == null && OperatingSystem.IsWindows() && File.Exists(srgb))
		icc = srgb;
	if (icc != null)
	{
		output = Sample.Out("report-PdfX4.pdf");
		options = Sample.Pdf();
		options.Conformance = PdfConformance.PdfX4;
		options.OutputIntentProfile = icc;     // or OutputIntentProfileData = bytes
		Sample.Report("PDF/X-4 (" + Path.GetFileName(icc) + ")", Converter.Convert(report, output, options));
		Sample.ExpectLicensed(Sample.PdfContains(output, "/OutputIntents"), "output intent");
	}
	else
		Console.WriteLine("  PDF/X-4 skipped: give an ICC profile with --icc FILE");

	// without a profile or a registry name PDF/X cannot be written: the conversion stops before the layout
	try
	{
		options = Sample.Pdf();
		options.Conformance = PdfConformance.PdfX4;
		Converter.Convert(report, Sample.Out("never.pdf"), options);
		Sample.Expect(false, "PDF/X-4 without a profile was accepted");
	}
	catch (InvalidOperationException e)
	{
		Console.WriteLine("  PDF/X-4 without a profile: " + e.Message);
	}
}

Sample.Title("Factur-X / ZUGFeRD: the invoice as a PDF/A-3 with its XML");
{
	// any Word invoice layout + the CII invoice data (EN 16931) = a hybrid e-invoice
	string output = Sample.Out("invoice-facturx.pdf");
	PdfOptions options = Sample.Pdf();
	options.Conformance = PdfConformance.FacturX;
	options.InvoiceXml = File.ReadAllBytes(Sample.Doc("invoice-cii.xml"));
	options.Metadata.Title = "Invoice 2026-0815";
	Sample.Report("Factur-X", Converter.Convert(Sample.Doc("letter.docx"), output, options));
	Sample.ExpectLicensed(Sample.PdfContains(output, "factur-x.xml"), "factur-x.xml embedded");
}

return Sample.ExitCode;
