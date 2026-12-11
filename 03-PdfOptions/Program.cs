using Twinpage;

// Twinpage sample: the options of a PDF - metadata, passwords and permissions, bookmarks, image quality, file size, the Word
// options (layout of Word 2021 or Microsoft 365, region, fields) and a fixed creation time for byte-identical output.
Sample.Start(args, "Twinpage: PDF options");
string report = Sample.Doc("report.docx");

Sample.Title("Metadata: title, author, subject, keywords");
{
	PdfOptions options = Sample.Pdf();
	// by default the PDF takes the properties of the document; values set here win
	options.Metadata.Title = "Operations report Q4 2026";
	options.Metadata.Author = "Operations team";
	options.Metadata.Keywords = "logistics; quarterly; sample";
	string output = Sample.Out("report-metadata.pdf");
	Sample.Report("metadata", Converter.Convert(report, output, options));
}

Sample.Title("Passwords and permissions");
{
	PdfOptions options = Sample.Pdf();
	options.Security.UserPassword = "open-me";         // needed to open the file
	options.Security.OwnerPassword = "owner-secret";   // needed to change the permissions
	options.Security.CanPrint = true;
	options.Security.CanModify = false;
	options.Security.CanExtract = false;               // no copying of text and pictures
	string output = Sample.Out("report-protected.pdf");
	Sample.Report("encrypted, password \"open-me\"", Converter.Convert(report, output, options));
	Sample.ExpectLicensed(Sample.PdfContains(output, "/Encrypt"), "encryption dictionary");

	// PDF/A and PDF/X forbid encryption: asking for both is refused before the conversion
	try
	{
		PdfOptions pdfa = Sample.Pdf();
		pdfa.Conformance = PdfConformance.PdfA2b;
		pdfa.Security.CanPrint = false;
		Converter.Convert(report, Sample.Out("never.pdf"), pdfa);
		Sample.Expect(false, "PDF/A with encryption was accepted");
	}
	catch (ArgumentException e)
	{
		Console.WriteLine("  PDF/A + encryption: " + e.Message);
	}
}

Sample.Title("Bookmarks: from the headings, from the Word bookmarks, none");
foreach (BookmarksSource source in Enum.GetValues<BookmarksSource>())
{
	PdfOptions options = Sample.Pdf();
	options.Word.BookmarksSource = source;
	string output = Sample.Out("report-bookmarks-" + source + ".pdf");
	Sample.Report(source.ToString(), Converter.Convert(report, output, options));
	if (source != BookmarksSource.None)
		Sample.ExpectLicensed(Sample.PdfContains(output, "/Outlines"), source + ": PDF outline");
}

Sample.Title("Smaller files: image resolution and size optimisation");
{
	PdfOptions options = Sample.Pdf();
	options.ImageDpi = 150;          // pictures above 150 dpi are downsampled
	options.Downsampling = true;
	options.OptimizeSize = true;     // DeviceRGB instead of sRGB, shared images
	string output = Sample.Out("report-small.pdf");
	Sample.Report("150 dpi, optimised", Converter.Convert(report, output, options));
	Console.WriteLine("  size: " + new FileInfo(output).Length.ToString("N0") + " bytes");
}

Sample.Title("Word options: Word version, region, fields");
{
	PdfOptions options = Sample.Pdf();
	options.Word.Version = WordVersion.Word2021;   // the layout of Word 2021 instead of Microsoft 365 (the default)
	options.Word.Region = "de-DE";                 // decimal separator and dates of charts and EQ fields, as Windows' region
	options.Word.UpdateFields = true;              // page numbers, tables of contents and references updated as before printing
	Sample.Report("Word 2021 layout, region de-DE", Converter.Convert(report, Sample.Out("report-word2021.pdf"), options));
}

Sample.Title("Fixed creation time: the same bytes on every run");
{
	var when = new DateTime(2026, 12, 31, 12, 0, 0, DateTimeKind.Utc);
	byte[] first, second;
	using (var ms = new MemoryStream())
	{
		PdfOptions options = Sample.Pdf();
		options.CreationTime = when;
		Converter.Convert(File.OpenRead(report), ms, options);
		first = ms.ToArray();
	}
	using (var ms = new MemoryStream())
	{
		PdfOptions options = Sample.Pdf();
		options.CreationTime = when;
		Converter.Convert(File.OpenRead(report), ms, options);
		second = ms.ToArray();
	}
	Console.WriteLine("  two conversions: " + (first.AsSpan().SequenceEqual(second) ? "identical" : "different") + " (" + first.Length.ToString("N0") + " bytes)");
	Sample.ExpectLicensed(first.AsSpan().SequenceEqual(second), "identical bytes with a fixed creation time");
	Sample.Write("report-fixed-time.pdf", first);
}

Sample.Title("External resources: linked pictures are not loaded unless allowed");
{
	// ResolveExternalResources = false (the default) keeps a server conversion inside the document, the fonts and the files
	// you pass; a linked picture is drawn as missing and named in the warnings
	PdfOptions options = Sample.Pdf();
	options.ResolveExternalResources = false;
	Sample.Report("no external resources", Converter.Convert(report, Sample.Out("report-closed.pdf"), options));
}

return Sample.ExitCode;
