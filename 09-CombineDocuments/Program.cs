using Twinpage;

// Twinpage sample: several documents in one output with TwinpageDocument. Word, Excel and PowerPoint documents are appended one
// after another; page numbers run on and the bookmarks of every document are kept. The options (format, PDF level, fonts, mode)
// are fixed when the document is created.
Sample.Start(args, "Twinpage: combine documents");

Sample.Title("Normal mode: append, then save once");
{
	PdfOptions options = Sample.Pdf();
	options.Conformance = PdfConformance.PdfA2b;
	options.Metadata.Title = "Board pack Q4 2026";
	using var doc = new TwinpageDocument(options);
	doc.Append(Sample.Doc("slides.pptx"));
	doc.Append(Sample.Doc("report.docx"));
	doc.Append(Sample.Doc("budget.xlsx"));
	using (var rtf = File.OpenRead(Sample.Doc("price-list.rtf")))
		doc.Append(rtf, InputFormat.Rtf);                // from a stream; the format may be given or detected
	ConversionResult r = Sample.Report("board pack", doc.Save(Sample.Out("board-pack.pdf")));
	Sample.Expect(r.PageCount >= 4 + 7 + 5 + 1, "the pages of all four documents");
}

Sample.Title("The same documents as PNG pages");
{
	using var doc = new TwinpageDocument(Sample.WithFonts(new ImageOptions { Dpi = 48 }));
	doc.Append(Sample.Doc("slides.pptx"));
	doc.Append(Sample.Doc("letter.docx"));
	Sample.Report("PNG pages", doc.Save(Sample.Out("png") + Path.DirectorySeparatorChar));
}

Sample.Title("Fast mode: every page written as soon as it is laid out");
{
	// the output is given when the document is created; Save() finishes it
	PdfOptions options = Sample.Pdf();
	options.Mode = ConversionMode.Fast;
	using var doc = new TwinpageDocument(Sample.Out("board-pack-fast.pdf"), options);
	doc.Append(Sample.Doc("report.docx"));
	doc.Append(Sample.Doc("budget.xlsx"));
	try
	{
		doc.AddLayer(Sample.Doc("letterhead.pdf"), -1);
		Sample.Expect(false, "a layer in Fast mode was accepted");
	}
	catch (NotSupportedException e)
	{
		Console.WriteLine("  layers in Fast mode: " + e.Message);
	}
	Sample.Report("Fast", doc.Save());
}

Sample.Title("Into a stream");
using (var ms = new MemoryStream())
{
	using (var doc = new TwinpageDocument(Sample.Pdf()))
	{
		doc.Append(Sample.Doc("letter.docx"));
		doc.Append(Sample.Doc("price-list.rtf"));
		Sample.Report("letter + price list", doc.Save(ms));
	}
	Sample.Write("letter-and-prices.pdf", ms.ToArray());
}

return Sample.ExitCode;
