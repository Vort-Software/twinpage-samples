using Twinpage;

// Twinpage sample: backgrounds and stamps (layers). TwinpageDocument.AddLayer lays the page of another document under the content
// (negative zIndex: a letterhead, a background) or over it (positive zIndex: a COPY stamp, a DRAFT watermark). The layer is a PDF
// or a Word, Excel or PowerPoint document. Page N of the layer goes on page N of the page range (the layer's pages repeat when
// the range is longer); firstPageOnly puts the layer's first page on every page of the range. Layers work in Normal mode only.
//
//   AddLayer(path or stream, zIndex, firstPage = 1, lastPage = 0 (the last page), firstPageOnly = false)
//
// The letterheads and stamps are in Data/documents: letterhead.pdf, letterhead-continuation.pdf, letterhead-2pages.pdf,
// letterhead.docx (a Word document with only a header and a footer), stamp-copy.docx, stamp-draft.pdf. letter.docx has a top
// margin large enough for the letterhead.
Sample.Start(args, "Twinpage: backgrounds and stamps");
string letter = Sample.Doc("letter.docx");

Sample.Title("PDF letterhead under every page");
using (var doc = new TwinpageDocument(Sample.Pdf()))
{
	doc.Append(letter);
	doc.AddLayer(Sample.Doc("letterhead.pdf"), -1, firstPageOnly: true);
	Sample.Report("letter on letterhead.pdf", doc.Save(Sample.Out("letter-pdf-letterhead.pdf")));
}

Sample.Title("Word letterhead under every page");
using (var doc = new TwinpageDocument(Sample.Pdf()))
{
	doc.Append(letter);
	// the first page of letterhead.docx (its header and footer) is laid out and put under every page
	doc.AddLayer(Sample.Doc("letterhead.docx"), -1, firstPageOnly: true);
	Sample.Report("letter on letterhead.docx", doc.Save(Sample.Out("letter-word-letterhead.pdf")));
}

Sample.Title("Full letterhead on page 1, a plain continuation letterhead on the other pages");
using (var doc = new TwinpageDocument(Sample.Pdf()))
{
	doc.Append(letter);
	doc.AddLayer(Sample.Doc("letterhead.pdf"), -1, 1, 1);                                     // page 1 only
	doc.AddLayer(Sample.Doc("letterhead-continuation.pdf"), -1, 2, 0, firstPageOnly: true);   // pages 2 to the end
	Sample.Report("first page + continuation", doc.Save(Sample.Out("letter-first-and-continuation.pdf")));
}

Sample.Title("A two-page letterhead PDF, page by page");
using (var doc = new TwinpageDocument(Sample.Pdf()))
{
	doc.Append(letter);
	// without firstPageOnly page N of the layer goes on page N; a third page would get page 1 of the layer again
	doc.AddLayer(Sample.Doc("letterhead-2pages.pdf"), -1);
	Sample.Report("2-page letterhead", doc.Save(Sample.Out("letter-2page-letterhead.pdf")));
}

Sample.Title("Stamps over the content: COPY (Word) on every page, DRAFT watermark (PDF) on pages 2-3");
using (var doc = new TwinpageDocument(Sample.Pdf()))
{
	doc.Append(Sample.Doc("report.docx"));
	doc.AddLayer(Sample.Doc("stamp-copy.docx"), 1, firstPageOnly: true);
	doc.AddLayer(Sample.Doc("stamp-draft.pdf"), 2, 2, 3, firstPageOnly: true);   // a higher zIndex lies over a lower one
	Sample.Report("COPY + DRAFT", doc.Save(Sample.Out("report-copy-draft.pdf")));
}

Sample.Title("Letterhead under, watermark over, one combined output of two documents");
using (var doc = new TwinpageDocument(Sample.Pdf()))
{
	doc.Append(letter);
	doc.Append(Sample.Doc("price-list.rtf"));
	// layers cover the pages of all the documents appended before Save, whenever they were added; streams work too
	using var letterhead = File.OpenRead(Sample.Doc("letterhead.pdf"));
	using var draft = File.OpenRead(Sample.Doc("stamp-draft.pdf"));
	doc.AddLayer(letterhead, -1, firstPageOnly: true);
	doc.AddLayer(draft, 1, firstPageOnly: true);
	Sample.Report("letter + price list", doc.Save(Sample.Out("letter-and-prices-layers.pdf")));
}

Sample.Title("Odd pages only (there is no odd / even switch: one layer per page)");
{
	// the page count comes from a first conversion (or from what you know about the document)
	int pages;
	using (var count = new MemoryStream())
		pages = Converter.Convert(File.OpenRead(Sample.Doc("report.docx")), count, Sample.Pdf()).PageCount;
	using var doc = new TwinpageDocument(Sample.Pdf());
	doc.Append(Sample.Doc("report.docx"));
	for (int page = 1; page <= pages; page += 2)
		doc.AddLayer(Sample.Doc("stamp-copy.docx"), 1, page, page, firstPageOnly: true);
	Sample.Report("COPY on odd pages of " + pages, doc.Save(Sample.Out("report-copy-odd-pages.pdf")));
}

Sample.Title("Layers are refused in Fast mode");
{
	PdfOptions fast = Sample.Pdf();
	fast.Mode = ConversionMode.Fast;
	using var doc = new TwinpageDocument(new MemoryStream(), fast);
	try
	{
		doc.AddLayer(Sample.Doc("letterhead.pdf"), -1);
		Sample.Expect(false, "a layer in Fast mode was accepted");
	}
	catch (NotSupportedException e)
	{
		Console.WriteLine("  " + e.Message);
	}
}

return Sample.ExitCode;
