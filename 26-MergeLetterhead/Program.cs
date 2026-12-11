using System.Globalization;
using Twinpage;

// Twinpage sample: merged letters on a letterhead. A MergedDocument is appended to a TwinpageDocument (OpenDocx), and the
// letterhead is a layer under its pages - a PDF (letterhead.pdf, letterhead-continuation.pdf) or a Word document with only a header
// and a footer (letterhead.docx). Stamps (COPY, DRAFT) are layers over the pages.
// Template: Data/mail-merge/account-letter.docx ({{ }} markers, a top margin that leaves room for the letterhead); data:
// account-letters.json - three customers, two of them get a two-page letter.
Sample.Start(args, "Twinpage: merged letters on a letterhead");
Template template = Template.Load(Sample.MailMerge("account-letter.docx"), new MergeOptions
{
	Markers = { Markers.Braces },
	Culture = CultureInfo.GetCultureInfo("en-GB"),
});
var customers = (List<object>)Sample.ReadJson(Sample.MailMerge("account-letters.json"));
string letterhead = Sample.Doc("letterhead.pdf"), continuation = Sample.Doc("letterhead-continuation.pdf");

Sample.Title("One PDF per customer: full letterhead on page 1, continuation letterhead on the other pages (PDF letterheads)");
foreach (Dictionary<string, object> customer in customers)
{
	using MergedDocument letter = template.Merge(customer);
	Sample.Warnings(letter);
	using var doc = new TwinpageDocument(Sample.Pdf());
	doc.Append(letter.OpenDocx());
	doc.AddLayer(letterhead, -1, 1, 1);                              // page 1
	doc.AddLayer(continuation, -1, 2, 0, firstPageOnly: true);       // pages 2 to the end
	Sample.Report((string)customer["Company"], doc.Save(Sample.Out("pdf-letterhead/" + Slug(customer) + ".pdf")));
}

Sample.Title("One PDF per customer on the Word letterhead (letterhead.docx under every page)");
foreach (Dictionary<string, object> customer in customers)
{
	using MergedDocument letter = template.Merge(customer);
	using var doc = new TwinpageDocument(Sample.Pdf());
	doc.Append(letter.OpenDocx());
	doc.AddLayer(Sample.Doc("letterhead.docx"), -1, firstPageOnly: true);
	Sample.Report((string)customer["Company"], doc.Save(Sample.Out("word-letterhead/" + Slug(customer) + ".pdf")));
}

Sample.Title("All letters in one PDF (MergeAll), the letterhead under every page, a DRAFT watermark over them");
using (MergedDocument all = template.MergeAll(customers))
using (var doc = new TwinpageDocument(Sample.Pdf()))
{
	doc.Append(all.OpenDocx());
	doc.AddLayer(letterhead, -1, firstPageOnly: true);
	doc.AddLayer(Sample.Doc("stamp-draft.pdf"), 1, firstPageOnly: true);
	Sample.Report("all letters, draft", doc.Save(Sample.Out("all-letters-draft.pdf")));
}

Sample.Title("All letters in one PDF, each letter with its own first-page letterhead");
{
	// the page ranges come from the page count of each letter, measured with a first conversion
	using var doc = new TwinpageDocument(Sample.Pdf());
	int page = 1;
	foreach (Dictionary<string, object> customer in customers)
	{
		using MergedDocument letter = template.Merge(customer);
		int pages;
		using (var measure = new MemoryStream())
			pages = letter.Save(measure, Sample.Pdf()).PageCount;
		doc.Append(letter.OpenDocx());
		doc.AddLayer(letterhead, -1, page, page);
		if (pages > 1)
			doc.AddLayer(continuation, -1, page + 1, page + pages - 1, firstPageOnly: true);
		page += pages;
	}
	ConversionResult r = Sample.Report("all letters", doc.Save(Sample.Out("all-letters.pdf")));
	Sample.Expect(r.PageCount == page - 1, "the page count adds up");
}

Sample.Title("The file copy: letterhead under, a COPY stamp (Word) over every page");
{
	using MergedDocument letter = template.Merge(customers[0]);
	using var doc = new TwinpageDocument(Sample.Pdf());
	doc.Append(letter.OpenDocx());
	doc.AddLayer(letterhead, -1, 1, 1);
	doc.AddLayer(continuation, -1, 2, 0, firstPageOnly: true);
	doc.AddLayer(Sample.Doc("stamp-copy.docx"), 1, firstPageOnly: true);
	Sample.Report("file copy", doc.Save(Sample.Out("file-copy.pdf")));
}

return Sample.ExitCode;

static string Slug(Dictionary<string, object> customer) =>
	string.Concat(((string)customer["Company"]).Where(char.IsLetterOrDigit).Take(24));
