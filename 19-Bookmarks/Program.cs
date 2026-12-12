using System.Globalization;
using Twinpage;

// Twinpage sample: bookmarks as merge targets. A bookmark named like a data field gets the value: the text of the bookmark is
// replaced (in the formatting of its first character), an empty bookmark gets the value at its place. Word's own hidden
// bookmarks such as _GoBack are left alone.
//   bookmarks.docx         a certificate: text bookmarks, an empty bookmark (Score), a bookmark in a table cell
//   bookmarks-cells.docx   bookmarks that span table cells, and one from a cell to the paragraph after the table: as in Word,
//                          a bookmark across cells covers whole rows, and the value takes the formatting of the first character
//                          of the first cell of the row where the bookmark starts ("Remark", bold) - the value is bold even in
//                          the paragraph after the table
Sample.Start(args, "Twinpage: bookmarks");
var culture = CultureInfo.GetCultureInfo("en-GB");

Sample.Title("Certificates: one PDF per graduate, only bookmarks are filled");
Template certificate = Template.Load(Sample.MailMerge("bookmarks.docx"), new MergeOptions
{
	Sources = MergeSources.Bookmarks,     // only bookmarks; other text that looks like a field is left alone
	Culture = culture,
});
var graduates = (List<object>)Sample.ReadJson(Sample.MailMerge("bookmarks.json"));
foreach (Dictionary<string, object> g in graduates)
	using (MergedDocument doc = certificate.Merge(g))
	{
		Sample.Warnings(doc);
		Sample.Report((string)g["CertificateNo"], doc.Save(Sample.Out("certificates/" + g["CertificateNo"] + ".pdf"), Sample.Pdf()));
	}

Sample.Title("Bookmarks across table cells");
Template spec = Template.Load(Sample.MailMerge("bookmarks-cells.docx"), new MergeOptions { Culture = culture });
using (MergedDocument doc = spec.MergeJson(File.ReadAllText(Sample.MailMerge("bookmarks-cells.json"))))
{
	Sample.Warnings(doc);
	Sample.Report("specification", doc.Save(Sample.Out("bookmarks-cells.pdf"), Sample.Pdf()));
	string xml = Sample.DocxPart(doc.ToDocx(), "word/document.xml");
	Sample.Expect(xml.Contains("Final version") && xml.Contains("Specification total: 35 GBP"), "both bookmark values in the document");
}

return Sample.ExitCode;
