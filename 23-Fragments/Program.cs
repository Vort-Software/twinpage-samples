using System.Globalization;
using Twinpage;

// Twinpage sample: document fragments. A rich text content control takes the content of another Word document - paragraphs,
// tables, lists, pictures - as a MergeFragment, a MergedDocument or DOCX bytes. The styles and the list numbering of the fragment
// come along; styles the template already has keep the template's look (Word's "use destination styles").
//   fragments.docx               a contract: a block control (Terms) and a control inside a line (Note)
//   fragment-inline-table.docx   a fragment with a table put into a control inside a line: the paragraph is split around the
//                                table, as Word's Insert File does
Sample.Start(args, "Twinpage: fragments");
var culture = CultureInfo.GetCultureInfo("en-GB");

Sample.Title("Fragments from files: a block with a style, a numbered list and a table; a short inline fragment");
Template contract = Template.Load(Sample.MailMerge("fragments.docx"), new MergeOptions { Culture = culture });
using (MergedDocument doc = contract.Merge(new
{
	Terms = MergeFragment.FromFile(Sample.MailMerge("fragment-terms.docx")),
	Note = MergeFragment.FromFile(Sample.MailMerge("fragment-inline.docx")),
}))
{
	Sample.Warnings(doc);
	Sample.Report("contract", doc.Save(Sample.Out("contract.pdf"), Sample.Pdf()));
}

Sample.Title("A table into a control inside a line");
Template agreement = Template.Load(Sample.MailMerge("fragment-inline-table.docx"), new MergeOptions { Culture = culture });
using (MergedDocument doc = agreement.Merge(new { Terms = new MergeFragment(File.ReadAllBytes(Sample.MailMerge("fragment-table.docx"))) }))
{
	Sample.Warnings(doc);
	Sample.Report("agreement", doc.Save(Sample.Out("agreement.pdf"), Sample.Pdf()));
}

Sample.Title("The result of one merge as a fragment of another");
{
	// fill the terms first (here: bookmarks of the certificate template stand for any template of yours), then put the merged
	// document into the contract
	Template certificate = Template.Load(Sample.MailMerge("bookmarks.docx"), new MergeOptions { Culture = culture });
	using MergedDocument inner = certificate.Merge(new { CertificateNo = "CU-2026-0099", FullName = "Alex Jordan", CourseTitle = "Safe driving", Score = "88", Issued = "01/12/2026" });
	using MergedDocument doc = contract.Merge(new { Terms = inner, Note = "as agreed" });
	Sample.Warnings(doc);
	Sample.Report("contract with a certificate", doc.Save(Sample.Out("contract-nested.pdf"), Sample.Pdf()));
}

return Sample.ExitCode;
