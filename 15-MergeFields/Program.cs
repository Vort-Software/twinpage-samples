using System.Globalization;
using Twinpage;

// Twinpage sample: templates made with Word's Mailings tab - MERGEFIELD fields. Twinpage fills them as Word does at Finish & Merge,
// with their switches: \* Upper / Caps / Roman / Ordinal, \@ "date picture", \# "number picture", \b and \f (text before and
// after a non-empty value), \* MERGEFORMAT. A paragraph holding nothing but empty fields is removed, as in Word.
//
// The data sources here are Word data documents (a table whose first row names the fields), the classic Word mail merge source.
//   merge-fields.docx + merge-fields-data.docx    the switches
//   labels.docx + labels-data.docx                a label sheet: NEXT moves to the next record inside one page, MERGEREC numbers them
Sample.Start(args, "Twinpage: MERGEFIELD templates");
var options = new MergeOptions { Culture = CultureInfo.GetCultureInfo("en-GB") };

Sample.Title("Format switches, one notice per record");
Template notice = Template.Load(Sample.MailMerge("merge-fields.docx"), options);
var rows = Sample.ReadWordTable(Sample.MailMerge("merge-fields-data.docx"));
for (int i = 0; i < rows.Rows.Count; i++)
	using (MergedDocument doc = notice.Merge(rows.Rows[i]))
	{
		Sample.Warnings(doc);
		Sample.Report("notice " + (i + 1), doc.Save(Sample.Out("notice-" + (i + 1) + ".pdf"), Sample.Pdf()));
	}

Sample.Title("Label sheet: four labels per page, six records = two pages");
Template labels = Template.Load(Sample.MailMerge("labels.docx"), options);
using (MergedDocument doc = labels.MergeAll(Sample.ReadWordTable(Sample.MailMerge("labels-data.docx"))))
{
	Sample.Warnings(doc);
	ConversionResult r = Sample.Report("labels", doc.Save(Sample.Out("labels.pdf"), Sample.Pdf()));
	Sample.Expect(r.PageCount == 2, "six records on two sheets");
}

Sample.Title("The same labels as PNG");
using (MergedDocument doc = labels.MergeAll(Sample.ReadWordTable(Sample.MailMerge("labels-data.docx"))))
	Sample.Report("labels PNG", doc.Save(Sample.Out("png/labels.png"), Sample.WithFonts(new ImageOptions { Dpi = 72 })));

return Sample.ExitCode;
