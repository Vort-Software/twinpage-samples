using System.Globalization;
using Twinpage;

// Twinpage sample: conditions and computed values.
//   if-fields.docx      Word fields: IF (comparisons, wildcards "River*", nested merge fields), SKIPIF (a record left out),
//                       = formulas with a number picture, FILLIN and ASK (no one to ask: the default \d answer is used),
//                       SET + REF (a bookmark value), MERGESEQ / MERGEREC (numbering)
//   conditions.docx     text markers: {{#if}} ... {{else}} ... {{/if}} as paragraphs and inside a line, {{#unless}}, next to an IF
//                       field; an empty address line removes its paragraph
Sample.Start(args, "Twinpage: conditions");
var culture = CultureInfo.GetCultureInfo("en-GB");

Sample.Title("IF, SKIPIF, formulas, FILLIN, ASK, SET, REF: three records, one is skipped");
Template letters = Template.Load(Sample.MailMerge("if-fields.docx"), new MergeOptions { Culture = culture });
using (MergedDocument doc = letters.MergeAll(Sample.ReadWordTable(Sample.MailMerge("if-fields-data.docx"))))
{
	Sample.Warnings(doc);
	ConversionResult r = Sample.Report("letters", doc.Save(Sample.Out("if-fields.pdf"), Sample.Pdf()));
	Sample.Expect(r.PageCount == 2, "the archived record is skipped: two letters");
}

Sample.Title("FILLIN / ASK answers from the data instead of the default");
using (MergedDocument doc = letters.Merge(new Dictionary<string, object>
{
	["Title"] = "Ms", ["Name"] = "Rosa Diaz", ["Balance"] = 99.5m, ["City"] = "Riverton", ["Qty"] = 4, ["Price"] = 12.25m, ["Status"] = "active",
	// ASK takes the value named like its bookmark (ASK Courier ...), FILLIN the value named like its prompt
	["Courier"] = "Night Express",
	["Who signs the letter?"] = "Customer care",
}))
{
	Sample.Warnings(doc);
	Sample.Report("one letter", doc.Save(Sample.Out("if-fields-answers.pdf"), Sample.Pdf()));
}

Sample.Title("Conditions with markers, two records from JSON");
Template notice = Template.Load(Sample.MailMerge("conditions.docx"), new MergeOptions { Markers = { Markers.Braces }, Culture = culture });
using (MergedDocument doc = notice.MergeAll(Sample.ReadJson(Sample.MailMerge("conditions.json"))))
{
	Sample.Warnings(doc);
	Sample.Report("notices", doc.Save(Sample.Out("conditions.pdf"), Sample.Pdf()));
}

return Sample.ExitCode;
