using System.Globalization;
using Twinpage;

// Twinpage sample: text markers - plain text such as {{Name}} or «Name» typed into a Word document. Markers are off until their
// delimiters are listed in MergeOptions.Markers. A marker whose name is in the data is replaced, delimiters included, with the
// value in the formatting of the marker's first character; a format may follow a colon ({{Date:d MMMM yyyy}}, <<Salary:N2>>).
// Word often splits a typed marker into several runs (spell check, an edit in the middle): Twinpage joins them before matching.
//
// Template: Data/mail-merge/text-markers.docx (a job offer), data: text-markers.json.
Sample.Start(args, "Twinpage: text markers");

var options = new MergeOptions
{
	// any number of styles; mixing them in one template is fine
	Markers = { Markers.Guillemets, Markers.Brackets, Markers.AngleBrackets, Markers.Braces, Markers.Dollar, Markers.Percent },
	Culture = CultureInfo.GetCultureInfo("en-GB"),
};
Template template = Template.Load(Sample.MailMerge("text-markers.docx"), options);

Sample.Title("Six marker styles from a JSON record");
using (MergedDocument doc = template.MergeJson(File.ReadAllText(Sample.MailMerge("text-markers.json"))))
{
	// {{Bonus}} is not in the data: it stays in the text and is listed in the warnings
	Sample.Warnings(doc);
	Sample.Expect(doc.Warnings.Any(w => w.Contains("Bonus")), "a warning for {{Bonus}}");
	Sample.Report("offer", doc.Save(Sample.Out("offer.pdf"), Sample.Pdf()));
}

Sample.Title("The same template, names in another case: IgnoreCase");
var ignoreCase = new MergeOptions { IgnoreCase = true, Culture = options.Culture };
foreach (MarkerStyle style in options.Markers)
	ignoreCase.Markers.Add(style);
Template relaxed = Template.Load(Sample.MailMerge("text-markers.docx"), ignoreCase);
using (MergedDocument doc = relaxed.Merge(new Dictionary<string, object>
{
	["firstname"] = "Oliver", ["LASTNAME"] = "Grant", ["startdate"] = new DateTime(2027, 3, 1), ["salary"] = 61250m,
	["position"] = "project manager", ["department"] = "Operations", ["city"] = "Elmford", ["employeeno"] = "E-0418",
	["manager"] = "Helen Ward", ["bonus"] = "2,000 GBP",
}))
{
	Sample.Warnings(doc);
	Sample.Report("offer, any case", doc.Save(Sample.Out("offer-ignore-case.pdf"), Sample.Pdf()));
}

Sample.Title("Only the styles you list: Markers.Of(\"<<\", \">>\")");
{
	// any pair of strings can be delimiters (Markers.Of("[[", "]]")...); they only need to differ from ordinary text
	var own = new MergeOptions { Markers = { Markers.Of("<<", ">>") } };
	Console.WriteLine("  styles: " + string.Join(" ", options.Markers) + " and " + Markers.Of("[[", "]]"));
	using MergedDocument doc = Template.Load(Sample.MailMerge("text-markers.docx"), own).Merge(new { Salary = 70000 });
	// only <<Salary:N2>> is filled here; the others are not markers for these options and stay as text
	Sample.Report("<< >> only", doc.Save(Sample.Out("offer-angle-only.pdf"), Sample.Pdf()));
}

return Sample.ExitCode;
