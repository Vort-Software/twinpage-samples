using System.Globalization;
using Twinpage;

// Twinpage sample: repeating regions - a table row or a block repeated for each item of a list in the record.
// Template Data/mail-merge/regions.docx (an invoice) uses four kinds at once:
//   - a table row between MERGEFIELD TableStart:Items and TableEnd:Items (the totals row below stays as it is);
//   - paragraphs between {{#each Payments}} and {{/each}};
//   - a list inside one line: {{#each People}}{{Name}} ({{Role}}); {{/each}};
//   - a table row whose cells open and close {{#each Lines}} ... {{/each}};
//   - a repeating section content control (Word 2013 and later) named Stages.
// The data is JSON (regions.json) - and the same invoice from .NET objects, where any IEnumerable is a list.
Sample.Start(args, "Twinpage: repeating regions");
var options = new MergeOptions { Markers = { Markers.Braces }, Culture = CultureInfo.GetCultureInfo("en-GB") };
Template template = Template.Load(Sample.MailMerge("regions.docx"), options);

Sample.Title("From JSON");
using (MergedDocument doc = template.MergeJson(File.ReadAllText(Sample.MailMerge("regions.json"))))
{
	Sample.Warnings(doc);
	Sample.Report("invoice", doc.Save(Sample.Out("invoice-json.pdf"), Sample.Pdf()));
}

Sample.Title("From .NET objects: lists of objects fill the regions");
var invoice = new
{
	Number = "2026-042",
	Client = "Kestrel Clinics Ltd",
	Total = 2280m,
	Items = Enumerable.Range(1, 12).Select(i => new { Service = "Consulting day " + i, Qty = 1, Amount = 190m }).ToList(),
	Payments = new[] { new { Date = new DateTime(2026, 12, 1), Sum = 1140m }, new { Date = new DateTime(2027, 1, 1), Sum = 1140m } },
	People = new[] { new { Name = "Tom Baker", Role = "account manager" } },
	Lines = new[] { new { Item = "Travel", Qty = 3 } },
	Stages = new[] { new { Stage = "Kick-off", Due = "1 Dec 2026" }, new { Stage = "Review", Due = "15 Jan 2027" } },
};
using (MergedDocument doc = template.Merge(invoice))
{
	Sample.Warnings(doc);
	Sample.Report("invoice", doc.Save(Sample.Out("invoice-objects.pdf"), Sample.Pdf()));
}

Sample.Title("Empty lists: the regions disappear");
using (MergedDocument doc = template.Merge(new
{
	Number = "2026-043", Client = "Lakeside Foods Ltd", Total = 0m,
	Items = Array.Empty<object>(), Payments = Array.Empty<object>(), People = Array.Empty<object>(), Lines = Array.Empty<object>(), Stages = Array.Empty<object>(),
}))
{
	Sample.Warnings(doc);
	Sample.Report("empty invoice", doc.Save(Sample.Out("invoice-empty.pdf"), Sample.Pdf()));
}

return Sample.ExitCode;
