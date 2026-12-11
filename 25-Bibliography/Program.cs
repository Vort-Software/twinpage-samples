using System.Globalization;
using Twinpage;

// Twinpage sample: citations and a bibliography. MergeData.Sources brings the sources (books, journal articles, web sites)
// with the data - as records with Tag, SourceType, Author ("Last, First; Last, First", a list of names, or a corporate author),
// Title, Year, City, Publisher, JournalName, Volume, Issue, Pages, InternetSiteTitle, URL... - and MergeData.BibliographyStyle
// picks the style. The CITATION fields (with \p page numbers and several sources) and the BIBLIOGRAPHY field are rebuilt as Word
// writes them.
// Template: Data/mail-merge/bibliography.docx (an empty source list), sources: bibliography-sources.json.
Sample.Start(args, "Twinpage: citations and bibliography");
Template template = Template.Load(Sample.MailMerge("bibliography.docx"), new MergeOptions { Culture = CultureInfo.GetCultureInfo("en-GB") });
var sources = (List<object>)Sample.ReadJson(Sample.MailMerge("bibliography-sources.json"));

foreach (string style in new[] { "APA", "Chicago", "IEEE", "MLA", "ISO 690", "ISO 690 numerical" })
{
	Sample.Title(style);
	var data = new MergeData { BibliographyStyle = style };
	foreach (object source in sources)
		data.Sources.Add(source);
	using MergedDocument doc = template.Merge(data);
	Sample.Warnings(doc);
	Sample.Report(style, doc.Save(Sample.Out("review-" + style.Replace(' ', '-') + ".pdf"), Sample.Pdf()));
}

return Sample.ExitCode;
