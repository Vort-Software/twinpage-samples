using System.Globalization;
using Twinpage;

// Twinpage sample: citations and a bibliography. MergeData.Sources brings the sources (books, journal articles, web sites)
// with the data - as records with Tag, SourceType, Author ("Last, First; Last, First", a list of names, or a corporate author),
// Title, Year, City, Publisher, JournalName, Volume, Issue, Pages, InternetSiteTitle, URL... - and MergeData.BibliographyStyle
// picks the style. The CITATION fields (with \p page numbers and several sources) and the BIBLIOGRAPHY field are rebuilt as Word
// writes them.
// The texts are in the language of the field (\l of CITATION, else the language of the paragraph style; the bibliography: the
// language of its style) - Word's words, names and dates for 59 languages.
// Templates: Data/mail-merge/bibliography.docx (English), bibliography-de.docx, bibliography-ru.docx (an empty source list),
// sources: bibliography-sources.json.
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

Sample.Title("In the language of the document: German and Russian");
foreach (string lang in new[] { "de", "ru" })
{
	Template localized = Template.Load(Sample.MailMerge("bibliography-" + lang + ".docx"), new MergeOptions { Culture = CultureInfo.GetCultureInfo(lang) });
	foreach (string style in new[] { "APA", "ISO 690" })
	{
		var data = new MergeData { BibliographyStyle = style };
		foreach (object source in sources)
			data.Sources.Add(source);
		using MergedDocument doc = localized.Merge(data);
		Sample.Warnings(doc);
		Sample.Report(lang + " " + style, doc.Save(Sample.Out("review-" + lang + "-" + style.Replace(' ', '-') + ".pdf"), Sample.Pdf()));
		string xml = Sample.DocxPart(doc.ToDocx(), "word/document.xml");
		// APA: "Abgerufen am" / "Получено" before the date a web page was read
		if (style == "APA")
			Sample.Expect(xml.Contains(lang == "de" ? "Abgerufen am" : "Получено"), lang + ": the words of the language");
	}
}

return Sample.ExitCode;
