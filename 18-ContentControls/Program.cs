using System.Globalization;
using System.Xml.Linq;
using Twinpage;

// Twinpage sample: content controls (Word's Developer tab). A control is matched with the data by its tag or its title and
// takes the value in its own style: text, a date in the control's format, an item of a drop-down list, true / false for a check
// box, a picture, a document fragment for a rich text control.
//   content-controls.docx   text, date, drop-down, combo box, check box, rich text and picture controls
//   xml-binding.docx        controls bound by XPath to a custom XML part: MergeXml replaces the part
//   group-controls.docx     controls inside group controls (a protected block whose fields are filled)
//   building-blocks.docx    building block gallery controls: the value names a building block of the template
//   equations.docx          equation controls: Word's linear format (c^2=a^2+b^2) or an equation from another document
Sample.Start(args, "Twinpage: content controls");
var culture = CultureInfo.GetCultureInfo("en-GB");

Sample.Title("Text, date, drop-down, combo box, check box, rich text, picture");
{
	Template template = Template.Load(Sample.MailMerge("content-controls.docx"), new MergeOptions { Culture = culture });
	var data = (Dictionary<string, object>)Sample.ReadJson(Sample.MailMerge("content-controls.json"));
	data["Logo"] = new MergeImage(File.ReadAllBytes(Sample.Image("logo.png")), 150, 50);   // largest size in points
	using MergedDocument doc = template.Merge(data);
	Sample.Warnings(doc);
	Sample.Report("contract", doc.Save(Sample.Out("contract.pdf"), Sample.Pdf()));
}

Sample.Title("Matching by title only, keeping the controls in the DOCX, keeping placeholder text");
{
	var options = new MergeOptions
	{
		MatchControlsBy = ControlMatch.Title,    // TagThenTitle (default), Tag or Title
		KeepControls = true,                     // the values stay inside their controls (matters for DOCX output)
		KeepPlaceholderText = true,              // controls without data keep "Click or tap here to enter text."
		Culture = culture,
	};
	Template template = Template.Load(Sample.MailMerge("content-controls.docx"), options);
	using MergedDocument doc = template.Merge(new { Manager = "Tom Baker" });   // only the control titled "Manager" matches
	Sample.Warnings(doc);
	doc.Save(Sample.Out("contract-controls-kept.docx"));
	Sample.Report("contract", doc.Save(Sample.Out("contract-by-title.pdf"), Sample.Pdf()));
}

Sample.Title("XML data binding: MergeXml");
{
	Template template = Template.Load(Sample.MailMerge("xml-binding.docx"), new MergeOptions { Culture = culture });
	using MergedDocument doc = template.MergeXml(XDocument.Load(Sample.MailMerge("xml-binding.xml")));
	Sample.Warnings(doc);
	Sample.Report("bound contract", doc.Save(Sample.Out("xml-binding.pdf"), Sample.Pdf()));
}

Sample.Title("Controls inside group controls");
{
	Template template = Template.Load(Sample.MailMerge("group-controls.docx"), new MergeOptions { Culture = culture });
	using MergedDocument doc = template.MergeJson(File.ReadAllText(Sample.MailMerge("group-controls.json")));
	Sample.Warnings(doc);
	Sample.Report("statement", doc.Save(Sample.Out("group-controls.pdf"), Sample.Pdf()));
}

Sample.Title("Building block gallery controls");
{
	Template template = Template.Load(Sample.MailMerge("building-blocks.docx"), new MergeOptions { Culture = culture });
	using MergedDocument doc = template.MergeJson(File.ReadAllText(Sample.MailMerge("building-blocks.json")));
	Sample.Warnings(doc);
	Sample.Report("contract", doc.Save(Sample.Out("building-blocks.pdf"), Sample.Pdf()));
}

Sample.Title("Equation controls");
{
	Template template = Template.Load(Sample.MailMerge("equations.docx"), new MergeOptions { Culture = culture });
	var data = (Dictionary<string, object>)Sample.ReadJson(Sample.MailMerge("equations.json"));
	data["Frag"] = MergeFragment.FromFile(Sample.MailMerge("equation-fragment.docx"));    // an equation from another document
	using MergedDocument doc = template.Merge(data);
	Sample.Warnings(doc);
	Sample.Report("calculation", doc.Save(Sample.Out("equations.pdf"), Sample.Pdf()));
}

return Sample.ExitCode;
