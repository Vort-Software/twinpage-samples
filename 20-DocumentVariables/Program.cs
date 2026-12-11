using System.Globalization;
using Twinpage;

// Twinpage sample: DOCVARIABLE and DOCPROPERTY fields. MergeData carries values that are not data fields:
//   Variables   document variables, shown by DOCVARIABLE fields (with their switches: \* Upper, \# "#,##0.00")
//   Properties  built-in properties (Title, Subject, Author, Keywords, Category, Comments...) and custom ones (ContractNo),
//               shown by DOCPROPERTY fields; the built-in ones also become the metadata of the PDF
//   Fields      named field values; Data an object whose members are fields
// Template: Data/mail-merge/document-variables.docx (the variables appear in the text and in the page header).
Sample.Start(args, "Twinpage: document variables and properties");
Template template = Template.Load(Sample.MailMerge("document-variables.docx"), new MergeOptions { Culture = CultureInfo.GetCultureInfo("en-GB") });

Sample.Title("Variables and properties of one contract");
var data = new MergeData
{
	Variables = { ["Client"] = "Northgate Offices Ltd", ["Amount"] = 1250.5m },
	Properties = { ["ContractNo"] = "C-2026-118", ["Title"] = "Supply contract C-2026-118", ["Author"] = "Legal department" },
};
using (MergedDocument doc = template.Merge(data))
{
	// "NoSuchVariable" is not set: Word shows "Error! No document variable supplied." and the merge lists it in the warnings
	Sample.Warnings(doc);
	string output = Sample.Out("contract.pdf");
	PdfOptions pdf = Sample.Pdf();
	pdf.Conformance = PdfConformance.PdfA3b;
	Sample.Report("contract", doc.Save(output, pdf));
	Sample.ExpectLicensed(Sample.PdfContains(output, "Supply contract C-2026-118"), "the Title property as PDF metadata");
}

Sample.Title("MergeAll: every record's section shows its own variables");
{
	var records = new[]
	{
		new MergeData { Variables = { ["Client"] = "Riverton Council", ["Amount"] = 980m }, Properties = { ["ContractNo"] = "C-2026-119" } },
		new MergeData { Variables = { ["Client"] = "Elmford Schools Trust", ["Amount"] = 4300m }, Properties = { ["ContractNo"] = "C-2026-120" } },
	};
	using MergedDocument doc = template.MergeAll(records);
	Sample.Warnings(doc);
	Sample.Report("two contracts", doc.Save(Sample.Out("contracts.pdf"), Sample.Pdf()));
}

return Sample.ExitCode;
