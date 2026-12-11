using System.Globalization;
using Twinpage;

// Twinpage sample: Match Fields. Word's address fields - MERGEFIELD "First Name" \m, "Last Name", "Courtesy Title", Company,
// "Postal Code"... - do not name a column: Word maps them to the columns of the data source in its Match Fields dialog and saves
// the mapping in the template. Twinpage applies that saved mapping; MergeOptions.FieldMap maps names from code (and wins).
//   match-fields.docx   an invitation with address fields; the template maps them to the columns of match-fields.csv
//                       ("Given name", "Family name", "Organisation", "Zip", "Salutation")
Sample.Start(args, "Twinpage: Match Fields");
var culture = CultureInfo.GetCultureInfo("en-GB");

Sample.Title("The mapping saved in the template, data from CSV");
Template template = Template.Load(Sample.MailMerge("match-fields.docx"), new MergeOptions { Culture = culture });
using (MergedDocument doc = template.MergeAll(Sample.ReadCsv(Sample.MailMerge("match-fields.csv"))))
{
	Sample.Warnings(doc);
	Sample.Report("invitations", doc.Save(Sample.Out("invitations.pdf"), Sample.Pdf()));
}

Sample.Title("A mapping from code: FieldMap (template name -> data name)");
var options = new MergeOptions { Culture = culture };
options.FieldMap["First Name"] = "GivenName";
options.FieldMap["Last Name"] = "Surname";
options.FieldMap["Courtesy Title"] = "Salutation";
options.FieldMap["Company"] = "Employer";
options.FieldMap["Postal Code"] = "Postcode";
Template mapped = Template.Load(Sample.MailMerge("match-fields.docx"), options);
using (MergedDocument doc = mapped.Merge(new { GivenName = "Carla", Surname = "Mendes", Salutation = "Dr", Employer = "Kestrel Clinics Ltd", Postcode = "LS4 2BB", Town = "Lakeside" }))
{
	Sample.Warnings(doc);
	Sample.Report("invitation", doc.Save(Sample.Out("invitation-fieldmap.pdf"), Sample.Pdf()));
}

return Sample.ExitCode;
