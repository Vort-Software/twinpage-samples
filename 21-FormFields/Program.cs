using System.Globalization;
using Twinpage;

// Twinpage sample: legacy Word form fields (Developer > Legacy Tools): text fields with a maximum length and a format
// (UPPERCASE), a number field with a number picture, a drop-down list and a check box. The document is protected for filling in
// forms; the merge fills the fields by their names as Word's form filling would (a value that is not in a drop-down list is
// reported in the warnings and the list is left as it is).
// Template: Data/mail-merge/form-fields.docx (an application form), data: form-fields.json.
Sample.Start(args, "Twinpage: legacy form fields");
Template template = Template.Load(Sample.MailMerge("form-fields.docx"), new MergeOptions { Culture = CultureInfo.GetCultureInfo("en-GB") });

Sample.Title("From JSON");
using (MergedDocument doc = template.MergeJson(File.ReadAllText(Sample.MailMerge("form-fields.json"))))
{
	Sample.Warnings(doc);
	Sample.Report("application", doc.Save(Sample.Out("application.pdf"), Sample.Pdf()));
}

Sample.Title("From an object; a value that is not in the drop-down list");
using (MergedDocument doc = template.Merge(new { Applicant = "Priya Shah", Code = "xy12", Sum = 980, Department = "Finance", Agree = false }))
{
	Sample.Warnings(doc);
	Sample.Expect(doc.Warnings.Any(w => w.Contains("Finance")), "a warning for the value outside the list");
	Sample.Report("application", doc.Save(Sample.Out("application-2.pdf"), Sample.Pdf()));
	doc.Save(Sample.Out("application-2.docx"));      // the DOCX keeps the form fields, filled
}

return Sample.ExitCode;
