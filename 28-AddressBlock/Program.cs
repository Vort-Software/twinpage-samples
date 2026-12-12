using System.Globalization;
using Twinpage;

// Twinpage sample: Word's address block and greeting line. ADDRESSBLOCK and GREETINGLINE are the fields Word's "Address Block"
// and "Greeting Line" buttons insert: they are built from Word's address fields (Title, First Name, Last Name, Company,
// Address 1, City, Postal Code, Country...) of each record, not from one column.
//   address-letter.docx    a letter with ADDRESSBLOCK \d (each address in the order of its country: "San Francisco, CA 94105",
//                          "1010 Wien"; the country line left out for the home country \e "United Kingdom") and GREETINGLINE
//                          ("Dear Ms Kent,"; without a title "Dear Karl Weber,"; without any name the \e text "Dear Sir or Madam,")
//   address-list.csv       the recipients, columns named as Word names its address fields - no mapping needed
//   address-list-crm.csv   other column names: MergeOptions.FieldMap maps Word's address fields to them
Sample.Start(args, "Twinpage: address block and greeting line");
var culture = CultureInfo.GetCultureInfo("en-GB");

Sample.Title("Letters to an address list (CSV), one PDF with a section per letter");
Template template = Template.Load(Sample.MailMerge("address-letter.docx"), new MergeOptions { Culture = culture });
MergeDataSource list = MergeDataSource.FromCsv(Sample.MailMerge("address-list.csv"));
using (MergedDocument doc = template.MergeAll(list))
{
	Sample.Warnings(doc);
	Sample.Report("letters", doc.Save(Sample.Out("letters.pdf"), Sample.Pdf()));
	string xml = Sample.DocxPart(doc.ToDocx(), "word/document.xml");
	Sample.Expect(xml.Contains("San Francisco, CA 94105"), "a US address: city, state and ZIP code on one line");
	Sample.Expect(xml.Contains("1010 Wien"), "an Austrian address: the postal code before the city");
	Sample.Expect(xml.Contains("Dear Ms Kent,") && xml.Contains("Dear Karl Weber,") && xml.Contains("Dear Sir or Madam,"),
		"greetings with the title, with the full name when there is no title, and the fallback text");
	Sample.Expect(!xml.Contains(">United Kingdom<"), "no country line for the home country");
}

Sample.Title("One letter per recipient, as DOCX");
for (int i = 0; i < list.Count; i++)
	using (MergedDocument doc = template.Merge(list.Records[i]))
		doc.Save(Sample.Out("docx/letter-" + (i + 1) + ".docx"));
Console.WriteLine("  -> " + Sample.Out("docx"));

Sample.Title("Other column names: FieldMap (Word's address field -> data column)");
var options = new MergeOptions { Culture = culture };
options.FieldMap["Courtesy Title"] = "Salutation";
options.FieldMap["First Name"] = "GivenName";
options.FieldMap["Last Name"] = "Surname";
options.FieldMap["Company"] = "Account";
options.FieldMap["Address 1"] = "Street";
options.FieldMap["City"] = "Town";
options.FieldMap["Postal Code"] = "Zip";
options.FieldMap["Country or Region"] = "CountryName";
Template mapped = Template.Load(Sample.MailMerge("address-letter.docx"), options);
using (MergedDocument doc = mapped.MergeAll(MergeDataSource.FromCsv(Sample.MailMerge("address-list-crm.csv"))))
{
	Sample.Warnings(doc);
	Sample.Report("CRM export", doc.Save(Sample.Out("letter-crm.pdf"), Sample.Pdf()));
	Sample.Expect(Sample.DocxPart(doc.ToDocx(), "word/document.xml").Contains("Dear Mrs Chen,"), "the greeting from the mapped columns");
}

return Sample.ExitCode;
