using System.Data;
using System.Globalization;
using System.Text.Json;
using System.Xml.Linq;
using Twinpage;

// Twinpage sample: where the merge data comes from. One template (Data/mail-merge/invoice-letter.docx, Word MERGEFIELDs) filled
// from every kind of source: .NET objects, dictionaries, DataTable / DataRow / IDataReader, JSON, XML, a CSV file and a Word data
// document. Template.Load reads the template once; Merge fills it with one record, MergeAll with all of them (Word's
// "Finish & Merge": one section per record). Every MergedDocument can be saved as PDF, images or DOCX.
Sample.Start(args, "Twinpage: mail merge data sources");

// Culture: how text values are parsed as numbers and dates, and the decimal symbol of \# pictures (null: the current culture,
// as Word uses the Windows region). Fixed here so the samples give the same output everywhere.
var options = new MergeOptions { Culture = CultureInfo.GetCultureInfo("en-GB") };
Template template = Template.Load(Sample.MailMerge("invoice-letter.docx"), options);

Sample.Title("A .NET object (anonymous type, class, record)");
using (MergedDocument doc = template.Merge(new
{
	CustomerId = "C-1001",
	ContactName = "Laura Kent",
	Balance = 1840.50m,
	InvoiceNo = "INV-27001",
	InvoiceDate = new DateTime(2026, 11, 2),
	City = "Elmford",
}))
	Save(doc, "object.pdf");

Sample.Title("A record (any class: its public properties and fields are the field names)");
using (MergedDocument doc = template.Merge(new Customer("C-1002", "Tom Baker", 320m, "INV-27014", new DateTime(2026, 11, 9), "Riverton")))
	Save(doc, "record.pdf");

Sample.Title("A dictionary");
var values = new Dictionary<string, object>
{
	["CustomerId"] = "C-1003",
	["ContactName"] = "Mei Chen",
	["Balance"] = 4100m,
	["InvoiceNo"] = "INV-27022",
	["InvoiceDate"] = new DateTime(2026, 11, 15),
	["City"] = "Lakeside",
};
using (MergedDocument doc = template.Merge(values))
	Save(doc, "dictionary.pdf");

Sample.Title("JSON: one object with MergeJson, an array with MergeAll");
using (JsonDocument json = JsonDocument.Parse(File.ReadAllText(Sample.MailMerge("customers.json"))))
using (MergedDocument doc = template.MergeJson(json.RootElement[0].GetRawText()))
	Save(doc, "json-one.pdf");
using (MergedDocument doc = template.MergeAll(Sample.ReadJson(Sample.MailMerge("customers.json"))))
	Save(doc, "json-all.pdf");

Sample.Title("XML: element names are the field names");
using (MergedDocument doc = template.MergeXml(XDocument.Load(Sample.MailMerge("customers.xml"))))
	Save(doc, "xml.pdf");

Sample.Title("DataTable: all rows in one document, one document per DataRow, an IDataReader");
DataTable table = Sample.ReadCsv(Sample.MailMerge("customers.csv"));     // any DataTable: from a database, a CSV file...
using (MergedDocument doc = template.MergeAll(table))
	Save(doc, "datatable-all.pdf");
foreach (DataRow row in table.Rows)
	using (MergedDocument doc = template.Merge(row))
		Save(doc, "letters/" + row["CustomerId"] + ".pdf");
using (IDataReader reader = table.CreateDataReader())                     // SqlDataReader, NpgsqlDataReader... work the same way
using (MergedDocument doc = template.MergeAll(reader))
	Save(doc, "datareader-all.pdf");

Sample.Title("A Word data document (a table, first row = field names), as Word's mail merge uses");
using (MergedDocument doc = template.MergeAll(Sample.ReadWordTable(Sample.MailMerge("customers-data.docx"))))
	Save(doc, "word-data-source.pdf");

Sample.Title("Warnings: a field the data does not have");
using (MergedDocument doc = template.Merge(new { CustomerId = "C-1004", ContactName = "Ann Lee" }))
{
	Sample.Expect(doc.Warnings.Count > 0, "warnings for the missing fields");
	Save(doc, "warnings.pdf");
}

Sample.Title("Empty values: paragraphs removed (default, like Word) or kept");
var keep = Template.Load(Sample.MailMerge("invoice-letter.docx"), new MergeOptions { EmptyValue = EmptyValue.Keep, Culture = options.Culture });
using (MergedDocument doc = keep.Merge(new { CustomerId = "C-1005", ContactName = "Ann Lee", Balance = 0m, InvoiceNo = "INV-1", InvoiceDate = DateTime.Today, City = "" }))
	Save(doc, "empty-kept.pdf");

Sample.Title("Only some template styles: MergeSources");
// MergeFields only: text markers, content controls, bookmarks, variables and form fields are left as they are
var fieldsOnly = Template.Load(Sample.MailMerge("invoice-letter.docx"), new MergeOptions { Sources = MergeSources.MergeFields, Culture = options.Culture });
using (MergedDocument doc = fieldsOnly.Merge(values))
	Save(doc, "merge-fields-only.pdf");

Sample.Title("DOCX output: the merged Word document");
using (MergedDocument doc = template.Merge(values))
{
	doc.Save(Sample.Out("dictionary.docx"));                 // a .docx path without options writes the DOCX
	byte[] docx = doc.ToDocx();                              // or the bytes, SaveDocx(stream), OpenDocx()
	Sample.Expect(docx.Length > 0 && docx[0] == 'P' && docx[1] == 'K', "a DOCX package");
	Console.WriteLine("  -> " + Sample.Out("dictionary.docx") + " (" + docx.Length.ToString("N0") + " bytes)");
}

return Sample.ExitCode;

static void Save(MergedDocument doc, string name)
{
	Sample.Warnings(doc);
	string path = Sample.Out(name);
	Sample.Report(name, doc.Save(path, Sample.Pdf()));
}

record Customer(string CustomerId, string ContactName, decimal Balance, string InvoiceNo, DateTime InvoiceDate, string City);
