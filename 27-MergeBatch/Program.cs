using System.Collections.Concurrent;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Text.Json;
using Twinpage;

// Twinpage sample: mail merge in bulk. A Template is read once and is thread-safe: merge and convert many records in parallel.
//   - one PDF per record, in parallel;
//   - all records in one PDF: MergeAll (one section per record, page numbers restart) or TwinpageDocument (append each);
//   - PDF/A-3b with the record attached as JSON (an archive copy that carries its data);
//   - DOCX output for people who still want to edit the letter.
// Template: Data/mail-merge/invoice-letter.docx; 200 generated records.
Sample.Start(args, "Twinpage: mail merge in bulk");
var culture = CultureInfo.GetCultureInfo("en-GB");
Template template = Template.Load(Sample.MailMerge("invoice-letter.docx"), new MergeOptions { Culture = culture });
string[] cities = { "Riverton", "Elmford", "Lakeside", "Northgate" };
var records = Enumerable.Range(1, 200).Select(i => new Dictionary<string, object>
{
	["CustomerId"] = "C-" + (2000 + i),
	["ContactName"] = "Customer " + i,
	["Balance"] = Math.Round(50m + i * 37.25m % 3000m, 2),
	["InvoiceNo"] = "INV-" + (28000 + i),
	["InvoiceDate"] = new DateTime(2026, 11, 1).AddDays(i % 30),
	["City"] = cities[i % cities.Length],
}).ToList();

Sample.Title("One PDF per record, in parallel");
{
	var sw = Stopwatch.StartNew();
	var failed = new ConcurrentBag<string>();
	int pages = 0;
	Parallel.ForEach(records, new ParallelOptions { MaxDegreeOfParallelism = Environment.ProcessorCount }, record =>
	{
		try
		{
			using MergedDocument doc = template.Merge(record);
			ConversionResult r = doc.Save(Sample.Out("letters/" + record["CustomerId"] + ".pdf"), Sample.Pdf());
			Interlocked.Add(ref pages, r.PageCount);
		}
		catch (Exception e)
		{
			failed.Add(record["CustomerId"] + ": " + e.Message);
		}
	});
	Console.WriteLine("  " + records.Count + " letters, " + pages + " pages in " + sw.Elapsed.TotalSeconds.ToString("F1") + " s (" +
		Environment.ProcessorCount + " threads) -> " + Sample.Out("letters"));
	foreach (string f in failed)
		Console.WriteLine("  failed " + f);
	Sample.Expect(failed.IsEmpty && pages >= records.Count, "every letter converted");
}

Sample.Title("All records in one PDF: MergeAll");
using (MergedDocument all = template.MergeAll(records))
{
	ConversionResult r = Sample.Report("MergeAll", all.Save(Sample.Out("all-letters.pdf"), Sample.Pdf()));
	Sample.ExpectLicensed(r.PageCount == records.Count, "one page per record");
}

Sample.Title("Selected records in one PDF: TwinpageDocument.Append");
using (var doc = new TwinpageDocument(Sample.Pdf()))
{
	foreach (var record in records.Where(r => (decimal)r["Balance"] > 2500m))
		using (MergedDocument letter = template.Merge(record))
			doc.Append(letter.OpenDocx());
	Sample.Report("balance over 2,500", doc.Save(Sample.Out("large-balances.pdf")));
}

Sample.Title("PDF/A-3b archive copy with the record attached");
{
	var record = records[0];
	using MergedDocument doc = template.Merge(record);
	PdfOptions options = Sample.Pdf();
	options.Conformance = PdfConformance.PdfA3b;
	options.Metadata.Title = "Invoice reminder " + record["InvoiceNo"];
	options.Attachments.Add(new PdfAttachment("record.json", Encoding.UTF8.GetBytes(JsonSerializer.Serialize(record)))
	{
		MimeType = "application/json",
		Description = "The data of this letter",
	});
	string output = Sample.Out("archive-" + record["CustomerId"] + ".pdf");
	Sample.Report("PDF/A-3b + record.json", doc.Save(output, options));
	Sample.ExpectLicensed(Sample.PdfContains(output, "record.json"), "the record attached");
}

Sample.Title("DOCX: the merged Word documents");
foreach (var record in records.Take(3))
	using (MergedDocument doc = template.Merge(record))
	{
		using FileStream fs = File.Create(Sample.Out("docx/" + record["CustomerId"] + ".docx"));
		doc.SaveDocx(fs);
		Console.WriteLine("  -> " + fs.Name + " (" + fs.Length.ToString("N0") + " bytes)");
	}

return Sample.ExitCode;
