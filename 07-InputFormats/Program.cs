using Twinpage;

// Twinpage sample: the input formats. The format is detected from the content (and the file name): DOCX, DOTX / DOCM / DOTM,
// DOC (Word 97-2003), RTF, Word 2003 XML and Flat OPC ("Word XML Document"), PPTX, XLSX. ConversionOptions.InputFormat names it
// when detection should be skipped. Anything else is refused with UnsupportedFormatException.
//   --doc FILE   also convert a Word 97-2003 .doc file of your own (the samples ship no .doc file)
Sample.Start(args, "Twinpage: input formats");

Sample.Title("Detected from the content");
foreach (string name in new[] { "report.docx", "report-template.dotx", "report-flat.xml", "memo-word2003.xml", "price-list.rtf" })
{
	ConversionResult r = Sample.Report(name, Converter.Convert(Sample.Doc(name), Sample.Out(name.Replace('.', '-') + ".pdf"), Sample.Pdf()));
	Console.WriteLine("    detected: " + r.InputFormat);
}
string doc = Sample.Option(args, "--doc");
if (doc != null)
	Sample.Report(Path.GetFileName(doc), Converter.Convert(doc, Sample.Out("doc.pdf"), Sample.Pdf()));

Sample.Title("Named explicitly (a stream without a file name)");
{
	PdfOptions options = Sample.Pdf();
	options.InputFormat = InputFormat.Rtf;
	using var input = File.OpenRead(Sample.Doc("price-list.rtf"));
	using var output = File.Create(Sample.Out("price-list-stream.pdf"));
	Sample.Report("RTF stream", Converter.Convert(input, output, options));
}

Sample.Title("Not an Office document");
foreach (string name in new[] { "letterhead.pdf", "invoice-cii.xml" })
{
	try
	{
		Converter.Convert(Sample.Doc(name), Sample.Out("never.pdf"));
		Sample.Expect(false, name + " was accepted");
	}
	catch (UnsupportedFormatException e)
	{
		// a PDF can still be used as a layer (background or stamp): see 10-Backgrounds
		Console.WriteLine("  " + name + ": " + e.Message);
	}
}

return Sample.ExitCode;
