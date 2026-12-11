using Twinpage;

// Twinpage sample: the simplest conversions - one call per document.
//
//   convert                                    converts the sample documents (Word, Excel, PowerPoint) to PDF
//   convert in.docx out.pdf                    any supported input; the output format follows the extension
//   convert in.docx out/                       a folder: the file name comes from the input
//   convert in.xlsx out.png                    images: one file per page (out-1.png, out-2.png ...)
//
// Inputs: .docx .dotx .docm .dotm .doc .rtf .xml (Word 2003 XML, Flat OPC) .pptx .xlsx.
// Outputs: .pdf .png .jpg .bmp .gif .tif .emf .svg.
// Common options: --license KEY (or TWINPAGE_LICENSE), --fonts DIR (or TWINPAGE_FONTS), --out DIR.
string[] files = args.Where((a, i) => !a.StartsWith("--") && (i == 0 || !args[i - 1].StartsWith("--"))).ToArray();
Sample.Start(args, "Twinpage: convert documents");

if (files.Length == 2)
{
	// Converter.Convert(input, output): the output format comes from the extension of the output path
	try
	{
		ConversionResult r = Converter.Convert(files[0], files[1]);
		Sample.Report(Path.GetFileName(files[0]), r);
	}
	catch (UnsupportedFormatException e)
	{
		Console.WriteLine("not a Word, Excel or PowerPoint document: " + e.Message);
		return 1;
	}
	return Sample.ExitCode;
}
if (files.Length != 0)
{
	Console.WriteLine("usage: convert [input output] [--license KEY] [--fonts DIR] [--out DIR]");
	return 2;
}

Sample.Title("Word, Excel and PowerPoint to PDF");
foreach (string name in new[] { "report.docx", "budget.xlsx", "slides.pptx" })
{
	string output = Sample.Out(Path.ChangeExtension(name, ".pdf"));
	// the shortest form: input path, output path; options null = plain PDF
	ConversionResult r = Converter.Convert(Sample.Doc(name), output, Sample.Pdf());
	Sample.Report(name, r);
	Sample.Expect(Sample.IsPdf(output), output + " is not a PDF");
}

Sample.Title("Output format from the extension, output to a folder");
Sample.Report("report.docx -> folder", Converter.Convert(Sample.Doc("report.docx"), Sample.Out("folder") + Path.DirectorySeparatorChar));
Sample.Report("slides.pptx -> PNG", Converter.Convert(Sample.Doc("slides.pptx"), Sample.Out("png/slide.png")));

Sample.Title("Streams: a document from memory to memory");
using (var input = new MemoryStream(File.ReadAllBytes(Sample.Doc("report.docx"))))
using (var output = new MemoryStream())
{
	// with a stream the input format is detected from the content
	ConversionResult r = Converter.Convert(input, output, Sample.Pdf());
	Sample.Report("stream", r);
	Sample.Write("report-from-stream.pdf", output.ToArray());
}

return Sample.ExitCode;
