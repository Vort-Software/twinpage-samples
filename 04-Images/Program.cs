using Twinpage;

// Twinpage sample: pages as images. PNG, JPEG, BMP and GIF write one file per page; TIFF one multi-page file; SVG and EMF are
// vector formats. ImageOptions sets the resolution and the pages; the output path may be a file name (name-1.png, name-2.png...)
// or a folder.
Sample.Start(args, "Twinpage: pages as images");
string report = Sample.Doc("report.docx");

Sample.Title("PNG, every page at 96 dpi (the default)");
Sample.Report("PNG", Converter.Convert(report, Sample.Out("png/report.png"), Sample.WithFonts(new ImageOptions(OutputFormat.Png))));

Sample.Title("PNG, page 1 only, 200 dpi (a thumbnail or a preview)");
{
	var options = Sample.WithFonts(new ImageOptions(OutputFormat.Png) { Dpi = 200, FirstPage = 1, LastPage = 1 });
	ConversionResult r = Sample.Report("PNG page 1", Converter.Convert(report, Sample.Out("preview/page1.png"), options));
	Sample.Expect(r.OutputFiles.Count == 1, "one file for one page");
}

Sample.Title("JPEG, BMP and GIF, pages 2 to 3");
foreach (OutputFormat format in new[] { OutputFormat.Jpeg, OutputFormat.Bmp, OutputFormat.Gif })
{
	var options = Sample.WithFonts(new ImageOptions(format) { Dpi = 120, FirstPage = 2, LastPage = 3 });
	string ext = format == OutputFormat.Jpeg ? "jpg" : format.ToString().ToLowerInvariant();
	ConversionResult r = Sample.Report(format.ToString(), Converter.Convert(report, Sample.Out(ext + "/report." + ext), options));
	Sample.Expect(r.OutputFiles.Count == 2, format + ": two files for pages 2-3");
}

Sample.Title("TIFF: one multi-page file, LZW and fax (CCITT G4) compression");
foreach (TiffCompression compression in new[] { TiffCompression.Lzw, TiffCompression.Ccitt4 })
{
	var options = Sample.WithFonts(new ImageOptions(OutputFormat.Tiff) { TiffCompression = compression });
	ConversionResult r = Sample.Report("TIFF " + compression, Converter.Convert(report, Sample.Out("report-" + compression + ".tif"), options));
	Sample.Expect(r.OutputFiles.Count == 1, "TIFF: one file");
}

Sample.Title("SVG and EMF (vector)");
Sample.Report("SVG", Converter.Convert(Sample.Doc("slides.pptx"), Sample.Out("svg/slides.svg"), Sample.WithFonts(new ConversionOptions(OutputFormat.Svg))));
Sample.Report("EMF", Converter.Convert(Sample.Doc("budget.xlsx"), Sample.Out("emf/budget.emf"), Sample.WithFonts(new ConversionOptions(OutputFormat.Emf))));

Sample.Title("Into a stream: the first selected page");
using (var ms = new MemoryStream())
{
	// streams take one image: the first page of the selection (here page 2)
	var options = Sample.WithFonts(new ImageOptions(OutputFormat.Png) { FirstPage = 2, LastPage = 2 });
	Sample.Report("PNG to a stream", Converter.Convert(File.OpenRead(report), ms, options));
	Sample.Write("report-page2.png", ms.ToArray());
	Sample.Expect(ms.Length > 0 && ms.GetBuffer()[1] == (byte)'P', "a PNG in the stream");
}

return Sample.ExitCode;
