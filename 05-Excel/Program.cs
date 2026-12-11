using Twinpage;

// Twinpage sample: Excel workbooks. Twinpage prints a workbook as Excel does: every visible sheet, the print area of a sheet when it
// has one, the print titles (rows repeated on every page), the page setup (orientation, fit to N pages wide), headers and
// footers; hidden sheets are left out. Data/documents/budget.xlsx has a "Summary" sheet with a print area and a chart, an
// "Orders" sheet of 180 rows (landscape, one page wide, header row repeated) and a hidden "Lookup" sheet.
Sample.Start(args, "Twinpage: Excel to PDF");
string budget = Sample.Doc("budget.xlsx");

Sample.Title("Workbook to PDF (print areas, print titles, fit to page)");
Sample.Report("budget.xlsx", Converter.Convert(budget, Sample.Out("budget.pdf"), Sample.Pdf()));

Sample.Title("Workbook to PDF/A-2b and to PNG pages");
{
	PdfOptions options = Sample.Pdf();
	options.Conformance = PdfConformance.PdfA2b;
	Sample.Report("PDF/A-2b", Converter.Convert(budget, Sample.Out("budget-pdfa.pdf"), options));
	Sample.Report("PNG", Converter.Convert(budget, Sample.Out("png/budget.png"), Sample.WithFonts(new ImageOptions { Dpi = 110, LastPage = 2 })));
}

Sample.Title("Region: decimal separator and dates of numbers without an explicit format, as Windows' region");
{
	PdfOptions options = Sample.Pdf();
	options.Word.Region = "en-US";      // applies to Excel and PowerPoint charts as well
	Sample.Report("en-US", Converter.Convert(budget, Sample.Out("budget-en-US.pdf"), options));
}

Sample.Title("Fast mode: pages written as they are laid out (long sheets, less memory)");
{
	// Fast mode writes PDF only, needs the output when the conversion starts and has no layers; the output is the same
	PdfOptions options = Sample.Pdf();
	options.Mode = ConversionMode.Fast;
	Sample.Report("Fast", Converter.Convert(budget, Sample.Out("budget-fast.pdf"), options));
	try
	{
		Converter.Convert(budget, Sample.Out("budget-fast.png"), new ImageOptions { Mode = ConversionMode.Fast });
		Sample.Expect(false, "Fast mode with PNG was accepted");
	}
	catch (NotSupportedException e)
	{
		Console.WriteLine("  Fast mode with PNG: " + e.Message);
	}
}

return Sample.ExitCode;
