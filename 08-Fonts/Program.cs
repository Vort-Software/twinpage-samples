using Twinpage;

// Twinpage sample: fonts. FontOptions.Folders lists the folders with the fonts the documents may use (empty: the fonts installed
// on the system). A font the document asks for and that is missing is replaced by a similar one, as Word does, and named in
// ConversionResult.FontSubstitutions; with AllowSubstitution = false a missing font fails the conversion instead.
//   --fonts DIR   the folder for all samples (or TWINPAGE_FONTS); on Linux, for example, a folder with the fonts your documents use
Sample.Start(args, "Twinpage: fonts");
string doc = Sample.Doc("missing-font.docx");

Sample.Title("A missing font is replaced and reported");
{
	ConversionResult r = Sample.Report("missing-font.docx", Converter.Convert(doc, Sample.Out("substituted.pdf"), Sample.Pdf()));
	Sample.Expect(r.FontSubstitutions.Count > 0, "the substitution of \"Nonexistent Sans\" is reported");
}

Sample.Title("Your own font folders (subfolder ByName: fonts used only when a document names them)");
{
	PdfOptions options = new PdfOptions();
	string folder = Sample.Option(args, "--fonts") ?? Environment.GetEnvironmentVariable("TWINPAGE_FONTS")
		?? (OperatingSystem.IsWindows() ? Environment.GetFolderPath(Environment.SpecialFolder.Fonts) : "/usr/share/fonts");
	options.Fonts.Folders = new[] { folder };
	Sample.Report("fonts from " + folder, Converter.Convert(Sample.Doc("report.docx"), Sample.Out("report-fonts.pdf"), options));
}

Sample.Title("Every font must be present: AllowSubstitution = false");
try
{
	PdfOptions options = Sample.Pdf();
	options.Fonts.AllowSubstitution = false;
	Converter.Convert(doc, Sample.Out("never.pdf"), options);
	Sample.Expect(false, "the missing font was accepted");
}
catch (TwinpageException e)
{
	Console.WriteLine("  refused: " + e.Message);
}

return Sample.ExitCode;
