using Twinpage;

// Twinpage sample: PowerPoint presentations - one PDF page per slide (title, bullets, a chart, a table, a picture), or one image
// per slide; or the notes pages (each slide with its speaker notes), as PowerPoint prints "Notes Pages".
Sample.Start(args, "Twinpage: PowerPoint to PDF and images");
string slides = Sample.Doc("slides.pptx");

Sample.Title("Presentation to PDF");
ConversionResult pdf = Sample.Report("slides.pptx", Converter.Convert(slides, Sample.Out("slides.pdf"), Sample.Pdf()));
Sample.Expect(pdf.PageCount == 5, "five slides, five pages");

Sample.Title("Notes pages: each slide with its speaker notes");
{
	PdfOptions options = Sample.Pdf();
	options.PowerPoint.NotesPages = true;     // one page per slide in the notes page size; long notes continue on extra pages
	ConversionResult r = Sample.Report("notes pages", Converter.Convert(slides, Sample.Out("slides-notes.pdf"), options));
	Sample.Expect(r.PageCount >= 5, "a notes page per slide");
}

Sample.Title("Presentation to accessible PDF (PDF/UA-1)");
{
	PdfOptions options = Sample.Pdf();
	options.Conformance = PdfConformance.PdfUA1;
	Sample.Report("PDF/UA-1", Converter.Convert(slides, Sample.Out("slides-ua.pdf"), options));
}

Sample.Title("One PNG per slide (1280 x 720 at 96 dpi), and a JPEG thumbnail of slide 3");
Sample.Report("PNG", Converter.Convert(slides, Sample.Out("png/slide.png"), Sample.WithFonts(new ImageOptions(OutputFormat.Png))));
Sample.Report("JPEG thumbnail",
	Converter.Convert(slides, Sample.Out("thumb/slide3.jpg"), Sample.WithFonts(new ImageOptions(OutputFormat.Jpeg) { Dpi = 24, FirstPage = 3, LastPage = 3 })));

Sample.Title("Region of the chart numbers");
{
	PdfOptions options = Sample.Pdf();
	options.Word.Region = "fr-FR";
	Sample.Report("fr-FR", Converter.Convert(slides, Sample.Out("slides-fr-FR.pdf"), options));
}

return Sample.ExitCode;
