using System.Collections.Concurrent;
using System.Globalization;
using Twinpage;

// Twinpage sample: an ASP.NET Core minimal API.
//   POST /convert?format=pdf|pdfa|ua|png     body: a Word, Excel or PowerPoint document -> PDF, PDF/A-2b, PDF/UA-1 or PNG of page 1
//   POST /merge?template=invoice-letter.docx body: one JSON record -> the merged letter as PDF (templates of Data/mail-merge)
//   POST /letter                             body: one JSON record -> the account letter on the PDF letterhead
//   GET  /                                   the license state and the templates
// The license key: "Twinpage:LicenseKey" in appsettings.json, user secrets or the environment (Twinpage__LicenseKey), or
// TWINPAGE_LICENSE. License.Set is per process: call it once at start-up.
var builder = WebApplication.CreateBuilder(args);
var app = builder.Build();

string key = app.Configuration["Twinpage:LicenseKey"];
License.Set(string.IsNullOrEmpty(key) ? Environment.GetEnvironmentVariable("TWINPAGE_LICENSE") : key);
app.Logger.LogInformation("Twinpage: {State}", License.Message);

// templates are read once and are thread-safe: keep them for the life of the process
var templates = new ConcurrentDictionary<string, Template>(StringComparer.OrdinalIgnoreCase);
var mergeOptions = new MergeOptions { Markers = { Markers.Braces }, Culture = CultureInfo.GetCultureInfo("en-GB") };
string templateFolder = Path.Combine(AppContext.BaseDirectory, "Data", "mail-merge");

app.MapGet("/", () => Results.Ok(new
{
	license = License.Message,
	licensed = License.IsLicensed,
	templates = Directory.GetFiles(templateFolder, "*.docx").Select(Path.GetFileName).Where(n => !n.EndsWith("-data.docx")),
}));

app.MapPost("/convert", async (HttpRequest request, string format) =>
{
	// the body may be any Office format; Twinpage detects it from the content
	var input = new MemoryStream();
	await request.Body.CopyToAsync(input);
	input.Position = 0;
	ConversionOptions options = (format ?? "pdf").ToLowerInvariant() switch
	{
		"pdf" => new PdfOptions(),
		"pdfa" => new PdfOptions { Conformance = PdfConformance.PdfA2b },
		"ua" => new PdfOptions { Conformance = PdfConformance.PdfUA1 },
		"png" => new ImageOptions { Dpi = 96, FirstPage = 1, LastPage = 1 },
		_ => null,
	};
	if (options == null)
		return Results.Problem("format: pdf, pdfa, ua or png", statusCode: 400);
	try
	{
		var output = new MemoryStream();
		await Task.Run(() => Converter.Convert(input, output, options));   // CPU-bound: off the request thread
		return Results.File(output.ToArray(), options.Format == OutputFormat.Png ? "image/png" : "application/pdf",
			"document." + (options.Format == OutputFormat.Png ? "png" : "pdf"));
	}
	catch (UnsupportedFormatException e)
	{
		return Results.Problem(e.Message, statusCode: 415);
	}
});

app.MapPost("/merge", async (HttpRequest request, string template) =>
{
	if (string.IsNullOrEmpty(template) || template != Path.GetFileName(template) || !File.Exists(Path.Combine(templateFolder, template)))
		return Results.Problem("template: the name of a .docx in Data/mail-merge", statusCode: 404);
	string json = await new StreamReader(request.Body).ReadToEndAsync();
	Template t = templates.GetOrAdd(template, name => Template.Load(Path.Combine(templateFolder, name), mergeOptions));
	using MergedDocument doc = t.MergeJson(json);
	var output = new MemoryStream();
	await Task.Run(() => doc.Save(output, new PdfOptions()));
	foreach (string w in doc.Warnings)
		app.Logger.LogWarning("merge {Template}: {Warning}", template, w);
	return Results.File(output.ToArray(), "application/pdf", Path.ChangeExtension(template, ".pdf"));
});

app.MapPost("/letter", async (HttpRequest request) =>
{
	string json = await new StreamReader(request.Body).ReadToEndAsync();
	Template t = templates.GetOrAdd("account-letter.docx", name => Template.Load(Path.Combine(templateFolder, name), mergeOptions));
	using MergedDocument letter = t.MergeJson(json);
	var output = new MemoryStream();
	await Task.Run(() =>
	{
		using var doc = new TwinpageDocument(new PdfOptions());
		doc.Append(letter.OpenDocx());
		doc.AddLayer(Sample.Doc("letterhead.pdf"), -1, 1, 1);
		doc.AddLayer(Sample.Doc("letterhead-continuation.pdf"), -1, 2, 0, firstPageOnly: true);
		doc.Save(output);
	});
	return Results.File(output.ToArray(), "application/pdf", "letter.pdf");
});

app.Run();
