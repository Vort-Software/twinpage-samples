// Shared by all samples: the license key, finding the sample files, the output folder, reporting results and checks.
using System.Data;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using Twinpage;

static class Sample
{
	static string outDir;
	static int failures;
	static IList<string> fontFolders;

	/// <summary>
	/// Starts a sample: sets the license key of the process and creates the output folder.
	/// </summary>
	/// <param name="args">Command line: --license KEY, --fonts DIR, --out DIR (all optional).</param>
	public static void Start(string[] args, string title)
	{
		Console.WriteLine(title);
		Console.WriteLine();
		// The license key: --license KEY or the TWINPAGE_LICENSE environment variable. Without a key (or with an evaluation key)
		// Twinpage runs as a trial: every page carries a trial mark, and a PDF holds the first three pages as images.
		string key = Option(args, "--license") ?? Environment.GetEnvironmentVariable("TWINPAGE_LICENSE");
		try
		{
			License.Set(key);
		}
		catch (LicenseException e)
		{
			Console.WriteLine("license key refused: " + e.Message);
		}
		Console.WriteLine("license: " + (License.IsLicensed ? "licensed" : "TRIAL") + " - " + License.Message +
			(License.Expires.HasValue && License.Expires.Value != DateTime.MaxValue
				? ", updates until " + License.Expires.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : ""));
		// The fonts: --fonts DIR or TWINPAGE_FONTS; without them the fonts installed on the system.
		string fonts = Option(args, "--fonts") ?? Environment.GetEnvironmentVariable("TWINPAGE_FONTS");
		fontFolders = string.IsNullOrEmpty(fonts) ? null : new[] { fonts };
		Console.WriteLine("fonts:   " + (fonts ?? "(system fonts)"));
		outDir = Path.GetFullPath(Option(args, "--out") ?? "out");
		Directory.CreateDirectory(outDir);
		Console.WriteLine("output:  " + outDir);
	}

	public static bool Licensed => License.IsLicensed;

	public static string Option(string[] args, string name)
	{
		int i = Array.IndexOf(args, name);
		return i >= 0 && i + 1 < args.Length ? args[i + 1] : null;
	}

	/// <summary>A document of Data/documents (copied next to the executable).</summary>
	public static string Doc(string name) => Path.Combine(AppContext.BaseDirectory, "Data", "documents", name);

	/// <summary>A template or data file of Data/mail-merge.</summary>
	public static string MailMerge(string name) => Path.Combine(AppContext.BaseDirectory, "Data", "mail-merge", name);

	/// <summary>A picture of Data/images.</summary>
	public static string Image(string name) => Path.Combine(AppContext.BaseDirectory, "Data", "images", name);

	/// <summary>A path in the output folder (subfolders are created).</summary>
	public static string Out(string name)
	{
		string path = Path.Combine(outDir ?? Path.GetFullPath("out"), name);
		Directory.CreateDirectory(Path.GetDirectoryName(path));
		return path;
	}

	/// <summary>Applies --fonts to the options (null options: plain PDF).</summary>
	public static T WithFonts<T>(T options) where T : ConversionOptions
	{
		if (fontFolders != null)
			options.Fonts.Folders = fontFolders;
		return options;
	}

	public static PdfOptions Pdf() => WithFonts(new PdfOptions());

	/// <summary>Prints a conversion result and checks that it has pages.</summary>
	public static ConversionResult Report(string what, ConversionResult r, string path = null)
	{
		foreach (string w in r.Warnings)
			Console.WriteLine("  warning: " + w);
		foreach (string f in r.FontSubstitutions)
			Console.WriteLine("  font: " + f);
		Console.WriteLine("  " + what + ": " + r.InputFormat + " -> " + r.OutputFormat + ", " + r.PageCount + " page(s)" +
			(r.Trial ? ", TRIAL output" : ""));
		foreach (string f in r.OutputFiles)
			Console.WriteLine("  -> " + f + " (" + new FileInfo(f).Length.ToString("N0", CultureInfo.InvariantCulture) + " bytes)");
		if (path != null && r.OutputFiles.Count == 0)
			Console.WriteLine("  -> " + path + " (" + new FileInfo(path).Length.ToString("N0", CultureInfo.InvariantCulture) + " bytes)");
		Expect(r.PageCount > 0, what + ": no pages");
		return r;
	}

	/// <summary>Prints the warnings of a merge (unknown fields and markers, values that did not fit...).</summary>
	public static void Warnings(MergedDocument doc)
	{
		foreach (string w in doc.Warnings)
			Console.WriteLine("  merge warning: " + w);
	}

	/// <summary>Writes bytes to the output folder and says so.</summary>
	public static string Write(string name, byte[] bytes)
	{
		string path = Out(name);
		File.WriteAllBytes(path, bytes);
		Console.WriteLine("  -> " + path + " (" + bytes.Length.ToString("N0", CultureInfo.InvariantCulture) + " bytes)");
		return path;
	}

	/// <summary>A check of what the sample expects; a failed one makes the exit code 1.</summary>
	public static void Expect(bool ok, string what)
	{
		if (!ok)
		{
			failures++;
			Console.WriteLine("  UNEXPECTED: " + what);
		}
	}

	/// <summary>
	/// A check of something the trial output leaves out (all pages as vector PDF, signatures, PDF/A / PDF/UA conformance of the
	/// page images): without a license key it is only reported, with one it counts like <see cref="Expect"/>.
	/// </summary>
	public static void ExpectLicensed(bool ok, string what)
	{
		if (!ok && !License.IsLicensed)
			Console.WriteLine("  trial: " + what + " - not in the trial output, needs a license key");
		else
			Expect(ok, what);
	}

	/// <summary>The file is a PDF (starts with %PDF-).</summary>
	public static bool IsPdf(string path)
	{
		byte[] head = new byte[5];
		using (FileStream fs = File.OpenRead(path))
			if (fs.Read(head, 0, 5) < 5)
				return false;
		return Encoding.ASCII.GetString(head) == "%PDF-";
	}

	/// <summary>The PDF contains this text in its raw bytes (a name, a marker such as /EmbeddedFiles).</summary>
	public static bool PdfContains(string path, string text) => Encoding.Latin1.GetString(File.ReadAllBytes(path)).Contains(text, StringComparison.Ordinal);

	/// <summary>The text of a part of a DOCX (e.g. "word/document.xml") - to check what a merge wrote.</summary>
	public static string DocxPart(byte[] docx, string part)
	{
		using var zip = new ZipArchive(new MemoryStream(docx));
		using var reader = new StreamReader(zip.GetEntry(part).Open(), Encoding.UTF8);
		return reader.ReadToEnd();
	}

	public static int ExitCode
	{
		get
		{
			Console.WriteLine();
			Console.WriteLine(failures == 0 ? "done" : failures + " unexpected result(s)");
			return failures == 0 ? 0 : 1;
		}
	}

	public static void Title(string text)
	{
		Console.WriteLine();
		Console.WriteLine("== " + text);
	}

	// ------------------------------------------------------------------ data sources for the mail merge samples

	/// <summary>
	/// JSON as merge data: objects become dictionaries (names ignore case), arrays lists, numbers decimal. Template.MergeJson
	/// takes JSON text directly; this is for data you want to change or combine in code first.
	/// </summary>
	public static object ReadJson(string path)
	{
		using JsonDocument d = JsonDocument.Parse(File.ReadAllText(path, Encoding.UTF8));
		return Value(d.RootElement);
	}

	static object Value(JsonElement e)
	{
		switch (e.ValueKind)
		{
			case JsonValueKind.Object:
				var o = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
				foreach (JsonProperty p in e.EnumerateObject())
					o[p.Name] = Value(p.Value);
				return o;
			case JsonValueKind.Array:
				return e.EnumerateArray().Select(Value).ToList();
			case JsonValueKind.String:
				return e.GetString();
			case JsonValueKind.Number:
				return e.GetDecimal();
			case JsonValueKind.True:
				return true;
			case JsonValueKind.False:
				return false;
		}
		return null;
	}

	/// <summary>A CSV file as a DataTable (header row = column names; ',' or ';', whichever the header has more of; quotes as
	/// RFC 4180). All values are text.</summary>
	public static DataTable ReadCsv(string path)
	{
		string text = File.ReadAllText(path, Encoding.UTF8);
		string head = text.Split('\n')[0];
		char sep = head.Count(c => c == ';') > head.Count(c => c == ',') ? ';' : ',';
		var rows = new List<List<string>>();
		var row = new List<string>();
		var cell = new StringBuilder();
		bool quoted = false;
		for (int i = 0; i < text.Length; i++)
		{
			char c = text[i];
			if (quoted)
			{
				if (c == '"' && i + 1 < text.Length && text[i + 1] == '"') { cell.Append('"'); i++; }
				else if (c == '"') quoted = false;
				else cell.Append(c);
			}
			else if (c == '"') quoted = true;
			else if (c == sep) { row.Add(cell.ToString()); cell.Clear(); }
			else if (c == '\n') { row.Add(cell.ToString()); cell.Clear(); rows.Add(row); row = new List<string>(); }
			else if (c != '\r') cell.Append(c);
		}
		if (cell.Length > 0 || row.Count > 0) { row.Add(cell.ToString()); rows.Add(row); }
		var table = new DataTable(Path.GetFileNameWithoutExtension(path));
		foreach (string name in rows[0])
			table.Columns.Add(name);
		foreach (List<string> cells in rows.Skip(1).Where(r => r.Count > 1 || r[0].Length > 0))
			table.Rows.Add(cells.Take(table.Columns.Count).ToArray());
		return table;
	}

	/// <summary>A Word data source as a DataTable: the first table of the document, its first row the column names, as Word's
	/// mail merge reads a data document.</summary>
	public static DataTable ReadWordTable(string path)
	{
		XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
		XDocument d;
		using (ZipArchive z = ZipFile.OpenRead(path))
		using (Stream s = z.GetEntry("word/document.xml").Open())
			d = XDocument.Load(s);
		XElement tbl = d.Descendants(w + "tbl").First();
		var table = new DataTable(Path.GetFileNameWithoutExtension(path));
		foreach (XElement tr in tbl.Elements(w + "tr"))
		{
			string[] cells = tr.Elements(w + "tc")
				.Select(tc => string.Join("\n", tc.Elements(w + "p").Select(p => string.Concat(p.Descendants(w + "t").Select(x => x.Value)))))
				.ToArray();
			if (table.Columns.Count == 0)
				foreach (string name in cells)
					table.Columns.Add(name);
			else
				table.Rows.Add(cells.Take(table.Columns.Count).ToArray());
		}
		return table;
	}
}
