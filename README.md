# Twinpage samples

[![NuGet](https://img.shields.io/nuget/v/Twinpage)](https://www.nuget.org/packages/Twinpage)

Runnable examples for [Twinpage](https://twinpage.io), the .NET library that converts Word, Excel and PowerPoint documents to PDF,
PDF/A, PDF/UA, PDF/X and images, and fills Word templates with data (mail merge) - managed code, no Office needed, on Windows,
Linux and macOS.

27 small console programs and one ASP.NET Core service that show the Twinpage API: conversions with every output format and
option, documents combined into one PDF, letterheads and stamps as layers, PAdES signatures, and mail merge with every template
style Word has - merge fields, address blocks and greeting lines, text markers, content controls, bookmarks, document variables,
legacy form fields, citations - with data from .NET objects, DataTables, JSON, XML, CSV and Word data documents, filtered and sorted
like Word's recipient list.

## Requirements

- .NET SDK 10 (or 8; see *Target framework* below). Visual Studio 2022 17.14+ / 2026, Rider or VS Code, or just the `dotnet` CLI.
- Internet access for the first restore: `Twinpage` and its few Microsoft dependencies come from nuget.org
  (`dotnet add package Twinpage` in your own project; [nuget.org/packages/Twinpage](https://www.nuget.org/packages/Twinpage)).
  To try a package you received as a file, put the `.nupkg` into `packages/` and build with `-p:TwinpageVersion=<its version>`.
  Behind a proxy, add your nuget.org mirror to `nuget.config`.
- Fonts: the fonts the documents name (the samples use Calibri, Calibri Light, Arial and MS Gothic); see *Fonts* below.

## Build and run

```
dotnet build Twinpage.Samples.sln
cd 01-Convert
dotnet run
```

Every console sample writes its output to `out/` under the current folder and prints what it did; the exit code is 0 when everything
went as the sample expects. Without a license key the output is the trial output, and checks of what the trial leaves out print
`trial: ... needs a license key` instead of failing (see *License key*). Common options (all optional): `--license KEY`,
`--fonts DIR`, `--out DIR`. In Visual Studio open `Twinpage.Samples.sln`, set a project as the startup project and press F5.

### Conversion

| Project | What it shows |
|---|---|
| `01-Convert` | `Converter.Convert` in its shortest forms: file to file (the output format from the extension), to a folder, stream to stream; a small command-line converter (`convert in.docx out.pdf`) |
| `02-PdfStandards` | PDF/A-1b, 2b, 2u, 3b, PDF/A-3 with attached files, PDF/A-2a + PDF/UA-1, PDF/UA-1, PDF/UA-2, PDF/X-1a with a registered printing condition, PDF/X-4 with an ICC profile, Factur-X / ZUGFeRD (`PdfOptions.InvoiceXml`) |
| `03-PdfOptions` | Metadata, passwords and permissions (and why PDF/A refuses them), bookmarks from headings / Word bookmarks / none, image resolution and size optimisation, Word 2021 layout, region, field update, a fixed creation time for byte-identical output, external resources |
| `04-Images` | PNG, JPEG, BMP, GIF (one file per page), multi-page TIFF (LZW, CCITT G4), SVG and EMF; resolution, page ranges, an image into a stream |
| `05-Excel` | A workbook with a print area, a chart, print titles, fit to one page wide and a hidden sheet; PDF/A, PNG, region, Fast mode |
| `06-PowerPoint` | A presentation (title, bullets, chart, table, picture) to PDF, notes pages (`PowerPointOptions.NotesPages`), PDF/UA and one image per slide |
| `07-InputFormats` | DOCX, DOTX, Flat OPC and Word 2003 XML, RTF (and your own `.doc` with `--doc FILE`); detection, `InputFormat` for streams, `UnsupportedFormatException` |
| `08-Fonts` | Font substitution reported in `FontSubstitutions`, font folders, `AllowSubstitution = false` |
| `09-CombineDocuments` | `TwinpageDocument`: a PowerPoint, a Word, an Excel and an RTF document in one PDF/A; PNG pages; Fast mode; output to a stream |
| `10-Backgrounds` | Layers: a PDF letterhead and a Word letterhead under every page, a full letterhead on page 1 and a continuation letterhead on the others, a two-page letterhead page by page, a COPY stamp (Word) and a DRAFT watermark (PDF) over the pages, odd pages only |
| `11-Signing` | PAdES signatures: a PKCS#12 certificate with certification, an `IExternalSigner` (HSM / key vault), deferred signing (`PdfSigning.GetDigest` / `Complete`); each signature is verified with .NET's `SignedCms` |
| `12-WebApi` | ASP.NET Core minimal API: `POST /convert` (Office -> PDF, PDF/A, PDF/UA, PNG), `POST /merge` (template + JSON -> PDF), `POST /letter` (merged on the letterhead) |

### Mail merge

| Project | What it shows |
|---|---|
| `13-MergeDataSources` | One template filled from an anonymous object, a record, a dictionary, JSON (`MergeJson`, `MergeAll`), XML (`MergeXml`), a DataTable, DataRows, an `IDataReader`, a CSV file (`MergeDataSource.FromCsv`, `CsvOptions`) and a Word data document (`FromWordTable`); the recipient list filtered, sorted, cut to a range and without excluded records (`Filter`, `Sort`, `Range`, `Exclude`, `Query`), the filter and sort saved in the template (`Template.DataQuery`); warnings, `EmptyValue`, `MergeSources`, DOCX output |
| `14-TextMarkers` | Six marker styles at once (`«»`, `[]`, `<<>>`, `{{}}`, `${}`, `%%`), formats after a colon, a marker split by Word into several runs, an unknown marker, `IgnoreCase` |
| `15-MergeFields` | `MERGEFIELD` with `\* Upper / Caps / Roman / Ordinal`, `\@`, `\#`, `\b`, `\f`, `\* MERGEFORMAT`; a label sheet with `NEXT` and `MERGEREC` |
| `16-Conditions` | `IF` (comparisons, wildcards, nested fields), `SKIPIF`, `=` formulas, `FILLIN`, `ASK`, `SET` + `REF`, `MERGESEQ`; `{{#if}}` / `{{else}}` / `{{#unless}}` markers; empty address lines |
| `17-RepeatingRegions` | `TableStart` / `TableEnd` rows, `{{#each}}` paragraphs, lists inside a line and table rows, a repeating section content control; from JSON and from .NET lists; empty lists |
| `18-ContentControls` | Text, date, drop-down, combo box, check box, rich text and picture controls; matching by tag / title, `KeepControls`, `KeepPlaceholderText`; XML data binding; group controls; building block gallery controls; equation controls |
| `19-Bookmarks` | Certificates filled through bookmarks only (`MergeSources.Bookmarks`): text bookmarks, an empty bookmark, a bookmark in a cell, bookmarks across table cells and from a cell to the paragraph after the table (the value in the formatting of the row's first cell, as Word) |
| `20-DocumentVariables` | `DOCVARIABLE` and `DOCPROPERTY` (built-in and custom properties) in the text and the header; the properties as PDF metadata; one section per record |
| `21-FormFields` | Legacy form fields: text with a length limit and UPPERCASE, a number, a drop-down list, a check box; a value outside the list |
| `22-ImagesAndBarcodes` | `MergeImage` for a marker, a merge field, a picture control and an empty bookmark; `MERGEBARCODE` / `DISPLAYBARCODE` fields; `MergeBarcode` values (an EPC payment QR code, a Code 128) |
| `23-Fragments` | `MergeFragment`: a block with a style, a numbered list and a table; an inline fragment; a table into a control inside a line; a merged document as a fragment |
| `24-MatchFields` | Word's address fields (`\m`) mapped by the Match Fields saved in the template to the columns of a CSV file; `MergeOptions.FieldMap` |
| `25-Bibliography` | `CITATION` and `BIBLIOGRAPHY` rebuilt from `MergeData.Sources` in APA, Chicago, IEEE, MLA, ISO 690 and ISO 690 numerical style; in the language of the document (German, Russian: Word's words, names and dates of the language) |
| `26-MergeLetterhead` | Merged letters on a PDF letterhead and on a Word letterhead; letterhead on page 1 and a continuation letterhead on the following pages, per letter even in one combined PDF; a DRAFT watermark and a COPY stamp over the merged pages |
| `28-AddressBlock` | `ADDRESSBLOCK` and `GREETINGLINE` from an address list (CSV): each address in the order of its country (`\d`), no country line for the home country (`\e`), greetings with fallbacks ("Dear Karl Weber," without a title, "Dear Sir or Madam," without a name); `FieldMap` for other column names |
| `27-MergeBatch` | 200 records: one PDF each in parallel, all in one PDF (`MergeAll`), selected records appended to a `TwinpageDocument`, a PDF/A-3b archive copy with the record attached as JSON, DOCX output |

The web sample: `cd 12-WebApi`, `dotnet run`, then for example

```
curl -X POST "http://localhost:5310/convert?format=pdfa" --data-binary @../Data/documents/report.docx -o report.pdf
curl -X POST "http://localhost:5310/convert?format=png" --data-binary @../Data/documents/slides.pptx -o slide1.png
curl -X POST "http://localhost:5310/merge?template=invoice-letter.docx" -H "Content-Type: application/json" -d "{\"CustomerId\":\"C-9\",\"ContactName\":\"Ann Lee\",\"Balance\":1200.5,\"InvoiceNo\":\"INV-1\",\"InvoiceDate\":\"2026-12-01\",\"City\":\"Riverton\"}" -o letter.pdf
```

## License key

Pass your Twinpage license key with `--license KEY` or the environment variable `TWINPAGE_LICENSE` (in the web sample:
`Twinpage:LicenseKey` in `appsettings.json`, user secrets or the environment). In your own code call `License.Set(key)` once per
process; `License.IsLicensed`, `License.Expires` and `License.Message` tell the state, and a malformed key or another product's key
throws `LicenseException`. **Without a key everything works in trial mode: every page carries a trial mark, and a PDF holds the
first three pages as images** - without PDF/A or PDF/UA claims, attached files, bookmarks or signatures (signing and deferred
signing are refused in trial mode). The result says so: `ConversionResult.Trial` and a warning for each feature left out.
A key covers the Twinpage versions built up to the "updates until" date it carries; those versions keep working with it after
that date.

## Mail merge in short

```csharp
var template = Template.Load("letter.docx", new MergeOptions
{
    Markers = { Markers.Braces },               // text markers are off until their delimiters are listed
    Culture = CultureInfo.GetCultureInfo("en-GB"),
});

using var one  = template.Merge(customer);       // object, dictionary, DataRow, IDataRecord, XElement, MergeData
using var json = template.MergeJson(jsonText);   // one JSON object
using var xml  = template.MergeXml(xdoc);        // also fills controls bound to a custom XML part
using var all  = template.MergeAll(customers);   // Word's Finish & Merge: one section per record

one.Save("letter.pdf", new PdfOptions { Conformance = PdfConformance.PdfA2b });
one.Save("letter.docx");                         // or ToDocx(), SaveDocx(stream), OpenDocx() for a TwinpageDocument
```

| Template style | Filled from | Sample |
|---|---|---|
| Word merge fields (`MERGEFIELD`, `IF`, `NEXT`, `SKIPIF`, `ASK`, `FILLIN`, `TableStart` / `TableEnd`...) | data fields | 15, 16, 17 |
| Text markers with the delimiters of `MergeOptions.Markers` | data fields | 14, 16, 17 |
| Content controls (by tag or title) | data fields, `MergeImage`, `MergeFragment`, XML | 18, 22, 23 |
| `ADDRESSBLOCK` / `GREETINGLINE` | Word's address fields (Title, First Name, Last Name, Company, Address 1, City, Postal Code, Country...) | 28 |
| Bookmarks named like data fields | data fields | 19 |
| `DOCVARIABLE` / `DOCPROPERTY` | `MergeData.Variables` / `Properties` | 20 |
| Legacy form fields | data fields | 21 |
| `CITATION` / `BIBLIOGRAPHY` | `MergeData.Sources`, `BibliographyStyle` | 25 |

`MergeOptions.Sources` limits a merge to some of the styles; `MergedDocument.Warnings` lists fields and markers the data did not
have and values that did not fit. Values: text, numbers and dates (formatted by the field's switches or the marker's format,
else by `MergeOptions.Culture`), booleans (check boxes), lists (repeating regions), `MergeImage` or image bytes, `MergeBarcode`,
`MergeFragment`, a `MergedDocument` or DOCX bytes (rich text controls). Nested objects are reached with dots: `Client.Address.City`.

## Backgrounds and stamps (layers)

```csharp
using var doc = new TwinpageDocument(new PdfOptions());
doc.Append("letter.docx");                                        // or merged.OpenDocx() for a mail merge result
doc.AddLayer("letterhead.pdf", -1, 1, 1);                         // under page 1
doc.AddLayer("letterhead-continuation.pdf", -1, 2, 0, true);      // under pages 2 to the end
doc.AddLayer("stamp-copy.docx", 1, firstPageOnly: true);          // over every page
doc.Save("letter.pdf");
```

A layer is a PDF or a Word, Excel or PowerPoint document. A negative `zIndex` puts it under the content, a positive one over it;
page N of the layer goes on page N of the range (`firstPage`, `lastPage`; 0 = the last page) and repeats when the range is longer,
or - with `firstPageOnly` - its first page goes on every page of the range. Layers cover the pages of every document appended
before `Save`. They need Normal mode (`ConversionMode.Fast` refuses them). There is no odd / even page switch: add one layer per
page, as `10-Backgrounds` does. A PDF cannot be appended as a document, only used as a layer.

## Fonts

`ConversionOptions.Fonts.Folders` lists the folders with the fonts the documents may use (subfolders included; a subfolder
`ByName` holds fonts used only when a document names them). **Without folders the fonts installed on the system are used.** A
missing font is replaced by a similar one, as Word does, and reported in `ConversionResult.FontSubstitutions`;
`Fonts.AllowSubstitution = false` makes a missing font fail the conversion instead. On Linux and macOS install the fonts your
documents name, or ship them in a folder and pass it (`--fonts DIR` in the samples); without them the text still renders in a
substitute font, but lines can break differently than in Word.

## Target framework

The samples target .NET 10. For .NET 8 build with `dotnet build -p:SampleTargetFramework=net8.0` (or change
`SampleTargetFramework` in `Directory.Build.props`). The Twinpage package also has a .NET Standard 2.0 library, for example for .NET Framework
applications.

## The sample files

Everything in `Data/` is made by [`tools/generate.py`](tools/generate.py) (Python 3 with `pillow`, `openpyxl` and `python-pptx`):
the Word documents and templates are written as raw Open XML by [`tools/docxgen.py`](tools/docxgen.py), so every field code,
content control and run split of a template is visible in the script; the letterheads and stamps are small hand-written PDFs.
Change the script and run `python tools/generate.py` to make your own variants. All names, companies, addresses and numbers are
invented. `Data/documents/invoice-cii.xml` is a synthetic CII invoice for the Factur-X sample.

| Folder | Files |
|---|---|
| `Data/documents` | `report.docx` (also as `.dotx` and Flat OPC `.xml`), `letter.docx`, `memo-word2003.xml`, `price-list.rtf`, `missing-font.docx`, `budget.xlsx`, `slides.pptx`, `letterhead.pdf`, `letterhead-continuation.pdf`, `letterhead-2pages.pdf`, `letterhead.docx`, `stamp-copy.docx`, `stamp-draft.pdf`, `invoice-cii.xml` |
| `Data/mail-merge` | the templates (`*.docx`) and their data: `*.json`, `*.xml`, `*.csv` and Word data documents (`*-data.docx`) |
| `Data/images` | the logo, photo, signature and chart pictures |

## Trademarks

Microsoft, Word, Excel and PowerPoint are trademarks of Microsoft Corporation. Twinpage is not affiliated with Microsoft.

## License

The samples are released under the [MIT License](LICENSE). The Twinpage library itself is commercial software; see
[twinpage.io](https://twinpage.io) for its license terms.
