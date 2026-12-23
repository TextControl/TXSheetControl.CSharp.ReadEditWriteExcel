using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using Sample;
using TXTextControl.TXSheetControl.Server;

string root = SampleRuntime.FindRoot();
string output = Path.Combine(root, "TestResults");
var checks = new List<string>();
void Check(string name, bool pass) { if (!pass) throw new InvalidOperationException("Verification failed: " + name); checks.Add(name); }
string input = Path.Combine(root, "Fixtures/input.xlsx");
byte[] originalHash = SHA256.HashData(await File.ReadAllBytesAsync(input));

var result = await Workflow.RunAsync(root, output);
await using var reopened = await SampleRuntime.CreateAsync();
var imported = await reopened.LoadAsync(Path.Combine(output, result.Xlsx), StreamType.SpreadsheetML);
Check("Generated XLSX reopens without import warnings", JsonSerializer.SerializeToElement(imported.Warnings).GetArrayLength() == 0);
Check("Worksheet count is retained", await reopened.Workbook.Sheets.GetCountAsync() == result.Worksheets);
var sheet = await reopened.Workbook.Sheets.AtAsync(0);
Check("Worksheet name is retained", await sheet.GetNameAsync() == "Sales");
Check("PDF is a nonempty PDF document", new FileInfo(Path.Combine(output, result.Pdf)).Length > 1000 && Encoding.ASCII.GetString((await File.ReadAllBytesAsync(Path.Combine(output, result.Pdf))).Take(5).ToArray()) == "%PDF-");

byte[] finalHash = SHA256.HashData(await File.ReadAllBytesAsync(input));
Check("Original input bytes are unchanged", originalHash.SequenceEqual(finalHash));
Check("Both edited numeric inputs persist", (await sheet.Cell("E5").GetValueAsync()).GetInt32() == 10 && (await sheet.Cell("F5").GetValueAsync()).GetDecimal() == 130m);
Check("Dependent formula and total persist", (await sheet.Cell("G5").GetValueAsync()).GetDecimal() == 1300m && (await sheet.Cell("G11").GetValueAsync()).GetDecimal() == 3295m);
var cached = ReadFormulaCache(Path.Combine(output, result.Xlsx), "G11");
Check("Exported XLSX retains SUM without a cached value", cached.Formula == "SUM(G5:G9)" && cached.CachedValue is null);
var notes = await reopened.Workbook.Sheets.GetAsync("Notes");
Check("Unrelated worksheet content survives", (await notes.Cell("A2").GetValueAsync()).GetString() == "This worksheet must remain unchanged." && (await notes.Cell("C3").GetValueAsync()).GetString() == "NE-2026-12");
await using var original = await SampleRuntime.CreateAsync();
await original.LoadAsync(input, StreamType.SpreadsheetML);
var sourceSheet = await original.Workbook.Sheets.GetAsync("Sales");
Check("Source workbook retains its original values", (await sourceSheet.Cell("E5").GetValueAsync()).GetInt32() == 8 && (await sourceSheet.Cell("G11").GetValueAsync()).GetDecimal() == 2995m);
Check("Untouched cell formatting survives", (await sourceSheet.Cell("A4").GetStyleAsync()).GetRawText() == (await sheet.Cell("A4").GetStyleAsync()).GetRawText());
bool rejected = false;
try { await reopened.LoadAsync(new byte[] { 1, 2, 3, 4 }, StreamType.SpreadsheetML); } catch { rejected = true; }
Check("Invalid XLSX rejects without replacing the open document", rejected && (await (await reopened.Workbook.Sheets.GetAsync("Sales")).Cell("G11").GetValueAsync()).GetDecimal() == 3295m);

await SampleRuntime.WriteJsonAsync(Path.Combine(output, "verification.json"), new { Passed = true, Package = "TXTextControl.TXSheetControl.Server", Version = "2.0.0", Checks = checks, Count = checks.Count });
Console.WriteLine(JsonSerializer.Serialize(new { Passed = true, Checks = checks, Count = checks.Count }, new JsonSerializerOptions { WriteIndented = true }));

static (string Formula, decimal? CachedValue) ReadFormulaCache(string file, string address)
{
    using var archive = ZipFile.OpenRead(file);
    using var stream = archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
    var document = XDocument.Load(stream);
    XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    var cell = document.Descendants(ns + "c").Single(c => (string?)c.Attribute("r") == address);
    return (cell.Element(ns + "f")!.Value.TrimStart('='), cell.Element(ns + "v") is { } cached ? decimal.Parse(cached.Value, System.Globalization.CultureInfo.InvariantCulture) : null);
}
