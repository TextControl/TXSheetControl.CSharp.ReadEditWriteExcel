using System.Security.Cryptography;
using System.Text.Json;
using TXTextControl.TXSheetControl.Server;

namespace Sample;

public static class Workflow
{
    public static async Task CreateFixtureAsync(string root)
    {
        Directory.CreateDirectory(Path.Combine(root, "Fixtures"));
        await using var control = await SampleRuntime.CreateAsync();
        await SalesWorkbook.BuildAsync(control, includeNotes: true);
        await control.SaveAsync(Path.Combine(root, "Fixtures/input.xlsx"), StreamType.SpreadsheetML);
        await SampleRuntime.WriteJsonAsync(Path.Combine(root, "Fixtures/provenance.json"), new { Producer = "TX Sheet Control 2.0.0 public .NET API", Method = "Workflow.CreateFixtureAsync", ExpectedTotal = 2995, Worksheets = new[] { "Sales", "Notes" } });
    }

    public static async Task<RunResult> RunAsync(string root, string output)
    {
        Directory.CreateDirectory(output);
        string input = Path.Combine(root, "Fixtures/input.xlsx");
        byte[] sourceHash = SHA256.HashData(await File.ReadAllBytesAsync(input));
        await using var control = await SampleRuntime.CreateAsync();
        var loaded = await control.LoadAsync(input, StreamType.SpreadsheetML);
        await SampleRuntime.WriteJsonAsync(Path.Combine(output, "import-warnings.json"), loaded.Warnings);
        var sheet = await control.Workbook.Sheets.GetAsync("Sales");
        Console.WriteLine($"Order: {(await sheet.Cell("A5").GetValueAsync()).GetString()}");
        Console.WriteLine($"Date serial: {(await sheet.Cell("B5").GetValueAsync()).GetDouble()}");
        Console.WriteLine($"Date display: {await sheet.Cell("B5").GetDisplayTextAsync()}");
        Console.WriteLine($"Formula: {await sheet.Cell("G5").GetFormulaAsync()}");
        await sheet.Cell("E5").SetValueAsync(10);
        await sheet.Cell("F5").SetValueAsync(130m);
        await control.Workbook.RecalculateAsync();
        decimal total = (await sheet.Cell("G11").GetValueAsync()).GetDecimal();
        if (total != 3295m) throw new InvalidOperationException("Unexpected edited total.");
        await control.SaveAsync(Path.Combine(output, "output.xlsx"), StreamType.SpreadsheetML);
        await control.SaveAsync(Path.Combine(output, "output.pdf"), StreamType.PDF, new SaveOptions { Pdf = new PdfOptions { Sheet = sheet, Locale = "en-US", TimeZone = "UTC" } });
        byte[] finalHash = SHA256.HashData(await File.ReadAllBytesAsync(input));
        if (!sourceHash.SequenceEqual(finalHash)) throw new IOException("The original input changed.");
        var result = new RunResult(total, "output.xlsx", "output.pdf", 5, 2);
        await SampleRuntime.WriteJsonAsync(Path.Combine(output, "result.json"), result);
        return result;
    }
}
