using TXTextControl.TXSheetControl.Server;

namespace Sample;

public sealed record SalesOrder(string Id, DateTime Date, string Customer, string Product, int Quantity, decimal UnitPrice);

public static class SalesWorkbook
{
    public static readonly SalesOrder[] Orders =
    [
        new("SO-1001", new(2026, 12, 1), "Alpine Labs", "Consulting", 8, 125m),
        new("SO-1002", new(2026, 12, 2), "Beacon Retail", "Training", 3, 175m),
        new("SO-1003", new(2026, 12, 3), "Cedar Foods", "Support", 12, 45m),
        new("SO-1004", new(2026, 12, 4), "Harbor Apps", "Hosting", 24, 15m),
        new("SO-1005", new(2026, 12, 5), "Northwind Design", "Design", 6, 95m)
    ];

    public static async Task BuildAsync(ServerSheetControl control, bool includeNotes = false)
    {
        var sheet = await control.Workbook.Sheets.AtAsync(0);
        await sheet.Range("A1:G1").MergeAsync();
        await sheet.Range("A2:G2").MergeAsync();
        await sheet.Cell("A1").SetTextAsync("December sales orders");
        await sheet.Cell("A2").SetTextAsync("Northwind Services · Order values and calculated line amounts");
        var values = new List<object?[]> { new object?[] { "Order ID", "Date", "Customer", "Product", "Units", "Unit price", "Amount" } };
        values.AddRange(Orders.Select(order => new object?[]
        {
            order.Id, order.Date.ToOADate(), order.Customer, order.Product, order.Quantity, order.UnitPrice, null
        }));
        await sheet.Range("A4:G9").SetValuesAsync(values.ToArray());
        for (int row = 5; row <= 9; row++)
            await sheet.Cell($"G{row}").SetFormulaAsync($"=ROUND(E{row}*F{row},2)");
        await sheet.Cell("F11").SetTextAsync("Grand total");
        await sheet.Cell("G11").SetFormulaAsync("=SUM(G5:G9)");
        await sheet.Range("A1:G13").FormatAsync(new { fontFamily = "Liberation Sans", fontSize = 11, textColor = "#30273b" });
        await sheet.Range("A1:G1").FormatAsync(new { fontSize = 21, bold = true, textColor = "#60358b" });
        await sheet.Range("A2:G2").FormatAsync(new { textColor = "#74677e", fontSize = 10 });
        await sheet.Range("A4:G4").FormatAsync(new { bold = true, fillColor = "#60358b", textColor = "#ffffff" });
        await sheet.Range("B5:B9").FormatAsync(new { numberFormatCode = "yyyy-mm-dd" });
        await sheet.Range("E5:E9").FormatAsync(new { numberFormatCode = "0" });
        await sheet.Range("F5:G11").FormatAsync(new { numberFormatCode = "$#,##0.00" });
        await sheet.Range("F11:G11").FormatAsync(new { bold = true, fillColor = "#ede5f5" });
        foreach (int row in new[] { 5, 7, 9 }) await sheet.Range($"A{row}:G{row}").FormatAsync(new { fillColor = "#f6f1fa" });
        int[] widths = [110, 110, 180, 160, 75, 110, 130];
        for (int i = 0; i < widths.Length; i++)
        {
            var column = sheet.Columns.At(i);
            await column.SetWidthAsync(new { pixels = widths[i] });
        }
        await sheet.Rows.Get(1).SetHeightAsync(new { pixels = 42 });
        await sheet.Rows.Get(2).SetHeightAsync(new { pixels = 28 });
        await sheet.Rows.Get(4).SetHeightAsync(new { pixels = 32 });
        for (int row = 5; row <= 9; row++) await sheet.Rows.Get(row).SetHeightAsync(new { pixels = 28 });
        await sheet.Viewport.FreezeAsync(4, 1);
        await SampleRuntime.ConfigurePrintAsync(sheet, "A1:G13");
        if (includeNotes)
        {
            var notes = await control.Workbook.Sheets.AddAsync("Notes");
            await notes.Range("A1:C1").MergeAsync();
            await notes.Cell("A1").SetTextAsync("Import notes");
            await notes.Cell("A2").SetTextAsync("This worksheet must remain unchanged.");
            await notes.Cell("B3").SetTextAsync("Reference");
            await notes.Cell("C3").SetTextAsync("NE-2026-12");
            await notes.Range("A1:C1").FormatAsync(new { bold = true, fillColor = "#e4f5ef", textColor = "#147c68" });
            await notes.Columns.Get("A").SetWidthAsync(new { pixels = 300 });
            await notes.Columns.Get("B").SetWidthAsync(new { pixels = 140 });
            await notes.Columns.Get("C").SetWidthAsync(new { pixels = 160 });
        }
        await control.Workbook.RecalculateAsync();
    }
}
