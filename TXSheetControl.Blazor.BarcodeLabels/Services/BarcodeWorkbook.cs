using TXTextControl.TXSheetControl.Server;

namespace TXSheetControl.Blazor.BarcodeLabels.Services;

public static class BarcodeWorkbook
{
    public static async Task<Worksheet> CreateAsync(Workbook workbook)
    {
        var labels = await workbook.Sheets.AtAsync(0);
        await labels.RenameAsync("Order Labels");
        await labels.Range("A1:E1").MergeAsync();
        await labels.Cell("A1").SetTextAsync("ORDER LABELS");
        await labels.Range("A2:E2").MergeAsync();
        await labels.Cell("A2").SetTextAsync("Order identifiers and QR links are connected to the source cells.");
        await labels.Range("A4:E7").SetValuesAsync([
            ["Order number", "Item", "Quantity", "Code 128", "Order QR"],
            ["00012345", "Wireless scanner", 4, null, null],
            ["00012346", "Label printer", 2, null, null],
            ["00012347", "Thermal labels", 12, null, null]
        ]);
        int[] widths = [140, 200, 90, 300, 190];
        for (var column = 0; column < widths.Length; column++)
            await labels.Columns.At(column).SetWidthAsync(new { pixels = widths[column] });
        await labels.Rows.At(0).SetHeightAsync(new { pixels = 40 });
        await labels.Rows.At(1).SetHeightAsync(new { pixels = 28 });
        await labels.Rows.At(2).SetHeightAsync(new { pixels = 16 });
        await labels.Rows.At(3).SetHeightAsync(new { pixels = 32 });
        await labels.Range("A1:E7").FormatAsync(new { font = new { family = "Liberation Sans", size = 11 }, verticalAlignment = "middle" });
        await labels.Range("A1:E1").FormatAsync(new { font = new { size = 22, bold = true }, textColor = "#512178" });
        await labels.Range("A2:E2").FormatAsync(new { textColor = "#62566f" });
        await labels.Range("A4:E4").FormatAsync(new { fill = "#512178", textColor = "#ffffff", font = new { bold = true } });
        await labels.Range("A5:A7").FormatAsync(new { fill = "#e7f6f2" });
        await labels.Range("C5:C7").FormatAsync(new { horizontalAlignment = "center" });
        for (var row = 5; row <= 7; row++)
        {
            await labels.Rows.At(row - 1).SetHeightAsync(new { pixels = 152 });
            // Adding a barcode preserves this formula and its calculated value.
            await labels.Cell($"D{row}").SetFormulaAsync($"=A{row}");
            await labels.Cell($"D{row}").SetBarcodeAsync(new BarcodeOptions
            {
                Symbology = "code128",
                ShowText = true
            });
            await labels.Cell($"E{row}").SetBarcodeAsync(new BarcodeOptions
            {
                Symbology = "qrCode",
                Source = $"=\"https://example.com/orders/\"&A{row}",
                ErrorCorrection = "M"
            });
        }
        await labels.Print.ConfigureAsync(new
        {
            page = new { size = "A4", orientation = "landscape" },
            margins = new { unit = "mm", left = 12, right = 12, top = 12, bottom = 12 },
            area = "A1:E7", fitToPage = true, fitToWidth = 1, fitToHeight = 0, gridlines = false
        });
        await CreatePackingLabelAsync(workbook);
        return labels;
    }

    static async Task CreatePackingLabelAsync(Workbook workbook)
    {
        var packing = await workbook.Sheets.AddAsync("Packing Label");
        await packing.Range("A1:E1").MergeAsync();
        await packing.Cell("A1").SetTextAsync("PACKING LABEL");
        await packing.Range("A1:E11").FormatAsync(new { font = new { family = "Liberation Sans", size = 12 } });
        await packing.Range("A1:E1").FormatAsync(new { font = new { size = 22, bold = true }, textColor = "#512178" });
        await packing.Range("A3:A5").SetValuesAsync([["Order"], ["Item"], ["Quantity"]]);
        await packing.Cell("B3").SetFormulaAsync("='Order Labels'!A5");
        await packing.Cell("B4").SetFormulaAsync("='Order Labels'!B5");
        await packing.Cell("B5").SetFormulaAsync("='Order Labels'!C5");
        int[] widths = [140, 250, 40, 210, 40];
        for (var column = 0; column < widths.Length; column++)
            await packing.Columns.At(column).SetWidthAsync(new { pixels = widths[column] });
        for (var row = 0; row < 11; row++)
            await packing.Rows.At(row).SetHeightAsync(new { pixels = 34 });
        await packing.Range("A7:B9").MergeAsync();
        await packing.Cell("A7").SetFormulaAsync("=B3");
        await packing.Cell("A7").SetBarcodeAsync(new BarcodeOptions { Symbology = "code128" });
        await packing.Drawings.AddBarcodeAsync(new BarcodeDrawingOptions
        {
            Symbology = "qrCode",
            Source = "=\"https://example.com/orders/\"&B3",
            ErrorCorrection = "M",
            Anchor = new DrawingAnchor("D3"),
            Size = new ObjectSize(180, 180),
            Name = "Order tracking QR",
            AltText = "QR link for the first order"
        });
        await packing.Print.ConfigureAsync(new
        {
            page = new { size = "A4", orientation = "portrait" },
            margins = new { unit = "mm", left = 15, right = 15, top = 15, bottom = 15 },
            area = "A1:E11", fitToPage = true, fitToWidth = 1, fitToHeight = 0, gridlines = false
        });
    }
}
