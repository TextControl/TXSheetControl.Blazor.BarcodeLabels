# Barcodes and QR Codes in a Blazor Spreadsheet

Create live order labels using the official `TXTextControl.TXSheetControl.Blazor` 2.0.0 package and its typed C# API. The standalone Blazor WebAssembly app runs spreadsheet editing, barcode generation, and PDF export in the browser.

[Read the tutorial](https://www.textcontrol.com/blog/2026/12/12/barcodes-qr-codes-blazor-spreadsheet/).

## Prerequisites

- TX Sheet Control 2.0.0 and a browser license
- .NET 10 SDK (Visual Studio 2026 is optional)

The solution pins the Microsoft Blazor packages to 10.0.16. Register the `nuget` folder from your licensed TX Sheet Control download as an additional NuGet source. Keep nuget.org enabled for the Microsoft dependencies:

```powershell
dotnet nuget add source "C:\path\to\TXSheetControl\2.0.0\nuget" --name TXSheetControl --configfile NuGet.Config
dotnet restore TXSheetControl.Blazor.BarcodeLabels.slnx
```

Copy the contents of your signed browser license unchanged into `TXSheetControl.Blazor.BarcodeLabels/wwwroot/tx-sheet-control-license.txt`. This file is excluded from Git. The license is delivered to the browser as application content; keep issuer secrets and backend credentials out of the client.

```powershell
dotnet run --project TXSheetControl.Blazor.BarcodeLabels/TXSheetControl.Blazor.BarcodeLabels.csproj --no-launch-profile -- --urls http://127.0.0.1:5216
```

Open `http://127.0.0.1:5216/`. No native server-processing package or barcode font is required for this browser workflow.

## Try the workflow

1. Change the first order number from `00012345` to `00098765` and select Update order. The Code 128 symbol and QR link update from the worksheet data.
2. Open the Packing Label worksheet. Its floating QR code reads the first order through a cross-sheet formula.
3. Download XLSX or PDF. The PDF button exports the Order Labels worksheet with landscape A4 print settings.
4. Choose Reopen exported XLSX to save and reload the workbook in memory. Change the identifier again to confirm that the restored barcode bindings remain live.
5. Save the live workbook as TXWB. Use the file picker to reopen this sample's XLSX or TXWB file.

The sample's order identifiers accept letters, digits, and hyphens. The native Code 128 encoder supports a wider ASCII payload. `https://example.com/orders/` is an illustrative URL prefix, not an implemented tracking service.

## Workbook layout and export behavior

`Services/BarcodeWorkbook.cs` builds both worksheets. In Order Labels, column A contains text identifiers so leading zeros survive. Column D retains an `=A5`-style formula beneath its Code 128 display; column E uses a QR source formula that combines the order URL prefix with the identifier. The packing label uses `Drawings.AddBarcodeAsync` with an explicit anchor and size.

TXWB retains the live workbook model. XLSX contains Excel-compatible pictures and TX metadata: Excel displays the pictures, while reopening in TX Sheet Control restores the live bindings. Excel itself does not regenerate the codes when cells change. A third-party save may remove the custom metadata.

`output` contains the tested XLSX, TXWB, and one-page PDF with first order `00098765`. All three Code 128 symbols and three QR links were decoded from the exported PDF during verification. Check representative printed labels with the printers and scanners used in your deployment.

The repository includes application source and synthetic outputs. Product binaries, license files, build output, and test-host code are excluded.
