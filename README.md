# EditExcelFile

Loads Fixtures/input.xlsx, reads cell values, a displayed date, and a formula, changes E5 to 10 and F5 to 130, and saves output.xlsx and output.pdf. The first amount becomes $1,300.00 and G11 becomes $3,295.00. The original source and the second Notes worksheet remain unchanged.

## Requirements

- .NET 10 SDK.
- TXTextControl.TXSheetControl.Server 2.0.0 from your Text Control distribution or authorized NuGet feed.
- A valid TX Sheet Control license for evaluation or deployment as appropriate.

The project targets net10.0 and pins the package version. It processes workbooks without launching Microsoft Excel or a browser. It is a console sample; the blog's editor screenshots show generated files reopened in TX Sheet Control, not an editor embedded in this console project.

## Install and run

Place your licensed distribution's required NuGet archives in packages/; NuGet.Config uses that local directory plus nuget.org for public dependencies. Alternatively, configure the authorized package feed provided by Text Control. No product packages, feed credentials or license keys are included here.

Set the path to your license file, then run from the repository root:

```powershell
$env:TX_SHEET_LICENSE_PATH = 'C:/licenses/tx-sheet-control.license'
dotnet restore src/EditExcelFile
dotnet run --project src/EditExcelFile --no-restore
```

TX_SHEET_LICENSE can instead contain the license text. The application reads the path first when both variables are present. Output is written to Output/ by default. Pass an output directory after -- to choose another location. Examples/ contains the actual generated documents, diagnostics and recorded verification result.

## Verification

```powershell
dotnet restore tests/Verification
dotnet run --project tests/Verification --no-restore
```

The console verification runner exits nonzero on failure. 12 checks passed against the pinned package; they verify saved/reopened data and formulas, styles where relevant, standard XLSX contents and a PDF signature. The supplied PDF was independently parsed as one page and checked for the expected detail text and total 3295.00; see Examples/pdf-verification.json. Test artifacts go to the ignored TestResults/ directory.

## Formula values and XLSX caches

The engine calculates the formulas and GetValueAsync returns their numeric results. In the generated 2.0.0 XLSX documents, formulas are stored without cached numeric values. Reopening with TX Sheet Control recalculates the expected total; PDF rendering uses the calculated value. A consumer that reads only an XLSX cached value may see an empty result until it recalculates. This sample does not claim that XLSX numeric caches were populated.

## Fixture provenance

Fixtures/input.xlsx is created through the public TX Sheet Control API by Workflow.CreateFixtureAsync. Regenerate it with `dotnet run --project src/EditExcelFile -- --create-input`. It contains Sales plus an unrelated Notes worksheet. The verification runner checks the source SHA-256, retained text and styles, both edited inputs, calculated values, formula text, and invalid-file handling.

## Deployment and licensing

The pinned server package documents Windows, Linux and macOS support with supported x64/Arm64 runtimes; this sample's recorded execution used Windows x64, .NET SDK 10.0.303 and runtime 10.0.14. Publish and deploy the complete output including the engine's native runtime assets and fonts. Test fonts and PDF output in your actual target environment.

A Developer license covers the documented server deployment allowance; distributing the browser spreadsheet editor requires the appropriate OEM deployment license. Consult the current [licensing documentation](https://docs.textcontrol.com/tx-sheet-control/deployment/licensing/) for your application.

## Documentation

- [Server-side .NET processing](https://docs.textcontrol.com/tx-sheet-control/getting-started/document-processing/dotnet/)
- [Load and save](https://docs.textcontrol.com/tx-sheet-control/document-processing/load-save/)
- [XLSX compatibility](https://docs.textcontrol.com/tx-sheet-control/document-processing/xlsx-compatibility/)
- [Mail merge](https://docs.textcontrol.com/tx-sheet-control/mail-merge/)

The sample source is MIT licensed; TX Sheet Control and any optional third-party packages retain their own licenses.
