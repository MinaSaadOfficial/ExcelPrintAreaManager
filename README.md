# Excel Print Area & Page Setup Manager

A professional, high-performance, and resilient standalone **Windows Desktop Application (.NET 8 WPF)** designed to replace complex Excel VBA macros. It provides a beautiful user interface to recursively scan directories and batch-configure print settings, paper size, sheet orientations, margins, and center align behaviors across hundreds of Excel workbooks safely and cleanly.

## Key Features

1. **Robust Directory Scanning:** Recursively scans and enqueues Excel workbooks (`.xlsx`, `.xlsm`, `.xls`), completely ignoring temporary locks (`~$*`), text, word documents, or CSV sheets.
2. **Advanced Range Calculations:**
   - *Manual Range Selection:* Define customized hard ranges (e.g., `A1:CU49`).
   - *Auto-Detect Used Range:* Employs high-fidelity cell-by-cell inspection bypassing empty formatted borders to resolve actual printable boundaries.
3. **Aspect-Ratio Conscious Orientation:** Calculates physical aspect ratios of print layouts against standard paper ratios to choose the most efficient portrait/landscape fitting.
4. **Resilient Error Tolerances:** Bypasses or flags locks, reads, and corrupted workbooks to continue the batch list uninterrupted. Output reports as CSV or TXT format.
5. **Integrated Background Threading:** Uses async/await with COM-level throttling, complete with Pause, Resume, and CancellationToken-based safe halting.
6. **File Backups & Dry Run:** Includes automatic structural sibling file backups (`*_Backup/`) and safe execution pre-tests.

---

## Technical Architecture

The application is structured around a clean, decoupled **MVVM (Model-View-ViewModel)** design:
* **Models:** Strongly typed state files representing configurations, file queue indexes, error reports, and run structures.
* **Services:** Separates disk filesystem operations, background threads, and direct Excel Interop pipelines.
* **Helpers:** Column math utilities, time projection estimators, and zero-dependency base binders.
* **Views:** Responsive modern WPF designs featuring high-contrast grouping panels, progress widgets, and custom grid controllers.

---

## System Requirements

- **Operating System:** Windows 10 (Build 1809 or higher) / Windows 11
- **Architecture:** x64
- **Required Software:** Microsoft Excel 2013 / 2016 / 2019 / 2021 or Microsoft 365 (locally installed with COM accessibility)
- **Framework:** .NET 8.0 Runtime (desktop payload)

---

## How to Build in Visual Studio

1. Open **Visual Studio 2022**.
2. Click **File -> Open -> Project/Solution** and select the file `ExcelPrintAreaManager.sln`.
3. Set the active Solution Configuration to **Release** and platform to **x64** (highly recommended for Excel Interop stability).
4. Perform a **NuGet Restore** to retrieve the `Microsoft.Office.Interop.Excel` package reference.
5. Press **Ctrl + Shift + B** to build the solution.

---

## Publish as a Single Self-Contained EXE

To compile the application as a single self-contained Windows executable (so users do not need to download .NET 8 separately):

### Option A: via Visual Studio GUI
1. Right-click the **ExcelPrintAreaManager** project in the Solution Explorer and select **Publish**.
2. Choose **Folder** as the target and click **Next**.
3. In the profile settings, select **Show All Settings** and adjust:
   - **Deployment Mode:** `Self-Contained`
   - **Target Runtime:** `win-x64`
   - **File publish options:** Check **Produce single file** and **Trim unused code** (optional, recommended to reduce size).
4. Click **Publish**. Navigate to the output directory to locate the standalone `.exe`!

### Option B: via .NET CLI (Command Line)
Open PowerShell or Command Prompt in the project folder and run:
```powershell
dotnet publish -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:PublishReadyToRun=true -p:EnableCompressionInSingleFile=true
```
The output standalone single-file binary will be compiled to:
`.\bin\x64\Release\net8.0-windows\win-x64\publish\ExcelPrintAreaManager.exe`

---

## Developer Operations

### COM Object Cleanup Reference
Excel is a legacy COM framework. Direct .NET references must be released sequentially to prevent `EXCEL.EXE` background leakage:
```csharp
// Clean release inside ExcelService:
ExcelInteropHelper.SafeReleaseComObject(pageSetup);
ExcelInteropHelper.SafeReleaseComObject(sheet);
ExcelInteropHelper.SafeReleaseComObject(sheets);
ExcelInteropHelper.SafeReleaseComObject(workbook);
ExcelInteropHelper.SafeReleaseComObject(workbooks);
_excelApp.Quit();
ExcelInteropHelper.SafeReleaseComObject(_excelApp);
```
Always wrap setup iterations inside `try-finally` scopes.

---
*Developed with pristine architecture to ensure high throughput, corporate layout safety, and responsive execution.*
