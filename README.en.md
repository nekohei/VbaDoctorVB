# VbaDoctorVB

[日本語](README.md) | English

VbaDoctorVB is an experimental VB.NET implementation of a local MCP server for Excel and Access VBA automation.

The existing C# VbaDoctor remains the production reference implementation. This repository starts independently from a small MCP-over-stdio foundation and will grow in VB.NET-native form.

## Requirements

- Windows x64
- .NET 10 SDK
- Microsoft Excel for Excel COM tools

## Build

```powershell
dotnet build VbaDoctorVB.sln
```

## Run

```powershell
dotnet .\src\VbaDoctorVB\bin\Debug\net10.0-windows\VbaDoctorVB.dll
```

The server reads one JSON-RPC request per line from standard input and writes responses to standard output. Diagnostic output must go to standard error so that the MCP stream remains valid.

## Current MCP tools

- `ServerStatus`: returns the server version, VB.NET runtime, operating system, and process ID.
- `StartComWorker`: starts the owned COM Worker child process and verifies JSON Lines communication.
- `ComWorkerStatus`: checks the current owned COM Worker process.
- `StopComWorker`: gracefully stops the owned COM Worker process.
- `OpenWorkbook`: opens a workbook in a new Excel process owned by VbaDoctorVB.
- `ListOpenFiles`: lists workbooks opened by the owned Excel process.
- `CloseFile`: closes an owned workbook, optionally saving changes.
- `ExcelProcessStatus`: reports the owned Excel PID and open workbooks.
- `RecoverExcel`: recovers an owned Excel process without terminating it by default when open-workbook state is unknown or workbooks remain open.
- `ListVbaModules`: lists VBA components in an open Excel workbook.
- `GetRangeValues`: reads up to 10,000 cells from an open workbook as a two-dimensional JSON array.
- `SetRangeValues`: writes a two-dimensional JSON array to up to 10,000 cells without saving the workbook automatically.
- `ExportSheetToJson`: reads a worksheet `UsedRange` as AI-oriented JSON with optional formulas, displayed text, merge details, and empty cells. `MaxCells` limits emitted cells and `MaxScannedCells` independently limits scanned cells. A workbook opened by file path is opened with macros force-disabled.
- `GetVbaCode`: reads the code in a VBA component.
- `SetVbaCode`: replaces the code in a VBA component; known VBE reset confirmations are approved by default and `DoctorTimeout` is configurable.
- `AddVbaModule`: adds a standard or class module.
- `RemoveVbaModule`: removes a non-document VBA component.
- `CheckDialog`: reports native dialogs owned by VbaDoctorVB's Excel process.
- `DismissDialog`: validates that a dialog belongs to an owned Excel process, enters text in the first Edit when requested, and clicks the exact button text.
- `Screenshot`: saves the owned Excel process's visible, non-minimized main window as a PNG. If PrintWindow fails, it captures the window's intersection with each connected monitor, including multi-monitor layouts and negative coordinates. The fallback can include other windows covering Excel.
- `RunMacro`: runs an Excel VBA macro synchronously on the Worker's STA thread. Exceeding `Timeout` or `DoctorTimeout` terminates only the Worker.
- `GetMacroResult`: retained for compatibility and returns a recently stored macro result by request ID.
- `CompileVbaProject`: initializes the workbook's VBA project, then compiles it through the VBE using UI Automation with a SendKeys fallback. If the VBE compile command is disabled because the project is already compiled, it returns `Status=Ok` and `Reason=AlreadyCompiled`. VBE preparation failures include `Stage` and `ErrorCode`.
- `SyncToSource`: opens the workbook with macros force-disabled and exports VBA components as CP932 source files that can be imported into the VBE manually.
- `SyncFromSource`: opens the workbook with macros force-disabled, converts UTF-8 source files to CP932 temporary files, and imports them into a workbook.
- `ApplyVbaSourceToWorkbook`: opens the workbook with macros force-disabled and applies a source directory, with optional ASCII temporary-file handling. `UseAsciiTempPath=true` requires `CloseAfterApply=true`.
- `CreateWorkbookFromVbaSource`: creates a new `.xlsm` from a VBA source directory without overwriting an existing file.
- `GetRibbonXml`: reads both `customUI/customUI.xml` and `customUI14/customUI14.xml` from an Office workbook package without starting Excel.
- `SetRibbonXml`: validates and replaces an existing ribbon XML entry while preserving its encoding and BOM, after creating a local workbook version.
- `SyncRibbonToSource`: exports ribbon XML byte-for-byte under `<source>/ribbon`, together with an encoding manifest and scoped Git attributes.
- `SyncRibbonFromSource`: validates and imports the managed ribbon source after creating a local workbook version.
- `CheckEncoding`: reports source encodings and characters that cannot be represented in CP932.
- `CheckVbaGitAttributes`: checks the standard VBA `.gitattributes` rules.
- `EnsureVbaGitAttributes`: creates or updates the standard VBA `.gitattributes` rules while preserving unrelated lines.
- `CreateWorkbookVersion`: copies the saved workbook into local version history.
- `ListWorkbookVersions`: lists locally retained workbook versions.
- `RestoreWorkbookVersion`: backs up the current workbook and restores a selected local version.

Excel COM automation runs only in the child Worker. It creates a new Excel process and never attaches to an arbitrary existing Excel process. The Worker reports its Excel PID immediately after creation and monitors the parent MCP process. The parent records the PID with the process name and start time so that PID reuse cannot target an unrelated process.

The core Excel tool contract uses `OpenWorkbook.FilePath`, optional `EnableMacros` (default `false`), `CloseFile.FileName`, and optional `Save` (default `true`). `EnableMacros=false` explicitly uses Office's force-disable automation security mode rather than inheriting the current Excel setting; callers must explicitly opt in with `EnableMacros=true`. Source synchronization and application workflows always open files with macros force-disabled. A timeout or transport failure terminates the Worker but retains the recorded Excel process for explicit recovery instead of automatically discarding potentially unsaved work. `StopComWorker` refuses to stop while owned workbooks remain open.

VBA mutation tools monitor owned Excel processes for the known VBE project-reset confirmation. `SetVbaCode`, `AddVbaModule`, `RemoveVbaModule`, `SyncFromSource`, `ApplyVbaSourceToWorkbook`, and `CreateWorkbookFromVbaSource` approve that specific confirmation by default; callers can disable it with `ConfirmKnownVbeDialogs=false`. Their Worker wait can be adjusted with `DoctorTimeout`.

The VBA component tools require Excel's normal permission to access the VBA project object model. VbaDoctorVB does not change that Office trust setting.

`SyncToSource` keeps `.bas`, `.cls`, `.frm`, and `.dcm` files in CP932 so they can be imported into the VBE manually. UserForm `.frx` files remain binary. Existing source files that no longer correspond to workbook components are reported as `orphaned` and are not deleted automatically. The standard `.gitattributes` rules use `working-tree-encoding=CP932`: VBA text stays CP932 with CRLF in the working tree, while Git stores its normalized text representation as UTF-8 in the index.

`SyncFromSource`, `ApplyVbaSourceToWorkbook`, and `CreateWorkbookFromVbaSource` reject text that cannot be represented in CP932 before handing source files to the VBE. Document-module `.dcm` files update the matching workbook or worksheet code module instead of replacing that component. New workbooks must use the `.xlsm` extension and existing destination files are never overwritten.

Ribbon source uses a package-shaped layout so both Office ribbon generations remain distinguishable:

```text
src/ribbon/
  .gitattributes
  ribbon-manifest.json
  customUI/customUI.xml
  customUI14/customUI14.xml
```

`SyncRibbonToSource` preserves the workbook entry's bytes in the working tree. Its scoped `.gitattributes` converts non-UTF-8 XML (for example CP932) to UTF-8 in the Git index and restores the original encoding on checkout. `SyncRibbonFromSource` requires the source encoding and BOM to continue matching the manifest. It replaces existing package entries only; adding a new ribbon part is intentionally excluded because that also requires package relationship and content-type changes.

`SyncFromSource` and `ApplyVbaSourceToWorkbook` require their close-after option to remain enabled. They first verify that the target workbook is not open or locked, apply changes to a working copy, then verify the target again before replacing it. They also compare the target file's size, last-write time, and SHA-256 hash to detect concurrent changes. On conflict, the original workbook is not modified. Results use `target_already_open`, `target_opened_during_operation`, or `target_changed_during_operation`; conflicts detected after a working copy is created include `working_copy_path` so the prepared copy can be inspected.

While a Worker command is running, the parent checks owned Excel processes for native dialogs every 200 ms. Known VBE reset confirmation dialogs are clicked only when `ConfirmKnownVbeDialogs` is explicitly enabled. An unknown VBA dialog terminates the Worker while retaining the owned Excel PID for inspection or explicit recovery.

## Local workbook versions

Workbook binaries are stored under `<repository>/.vba-doctor/versions` and are automatically excluded from Git. Version files use the original workbook name and local timestamp:

```text
MyWorkbook_20261214-153045-123.xlsm
```

Only the workbook state already saved on disk is copied. Unsaved Excel changes are not captured. A restore is refused while the target workbook is open or otherwise locked, and the current workbook is retained as a version before replacement.

Tool names and public arguments use PascalCase.
