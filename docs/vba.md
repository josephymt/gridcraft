# VBA & `.xlsm` Macro Support in GridCraft+

GridCraft+ includes a pure-Rust, clean-room Microsoft Excel VBA engine (`crates/vba`) integrated directly into the calculation engine (`gridcraft-calc`), workbook session (`gridcraft-engine`), desktop UI (`gridcraft-ui-egui`), and headless CLI (`gridcraft-cli`).

Because the interpreter, [MS-OVBA] container parser, standard library, built-in objects, and Excel Object Model bridge are written in Rust with zero Windows COM or OLE runtime dependencies, `.xlsm` macros and VBA user-defined functions (UDFs) run natively across Windows, macOS, Linux, BSD, CLI, and WebAssembly.

---

## Security & Trust Model

GridCraft+ enforces defense-in-depth before any VBA code runs:

### 1. Per-Session Macro Trust (`MacroTrust`)

- Every workbook loaded from disk starts in **`MacroTrust::Untrusted`** state.
- Untrusted workbooks **never** execute `Workbook_Open`, `Worksheet_Change`, worksheet UDFs, or manual `Sub` procedures.
- To execute macros or UDFs, the user or caller must explicitly opt in for the current session via one of:
  - Clicking **Enable Macros** in the yellow Excel-style Trust Bar at the top of the window.
  - Clicking **Enable Macros** in the **Macros** dialog (`Alt+F8`).
  - Running the engine command `vba.trust` with `{"trusted": true}` (or `vba.run` with `{"approve": true}`).

### 2. Strict Sandbox Policy (`VbaPolicy`)

Even after a workbook is trusted, the VM runs under **`VbaPolicy::strict()`** by default (`allow_shell = false`, `allow_file_io = false`, `allow_unsafe_com = false`).

| Category | Blocked APIs | Behavior |
|---|---|---|
| Process / Shell | `Shell` | Rejected with `VbaError::SecurityBlocked` (runtime error `70`) |
| Filesystem I/O | `Kill`, `FileCopy`, `RmDir`, `MkDir`, `Open`, `ChDir`, `ChDrive`, `SetAttr` | Rejected with `VbaError::SecurityBlocked` (runtime error `70`) |
| External COM / ActiveX | `GetObject`, `CreateObject(...)` (except `Scripting.Dictionary` and `VBScript.RegExp`), `New <Class>` (except `Collection`, `Scripting.Dictionary`, `VBScript.RegExp`) | Rejected with `VbaError::SecurityBlocked` (runtime error `70`) |

> [!IMPORTANT]
> `VbaError::SecurityBlocked`, `VbaError::BudgetExceeded`, and `VbaError::CallDepthExceeded` are **uncatchable** by `On Error Resume Next` and `On Error GoTo` — malicious or runaway macros cannot suppress sandbox or budget faults.

### 3. Execution & Decompression Budgets (`VmConfig`)

- **Instruction budget:** `100,000` VM instructions per top-level entry call by default (overridable per call via `vba.run`'s `maxInstructions` parameter).
- **Call-stack depth:** `128` nested procedure calls maximum.
- **OVBA stream cap:** `MAX_DECOMPRESSED_BYTES = 16 MiB` per decompressed stream and per `vba.setModule` payload to defend against crafted CFB/zip bombs.

---

## `.xlsm` Extraction, Round-Trip & CLI Usage

### MS-OVBA Container Support

- Extracts VBA modules from `xl/vbaProject.bin` (OLE2/CFB compound file), parsing `VBA/dir` and decompressing streams using [MS-OVBA] §2.4.1 RLE/LZ77 decompression.
- **Multi-codepage decoding:** honours `PROJECTCODEPAGE` for module names, stream names, and source text across Windows-1250 through Windows-1258, Shift-JIS (`932`), GBK (`936`), EUC-KR (`949`), Big5 (`950`), and UTF-8 (`65001`).
- **Lossless round-trip:** when a workbook's VBA project is not modified, the original `xl/vbaProject.bin` bytes are preserved verbatim on save.
- **Live project regeneration:** when a module is created or edited via the VBA Project Editor or `vba.setModule`, GridCraft+ regenerates a valid MS-OVBA CFB container (`PROJECT`, `VBA/_VBA_PROJECT`, `VBA/dir`, and compressed module streams with `TextOffset = 0`, stripping stale `PerformanceCache` blobs) so the saved `.xlsm` remains valid in Microsoft Excel.

### Inspecting Workbooks with `gridcraft-cli vba`

```sh
# List modules and line counts in an .xlsm / .xltm workbook
gridcraft-cli vba report.xlsm

# Dump the full source code of every extracted module
gridcraft-cli vba report.xlsm --dump

# Dump only a specific module (case-insensitive)
gridcraft-cli vba report.xlsm --module Module1

# Emit machine-readable JSON (hasVbaProject, rawBytes, modules[])
gridcraft-cli vba report.xlsm --json
```

### Running Macros Headlessly with `gridcraft-cli run`

```sh
# Trust the workbook, run Macro1, and print the resulting used cell range
gridcraft-cli run \
  --in report.xlsm \
  --cmd 'vba.trust={"trusted":true}' \
  --cmd 'vba.run={"name":"Macro1"}' \
  --print used

# Supply InputBox responses, set a custom instruction budget, and save to a new .xlsm
gridcraft-cli run \
  --in report.xlsm \
  --cmd 'vba.run={"name":"FillReport","approve":true,"inputs":["Alice"],"maxInstructions":250000}' \
  --out report-out.xlsm
```

### Engine & Automation Commands (`vba.*`)

All UI actions, CLI invocations, MCP tool calls, and control-channel requests route through four engine commands:

| Command | Parameters | Returns |
|---|---|---|
| `vba.list` | `{}` | `{hasProject, trusted, modules: [{name, kind, source}], subs: [{name, module}], functions: [{name, module, minArgs, maxArgs}]}` |
| `vba.trust` | `{trusted?: bool, runOpen?: bool}` (defaults: `true`, `true`) | `{trusted, messages, debugOutput}` |
| `vba.run` | `{name, inputs?: [String], maxInstructions?: u64, approve?: bool}` | `{name, messages, inputPrompts, debugOutput, instructions, screenUpdating}` |
| `vba.setModule` | `{name, source, kind?: "standard"\|"class"\|"document"\|"form"}` | `{name, modules}` |

---

## Worksheet UDFs (User-Defined Functions)

- Any `Public Function` declared in a standard module (`ModuleKind::Standard`) is automatically discovered and registered in the calculation engine's dependency graph once the workbook is trusted (`MacroTrust::Trusted`).
- Formulas such as `=DiscountPrice(B2, 0.15)` recalculate incrementally alongside built-in worksheet functions whenever upstream cells change or when module source is saved via `vba.setModule`.
- While a workbook remains `Untrusted`, VBA UDFs do not execute.

---

## Supported VBA Language, Standard Library & Built-In Objects

### Language & Control Flow

- **Directives & declarations:** `Option Explicit`, `Option Base`, `Dim`, `ReDim` / `ReDim Preserve`, `Const`, `Enum ... End Enum`, `Public` / `Private` visibility, `Sub` / `Function` with `ByRef` (default), `ByVal`, `Optional` (with default values), array parameters, and `ParamArray`.
- **Control flow:** `If ... ElseIf ... Else ... End If`, `Select Case` (values, `To` ranges, `Is` comparisons, `Case Else`), `For ... To ... Step ... Next`, `For Each ... In ... Next`, `Do [While|Until] ... Loop [While|Until]`, `With ... End With`, `Exit Sub`, `Exit Function`, `Exit For`, `Exit Do`, `GoTo` and labels.
- **Error handling:** `On Error GoTo <label>`, `On Error Resume Next`, `On Error GoTo 0`, `Resume`, `Resume Next`, `Resume <label>`, and `Err` object state.
- **Diagnostics:** `Debug.Print` (with `;` and `,` separators), captured into `debugOutput` and displayed in the VBA Project Editor's Immediate / Output pane.

### Standard Library Highlights

- **Strings:** `Len`, `Left`, `Right`, `Mid`, `InStr`, `InStrRev`, `Trim`, `LTrim`, `RTrim`, `UCase`, `LCase`, `Split`, `Join`, `Replace`, `StrConv`, `StrComp`, `StrReverse`, `Filter`, `Asc`, `Chr`, `Space`, `String`.
- **Conversions:** `CStr`, `CInt`, `CLng`, `CDbl`, `CBool`, `CDate`, `Val`, `CVErr`, `Hex`, `Oct`.
- **Math:** `Abs`, `Round` (banker's rounding), `Int`, `Fix`, `Sgn`, `Sqr`, `Log`, `Exp`, `Sin`, `Cos`, `Tan`, `Atn`, `Rnd`.
- **Dates & Formatting:** `DateSerial`, `DateValue`, `Year`, `Month`, `Day`, `Hour`, `Minute`, `Second`, `Weekday`, `DateAdd`, `DateDiff`, `Format`.
- **Arrays & Inspection:** `Array`, `LBound`, `UBound`, `IIf`, `Choose`, `Switch`, `IsEmpty`, `IsNull`, `IsNumeric`, `IsArray`, `IsDate`, `IsError`, `IsObject`, `IsMissing`, `VarType`, `TypeName`, `RGB`.
- **Built-in constants:** `vbCrLf`, `vbNewLine`, `vbCr`, `vbLf`, `vbTab`, `vbNullString`, `vbBinaryCompare`, `vbTextCompare`, `vbOKOnly`..`vbNo`, `xlUp`, `xlDown`, `xlToLeft`, `xlToRight`, `xlCalculationAutomatic`/`Manual`/`Semiautomatic`, `xlAscending`, `xlDescending`, `xlYes`, `xlNo`, `xlGuess`.

### Pure-Rust Built-In Objects

| Object | Instantiation | Supported Features |
|---|---|---|
| **`Collection`** | `New Collection`, `New VBA.Collection` | `Add` (with optional `Key`, `Before`, `After`), `Item`, `Remove`, `Count`, `For Each` iteration |
| **`Scripting.Dictionary`** | `CreateObject("Scripting.Dictionary")`, `New Dictionary` | `Add`, `Item` (get/set), `Exists`, `Remove`, `RemoveAll`, `Keys`, `Items`, `Count`, `CompareMode`, `For Each` |
| **`VBScript.RegExp`** | `CreateObject("VBScript.RegExp")`, `New RegExp` | `Pattern`, `Global`, `IgnoreCase`, `Multiline`, `Test`, `Execute` (`MatchCollection`, `Match` with `Value`/`FirstIndex`/`Length`/`SubMatches`), `Replace` |

---

## Excel Object Model & Events

GridCraft+'s `EngineVbaHost` exposes the core Excel Object Model directly on top of the live workbook:

- **`Application`**: `Calculation`, `ScreenUpdating`, `EnableEvents`, `CutCopyMode`, `DisplayAlerts`, `StatusBar`, `WorksheetFunction`, `ActiveWorkbook` / `ThisWorkbook`, `ActiveSheet`, `ActiveCell`, `Selection`, `Workbooks`, `Worksheets` / `Sheets`, `Range`, `Cells`, `Name`, `Calculate`, `InputBox`.
- **`Workbook` / `Workbooks`**: `Name`, `ActiveSheet`, `Worksheets` / `Sheets`, `Count`, `Item`.
- **`Worksheet` / `Worksheets`**: `Name` (get/set, automatically rewriting formula references across the workbook), `Index`, `UsedRange`, `Range`, `Cells`, `Rows`, `Columns`, `Parent`, `Add`, `Activate` / `Select`, `Calculate`, `Delete`.
- **`Range`**:
  - Values & formulas: `Value`, `Value2`, `Formula`, `FormulaR1C1`, `HasFormula`, `Text`, `NumberFormat`.
  - Geometry & navigation: `Row`, `Column`, `Count`, `Address`, `RowHeight`, `ColumnWidth`, `Rows`, `Columns`, `EntireRow`, `EntireColumn`, `Offset`, `Resize`, `End(xlUp | xlDown | xlToLeft | xlToRight)`, `CurrentRegion`, `Item`, `Worksheet` / `Parent`.
  - Formatting: `Interior`, `Font`.
  - Operations: `Clear`, `ClearContents`, `ClearFormats`, `Copy`, `Find`, `Sort`, `Select` / `Activate`, `Calculate`.
- **`Application.WorksheetFunction`**: dispatches into GridCraft's 500+ formula functions (including `INDEX`, `IFERROR`, `XLOOKUP`, `SUMIF`, `VLOOKUP`, `MATCH`, etc.), recalculating referenced ranges before evaluation and raising VBA runtime error `1004` on spreadsheet error values.
- **Interactive prompts:** `MsgBox` and `InputBox` / `Application.InputBox` display native modals in the desktop UI and return captured prompts / accept scripted `inputs` in headless CLI runs.
- **Events:**
  - `Workbook_Open`: runs automatically when the user trusts a workbook (unless `vba.trust` is called with `runOpen: false`).
  - `Worksheet_Change`: fires on worksheet cell edits when the workbook is trusted and `Application.EnableEvents` is `True`.

---

## Desktop UI Workflows

1. **Security Trust Bar:** Opening an `.xlsm` or `.xltm` workbook with VBA displays a yellow warning bar (`Security Warning: Macros have been disabled.`) with **Enable Macros**, **View VBA…**, and dismiss controls.
2. **Macros Dialog (`Alt+F8` or Automate → Macros):** Lists public VBA `Sub` procedures alongside recorded GridCraft macros and Automate scripts. Select a VBA procedure to **Run**, click **Enable Macros**, or open **View / Edit VBA…**.
3. **VBA Project Editor & Immediate / Output Pane:**
   - Browse standard, document, class, and form modules in the project tree.
   - Edit VBA source code or add a new module and apply changes directly to the workbook (`vba.setModule`).
   - Run procedures straight from the editor and inspect up to 200 lines of `Debug.Print` output and instruction counts in the **Immediate / Output** pane.
4. **UserForm Preview:** For form modules containing `.frm`-style `Begin ... End` definitions or MSForms attributes, the editor offers a live **Form Preview** tab rendering `Label`, `TextBox`, `CommandButton`, `CheckBox`, `ComboBox`, `ListBox`, and `Frame` controls and invoking `CommandButton` click handlers via `vba.run`.

---

## Known Limitations

- **No Windows COM / ActiveX / OLE automation:** Third-party COM libraries (such as `ADODB`, `MSXML2`, `WScript.Shell`, `Outlook.Application`, or ActiveX sheet controls) are not implemented and are blocked by `VbaPolicy::strict()`.
- **No external DLL / Win32 FFI (`Declare` / `Declare PtrSafe`):** Native OS library declarations cannot be executed.
- **No full binary `.frx` UserForm designer round-trip:** UserForm Preview parses text `.frm` control layouts and attributes; binary `.frx` resource blobs and the full MSForms control object hierarchy are not yet implemented.
- **Language features still in progress:** Custom user-defined VBA Class Modules (`Class_Initialize` / `New MyClass`), `Type ... End Type` user-defined types, `Property Get/Let/Set` procedures, and `GoSub` are not yet supported.
- **No filesystem or shell execution under default policy:** `Open #1`, `FileSystemObject`, `Kill`, and `Shell` are intentionally disabled in the sandbox.
- **No interactive VBA breakpoint debugger yet:** Step-through breakpoints and watch windows are not yet built into the VBA Project Editor; use `Debug.Print` with the Immediate / Output pane to trace execution.
