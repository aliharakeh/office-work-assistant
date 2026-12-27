# Office Work Assistant

This is a **.NET Framework 4.8** WPF app for **Windows 7 SP1**.

- Target `v4.8` only. Do not retarget to `net6`, `net8`, `net10`, or any SDK-style modern .NET. Those do not run on Windows 7.
- Keep the classic `.csproj` (`ToolsVersion`, `TargetFrameworkVersion`). Do not convert to an SDK-style project.
- Do not install or require a modern .NET SDK to work on this repo. Build with Visual Studio or Framework MSBuild.
- End users need the **.NET Framework 4.8 runtime**, not an SDK. Do not add APIs, NuGet packages, or OS features that need Windows 8+.
- Prefer Framework BCL + WPF. If a package needs `netstandard2.1` or a TFM newer than `net48`, do not use it.
- Framework MSBuild compiles with the C# 5 compiler: no `$""` strings, `?.`, `nameof`, `out var` or expression-bodied members.

## Compile

Close a running instance first if MSBuild cannot overwrite the exe:

```
%WINDIR%\Microsoft.NET\Framework\v4.0.30319\MSBuild.exe OfficeWorkAssistant.csproj /p:Configuration=Release /v:minimal
```

## Run

Compile Release first, then start that build. Visual Studio/`devenv` is not required.

```
bin\Release\OfficeWorkAssistant.exe
```

## Architecture

The app has four modes over one code base: Guided mode (questions whose answers build a pipeline), Builder mode (the pipeline canvas — every tool is a pipeline step, there is no Home page and no stand-alone tool page) and Run mode (a saved pipeline with only the file and folder choices a run needs). Run mode is not a second engine: it loads a pipeline, fills in paths, and runs it through `PipelineWork`. Scan mode (`Features/Scan`: `ScanPage` + `ScanWork`) is separate from pipelines: it scans pages through WIA 2.0 (late-bound COM on an STA thread; part of Windows 7) and saves them as one PDF with PDFsharp.

Feature-folder layout (classic `.csproj`, no SDK globbing — every file needs an explicit entry):

```
App.xaml / App.xaml.cs
Views/
  MainWindow.xaml(.cs)   -> namespace OfficeWorkAssistant.Views   (Builder / Run / Scan switch over a Frame showing one page)
Features/
  Pipeline/              -> Builder mode: the main page, canvas, saved pipelines (PipelineStore), running (PipelineWork);
                            Run mode: RunnerPage.xaml(.cs) (the saved pipelines as user-friendly items),
                            RunnerWork.cs (its pure logic);
                            Guided mode: GuidePage.xaml(.cs) + GuidePage.Questions.cs + GuidePage.Other.cs, GuideWork.cs, GuideFormulas.cs,
                            GuideFiles.cs (several files, lookups and comparisons), GuideStyles.cs + GuidePage.Style.cs (highlight, format, chart),
                            GuideTotals.cs (totals per group, one row per key), GuideCatalog.cs + GuideRecipes.cs + GuidePage.Menu.cs (the ready-made options, search),
                            GuidePictures.cs + GuidePictures.List.cs (vector picture per option, icons)
  <Name>/                -> namespace OfficeWorkAssistant.Features.<Name>
    <Name>Page.xaml(.cs)    step editor (UserControl)
    <Name>Work.cs           pure logic, no WPF
  (ExcelProcessing, FillColumns, FilterSort, Templates, CleanText, SplitCombine, RemoveDuplicates,
   ArrangeColumns, Append, Highlight, FormatSheet, FileOps, MergeDuplicates, FormulaGuide,
   LoadFolder, GroupRows, Summarize, Chart)
Excel/                   -> namespace OfficeWorkAssistant.Excel        (shared .xlsx read/write, grid headers, column
                            letters and RowLookup, RowMatcher (row matching across sheets, used by Fill columns and Highlight),
                            MatchBuilderWindow + MatchLinks (the visual match builder; links <-> match formula),
                            SheetStyle/CellStyle, CellStylePicker control, Aggregate (shared sum/count/join rules),
                            SheetChart + SheetChartWriter (charts Save draws with the Open XML SDK))
Expressions/             -> namespace OfficeWorkAssistant.Expressions  (shared formula engine; FormulaIndex speeds up `==` lookups for
                            RowMatcher, Find files and Merge folders without changing results)
```

- `MainWindow` has a Guided / Builder / Run / Scan mode switch and shows `GuidePage`, `PipelinePage`, `RunnerPage` or `ScanPage` in its `Frame`; it asks the guided, pipeline and scan pages (`CanClose`) before closing. Step editors are `UserControl`s hosted in the pipeline page's right-hand sidebar (`PipelinePage.Steps.cs`): one tab per branch (a last step plus every step feeding it), one section per step, all editors visible at once; only the Formula guide is navigated to, and goes back with `NavigationService.GoBack()`.
- `Features/<Name>/` holds one self-contained step: the editor control plus `<Name>Work.cs`. `FileOps` holds several file steps (List / set / map, List folder, Find files, File action), and `SplitCombine` holds Split column and Combine columns. `FormulaGuide` is a help page, not a step.
- Data passes as `DataTable` with `object` columns; the real header is `DataColumn.Caption` (use `ExcelFile.Header` / `ExcelFile.FindColumn` / `ExcelFile.AddColumn`).
- Namespaces must match folders: `OfficeWorkAssistant.Views`, `OfficeWorkAssistant.Features.<Name>`. XAML `x:Class` must match the code-behind namespace.
- `App.xaml` `StartupUri` is `Views\MainWindow.xaml`.
- Saved pipelines are `<name>.xml` in `Documents\Office Work Assistant\Pipelines` (`PipelineStore`). The file name is the pipeline name; there is no save dialog. `order.txt` beside them holds the order Run mode shows them in.

## Pipeline and steps

`Features/Pipeline` is the only feature allowed to reference other features (their Work, settings and Page classes). No feature may reference `OfficeWorkAssistant.Features.Pipeline`, and features do not reference each other.

A step provides, inside its own folder:

1. An XML-serializable settings class in `<Name>Work.cs`: public get/set properties, a parameterless constructor that fills lists and sets defaults, no `char` or interfaces.
2. A static method in `<Name>Work.cs` that takes the input `DataTable`(s) and the settings and returns a new `DataTable`, never changing its inputs.
3. An editor `UserControl` (named `<Name>Page`) whose only constructor is `(DataTable input(s), string label(s), <Name>Settings settings, Action<<Name>Settings> use)` (steps without inputs drop the tables and labels). It shows the inputs, has an "Apply to step" button that validates and calls `use(...)`; the pipeline sidebar hides that button and clicks it itself a moment after each edit, so warnings in these handlers must go through `Notices.Show` (Excel/Notices.cs), not `MessageBox.Show`, to stay silent during auto-apply. It never navigates and has no Back button or title: the pipeline page shows the step name above it. No Browse, sheet picker or Save: Load file and Save file are pipeline steps. The N-input Append step takes `(IList<DataTable> inputs, IList<string> labels, IList<string> names, AppendSettings settings, Action<AppendSettings> use)`.

Adding a step kind touches:
- `PipelineStepKind` (always append: pipelines store the kind by name). Add file kinds to `IsFileKind` and style kinds to `IsStyleKind`.
- An `[XmlElement]` on `PipelineNode.Settings`.
- In `PipelineWork`: `Ports`, `KindLabel`, `KindDescription`, `SettingsFit`, `Summary` and `RunNode`. Also `IsActionKind` / `DescribeAction` / `RunActions` if it changes the disk.
- In `PipelinePage`: `PaletteGroups` and `EditStep`.
- In `OfficeWorkAssistant.csproj`: explicit `<Page>` + `<Compile>` (with `<DependentUpon>`) entries for the editor, and a `<Compile>` entry for the Work file.
- In `README.md`: a short description.

Rules:
- Every column list, drop-down or checklist in an editor shows the column letter before the header, as `A - Qty` (`ExcelColumns.Label` / `Labels`), never the header alone. Editable pickers that store a header map the picked label back with `ExcelColumns.HeaderFromLabel` and show a stored header with `ExcelColumns.LabelFor`.
- Pages and Work store column references as Excel letters. A pipeline stores header names so steps survive upstream column changes; `PipelineWork.*ToNames` / `*ToLetters` convert at the edges. Formulas (`$Qty`, `$A`) are passed through unchanged.
- `PipelineWork.Run` computes every step first. Run preview stops there and never touches the disk.
- Steps that change the disk (File action, Merge folders: `IsActionKind`) only **plan** in `RunNode`, giving a table with a `Status` column. On Run and save files, and only after every step has worked, `RunActions` carries them out in order, planning each one again against the current disk first. It then runs their downstream steps again, so a Save gets the real outcome. Only after that does `WriteSaves` write the Excel files (new files before new sheets).
- `PipelinePage.RunAll_Click` confirms the replaced files and each action's item count before running.
- Ports are fixed per kind (`Ports`), except Append: `InputPorts` gives it `In1..In(n+1)`, one per link plus a free one. `CompactPorts` renumbers its links after one is removed, and the page rebuilds its box (`RebuildView`).
- Styling travels on the table: `ExcelFile.WithStyle` returns a copy carrying a `SheetStyle` in `ExtendedProperties`, and `ExcelFile.Save` writes it. Never change a cached table or a `SheetStyle` already on a table; copy first. `PipelineWork.RunStep` clears the style from the result of every step except `IsStyleKind` steps and Save, because other steps may move rows. Formula conditions resolve names with `RowLookup` (letters, then headers, then built-ins, plus `$Value`).
- Charts travel on the table like styles: `ExcelFile.WithChart` returns a copy with one more `SheetChart` (column positions), and `ExcelFile.Save` draws them after ClosedXML writes the workbook. `OutputItem` clears charts with the style for every step except `IsStyleKind` steps (Chart is one) and Save. Save in Update mode refuses a table with charts.
- Load folder (`LoadFolder`) yields a batch whose size is only known when it runs, so it never maps outputs (`MapsOutputs`), and a link from a step with a single output key carries all of that step's results (`LinkedItems`).
- File step results are plain tables: lists have `Key`/`Value` columns, and file lists have `Type, Name, Path, Folder, Relative, Size, Modified`. File and folder items each have their own formulas (filters, match, subfolder, name).
- Load file names columns from sheet column A and tracks where data came from (`Excel/SheetOrigin.cs`): each `DataRow` has its sheet row and each `DataColumn` its sheet column per source sheet. A blank or missing header gets its column letter as a made-up name (`ExcelFile.IsGeneratedHeader`); `RealHeader` is blank for those, and Save writes them as blank cells. A step that keeps or reorders rows must call `SheetOrigin.CopyRow` (or `CopyRows` after `Copy()`) for each result row, and `CopyColumn` when it renames a column; `PipelineWork.RunStep` passes column origins on by header for everything else. Save file's `UpdateSheet` mode plans in `RunNode` (`SheetUpdate.Plan`) and writes only changed cells with the Open XML SDK (`SheetPatch`) in `WriteSaves`, after new files and before new sheets.
- Run mode lives in `Features/Pipeline` too (`RunnerPage` + `RunnerWork`). `PipelineStepEditor` shares the feature editors and column conversions with Builder mode. A pipeline with no Save file, Save text / JSON, File action or Merge folders step has nothing to run, so Run mode says so.
- `RunnerWork` changes only the pipeline it loaded in memory, for that one run. It must never save a pipeline file, so a run never writes back the choices the user made.
- Each step has a `ShowInRunMode` checkbox in Builder mode, defaulting to false for every kind. Checked steps expose all their settings in Run mode; unchecked steps execute with saved settings and show no editable section. Run mode uses the shared feature editors against real upstream preview data, and applies settings only to its in-memory pipeline. Preparing an editor must never perform disk actions or write outputs. A missing panel flag defaults to false; explicitly saved choices are preserved.
- Guided mode lives in `Features/Pipeline` too. A `GuideTask` holds answers, `GuideWork.Settings` turns them into one step's settings (columns by name, as a pipeline stores them), and `GuideSession` runs every position through `PipelineWork.Run` for the preview. It never writes to disk except for Run now and Save. `GuideTask.Advanced` holds settings made in the full step editor and replaces the answers. `GuideSource` is what it starts from (one file, picked files, a folder). An answer becomes a list of `GuideStep`s; Lookup, Compare and AddRows (`GuideFiles.cs`, questions in `GuidePage.Other.cs`) take several, with their own Load step. `GuideFiles.Joint` puts both files side by side so conditions and calculations can use either; its columns carry their `$1_` / `$2_` reference. With one result per file (`GuideSource.PerFile`) a position holds a batch: read it through `GuideSession.View` or `PipelineWork.ResultItems`, and fill with `FillColumnsSettings.FillEach`, because a match formula otherwise fills only the first table. Highlight has the same option (`HighlightSettings.StyleEach`), and `SelfLookup` matches a sheet with itself. Style tasks (`GuideStyles.IsStyle`) stay after every other task: insert with `GuideSession.PlaceFor`, move only when `CanMove`. A new task kind touches `GuideTaskKind`, `GuideWork` (`StepKind`, `Check`, `Settings`, `TaskLabel`, `TaskHint`, `Describe`) and `GuidePage.Questions.cs`.
- The guided menu lists `GuideRecipe`s (`GuideRecipes.cs`), not task kinds. A recipe is a `GuideTask` with its settings made (`Start`) plus `GuideAsk`s for what only the user can know; `Settle` works out what follows from the answers, and `Prepare` suggests columns only when the data makes them likely. `GuideTask.Recipe` keeps its id, so reopening shows the same few questions; "All options..." blanks it and the full question of the kind takes over, so whatever a recipe sets must also show there. Keep ids unique, mark recipes that add rows of the other file `OneTable`, and give every kind an `Own` recipe. The smoke test runs every recipe by itself; add an expected result for a new one. Every recipe also needs a line in `GuidePictures.List.cs` (a small before and after, format at the top of that file; the smoke test checks it is there), and every `GuideGroup` an icon in `GuidePictures.IconData`. The picture must show what the recipe really does. It is hidden once the full question is shown, because the answers may then differ.
- Generated formulas name columns with `ExcelColumns.FormulaRef` (`$Qty`, `$[Order Date]`), never by letter when a header can do it, so they survive moved columns. `$[Header]` reaches lookups with its brackets on; `ExcelFile.FindColumn` resolves it. Read names in formula text with `ExpressionEngine.NameEnd`, not a private loop.
