# Office Work Assistant

A WPF desktop app for Windows 7 SP1 and later, built on .NET Framework 4.8. It has four modes: **Guided**, where you answer questions by clicking and the pipeline is built for you, **Builder**, where you chain steps (load Excel files, filter, compare, fill, find files, copy, move, delete) into a pipeline and save it, and **Run**, where someone else picks that saved pipeline, points it at this month's files and runs it, and **Scan**, which scans pages from a connected scanner into one PDF. Everything runs locally. Run preview never changes anything on disk, and file changes happen only when you click Run and save files and confirm.

## Modes

A switch at the top of the window moves between them: **Guided** to get a pipeline by answering questions, **Builder** to make pipelines, **Run** to run one, **Scan** to scan paper to a PDF. The app opens in Run mode, ready for the person who just needs this month's result.

### Guided mode

Guided mode builds a pipeline from answers, so you do not need to know the steps or write formulas. Choose your Excel files, click a ready-made option, and pick the columns it asks for. The result shows below as you go, worked out on your own data, and nothing is written until you run it.

Start from:

- **One Excel file.**
- **Several Excel files**, or **All Excel files in a folder**. Either do the same work on each file, which gives one result per file, or put all their rows into one table, with a column that names the file. Read the first sheet, a named one or every sheet. The preview shows all files together, and a file that lacks a column you use is named.
- **Two Excel files**, A and B, to fill one from the other, add rows or compare. Choose both at the start; the options with two files then come first. **Swap the two files** turns them around.

The menu has more than 250 ready-made options in topics. Pick a topic, or type in **Search**: it also knows other words for the same thing, such as vlookup, sumif, pivot or missing.

- **Compare two files**: in A but not in B, in B but not in A, in both, not in both, every row marked, changed values (with the difference, or above a limit), rows that did not change, and more
- **Fill from another file**: one or several columns, update or fill empty cells, yes / no, count, total, average, latest date, what is left after payments, bands, words inside a text
- **Add rows from another file**, **Keep or remove rows**, **Rows by date** (overdue, due soon, last month, ...), **Duplicates**, **Sort**, **Columns**, **Clean up**
- **Totals and groups**: totals, counts and averages for each value, per week, month, quarter or year, top 10, tables of rows by columns, repeated rows merged into one
- **Calculate**, **Work with dates**, **Work with text**: each adds or splits columns
- **Colours**, **Format** and **Charts**: how the result looks

Every option has a small picture of what it does, a few cells before and after: green stays or is new, struck out is removed, blue is what you choose, yellow is changed and purple comes from file B. The picture also shows in the list of your steps. Topics, steps and the choices at the start have an icon.

An option asks only for its columns and values. Columns that can be told from the data are filled in already, so check them; when unsure it leaves the question open. The other file and its matching columns are remembered for the next option. **All options...** shows every question with the choices made so far, and the last card or cards of each topic (**My own ...**) start from there.

You can add as many steps as you like, and change, reorder or remove them later. With every question shown, you can:

- keep or remove rows: the tests fit the column (its own values as ticks, more or less than for numbers, today / this month / the last 7 days for dates), all or any of them, or against another column
- sort, choose, reorder and rename columns
- clean up text, handle duplicates, split a column, join columns
- add a calculated column: math and percentages with rounding, dates, text, if / then / else, or your own formula
- fill columns from another file (or another sheet): any number of columns, new or already here, each with a value, total, average, smallest, largest, count or list of the matching rows, or a calculation with columns of both files. Each can depend on a condition on either file, fill only empty cells, and show a text when nothing matches. Rows without a match can be removed, and rows only the other file has can be added
- add rows from another file: all of them, or only the ones not here yet, with columns joined by name or as you choose
- totals per group: any number of sums, counts, averages, smallest and largest values for each value of a column or each week, month, quarter, year or weekday, with a column for each value of another one, the first few only, and a total row; or one row for each key, with a rule for every other column
- compare with another file: all differences in one list, marked as changed or only in one of the files, or just the changed, unchanged, missing, extra, common or repeated rows. Columns can have different names, small number differences can be ignored, and the difference can be shown

Rows of two files belong together when chosen columns are the same (ignoring case and spaces around them), the same apart from symbols, the same number, or one contains, starts with, or is at least or at most the other. Use several pairs (all, or any one of them), go row by row, or write a formula. A blank never matches. The page says how many rows have a match.

How the result looks, always done last:

- colour rows or cells: when conditions are true, cell by cell, a colour for each value, repeated values, or your own formula. With another file too: rows it does not have, has, or has several times, cells whose values differ, and conditions on its columns. A look can be a fill, text colour, bold and other fonts, border, alignment and number format
- format the sheet: header, stripes, borders, widths, number formats, frozen rows and columns, filter buttons, single columns
- add a column, bar, line or pie chart

Colours, formats and charts need a new file or a new sheet; the original sheet does not take them.

**Full editor...** opens the step's complete editor for anything the questions do not cover. When a change makes a later step impossible, for example because its column is gone, that step is marked on the left with the reason.

The result goes to a new file, a new sheet, or back into the original sheet. With one result per file it goes to a new file each (`result-January.xlsx`) or back into each original. On the last page you can run it at once, save it for Run mode (and tick what may be changed there each time), or open it in Builder. Saved pipelines are ordinary pipelines. Guided mode cannot reopen a saved pipeline yet: change it in Builder.

If the files change every time, start from a folder: Run mode then only asks for the folder, while a list of picked files is typed there. For file actions and PDFs, use Builder.

### Builder mode

This is the pipeline canvas and everything around it: steps, the Steps sidebar, saved pipelines, Run preview, Run and save files and the Formula guide. It works exactly as it always did; "## The pipeline window" below describes it.

### Run mode

Run mode is for the person who just runs a saved pipeline, not the person who builds it. The saved pipelines are cards on the left, each with its name, when it was last saved, and a plain-language headline such as "5 steps - 2 inputs - 1 output". **Up**, **Down** and **Delete** on a card put the list in your own order or move a pipeline to the Recycle Bin, whichever mode it was made in. Pick one and the form on the right shows only what you have to decide: the Excel file or folder each step reads, the output file each step writes and the destination folder of a Copy or Move, and one plain sentence per step saying what it does.

Every step has a **Show in Run panel** checkbox in Builder mode. Checked steps show a section in Run mode with any file choices and an **Edit step settings...** button, which opens the same editor used in Builder mode. All settings can be changed, including columns, formulas, matching rules, sorting, styles and headers. Apply to step uses the changes for this run; closing the editor without applying cancels them. Unchecked steps run with their saved settings and have no editable section. The checkbox defaults to unchecked for every step. A missing setting also defaults to unchecked; explicitly saved choices are preserved. Nothing in Run mode saves changes back to the pipeline. **Check** runs every step and changes nothing on disk; **Run** asks you to confirm replacements and file actions before doing the work, and **Open output folder** opens where the results went.

Run mode uses one tab per branch, named after its final step, just like the Builder sidebar. Each tab shows the steps leading to that result. Shared file choices stay synchronized across tabs. One Check button and one Run button below the tabs validate and run every branch together, regardless of which tab is selected.

## The pipeline window

- **Saved pipelines** (top left) lists the pipelines in `Documents\Office Work Assistant\Pipelines`, newest first. Click one to open it. The last saved pipeline opens when the app starts. New starts an empty pipeline. Duplicate copies the selected one. Delete moves it to the Recycle Bin. Import... copies a pipeline file from elsewhere into the list, and Folder opens the folder in Explorer.
- **The name box** at the top is the pipeline's name. Save (Ctrl+S) stores the pipeline under that name, with no file dialog. Changing the name and saving renames the saved pipeline. Saving under a name another pipeline already uses asks first. Switching pipelines or closing the app with unsaved changes offers to save them.
- **Add a step** (bottom left) lists every step in two groups, Excel and Files and folders. Each step has its own icon and a colour for its kind (data in/out, Excel work, style, files, steps that change files). Click a step to add it next to the selected step, linked to it. You can also drag a step onto the canvas to place it.
- **The canvas:**
  - Link steps by dragging from a step's right dot to another step's left dot. After you connect an input, a new socket appears for the next one. You can connect several Load file steps to one Filter & Sort or Format sheet step and set it up once for every workbook.
  - Steps that process workbooks separately show one numbered output socket per result. Connect each socket to the destination it needs. A socket can feed several branches. Adding the next step from the palette connects all those sockets to it.
  - Compare A/B, Append tables, and Merge PDF show one output socket. Existing links that carried several results continue to carry them and appear as several lines to the same input.
  - Compare A/B and Arrange PDF keep their A and B inputs. Connect one result on one side to reuse it with each result on the other side. When both sides have several results, they must have the same count and are paired in input order. Older saved Fill columns steps keep this pairing too.
  - Links that would make a loop are refused.
  - To remove a link or step, select it and press Delete.
- **Editing steps:** the Steps sidebar on the right shows every step's settings at once, one section per step in running order, with the earlier step's result already loaded. A pipeline that splits (one file feeding two branches) gets one tab per branch, so each branch's settings stay separate; a shared step appears in each tab. Selecting a step on the canvas jumps to its section; clicking a section selects its step. Changes apply by themselves a moment after you edit (there is no Apply button); a step that cannot apply yet shows why in its section. Steps are named automatically (Filter / Sort 1, 2, ...). Double-click a Load file or Save file step to browse for its file.
- **Run preview** (F5) runs the selected step and the steps it needs, or every step when none is selected, and shows the result below the canvas. Use the result picker to inspect each workbook in a batch. Step editors show the first input and share the settings across the batch. A step that worked turns green. A step that failed turns red and shows why.
- **Run and save files** reads every file again and runs every step without changing anything. It then lists the Excel and text / JSON files it will replace and how many items each Change files step will copy, move, delete or merge, and asks you to confirm. Only then does it carry out those steps in order and write the Save files. This is the flow Run mode gives the person who is not building the pipeline, without the canvas.
- **Formula guide** opens the formula lessons and tester. Back returns to the canvas.
- **Column references:** steps remember columns by header name, not by position, so a step keeps working when an earlier step adds, removes or reorders columns. If a column it needs disappears, the step fails and names the missing column. Formulas such as `$A` still mean "first column", so prefer header names such as `$Qty` in pipelines.

## Excel steps

### Load file / Save file
Load file reads one sheet of an `.xlsx` or `.xlsm` file, even when it is open in Excel. Save file writes a new `.xlsx` file, adds a new sheet to a workbook, or updates the original sheet in place. It writes only on Run and save files.

**Update the original sheet (changed cells only)** writes each changed value back into the cell its row and column came from, in the file and sheet the Load file step read. Nothing else in the workbook changes: other cells, styles, column widths, merged cells, formulas, other sheets, names and macros (`.xlsm` too) stay as they are. Formula cells are never overwritten; the plan lists them as **Kept formula**. A column the sheet does not have (for example a new Fill columns target) is added after the sheet's last used column, with its header in the header row. Columns removed in the pipeline and rows filtered out are left untouched in the sheet. Rows keep their sheet row through Filter & Sort, Clean text, Remove duplicates, Fill columns, Split / Combine columns, Arrange columns, Edit headers, Highlight, Format sheet and Append; rows a step builds from scratch have no sheet row and are listed as **No origin**. Run preview shows the plan (cell, old value, new value, status) without writing. Run and save files confirms how many cells change in each sheet. It writes through a temporary copy, and stops with a message if the workbook is open in Excel. Excel recalculates the workbook's formulas the next time it opens the file.

For multiple workbooks, connect each Load file to the same processing step, then connect its output to Save file. You can also connect the Load file steps directly to Save file. With one result, the Save step uses the chosen filename. With several results, `result.xlsx` becomes `result-January.xlsx`, `result-February.xlsx`, and so on. Repeated source names get a numeric suffix. New sheet mode uses the same naming rule and adds the configured sheet in each destination workbook. Save text / JSON and Save PDF also add the source name when their input wire carries several results. Run mode's **Check** lists the actual output paths.

**Header row** in Load file is the sheet row that holds the headers: 1 by default. Rows above it are skipped and data starts on the row below. Enter 0 for a sheet without headers: every column is then named by its Excel letter (`A`, `B`, `C`...) and the first row is data. With **Name blank header cells by column letter** (on by default), a blank header cell is named by its letter too, for example a blank `D3` gives column `D`. Columns always start at column A, so a column's name and its letter match the sheet. These names exist only inside the pipeline: Save file writes them as blank header cells, and a table with no header row at all is saved without one. A real header wins over a letter name with the same text. Pipelines saved with the old **No header row** option open with header row 0, and old `Column3`-style names still find the third column.

### Load folder
Load folder reads many similar Excel files with one set of options: the same sheet (the first, a sheet by name, or every sheet), the same header row and blank-header naming as Load file. It reads every file in a folder that matches the file names (`*.xlsx;*.xlsm` by default, optionally with subfolders), or, when you connect a List folder or Find files step, the files in its path column. Excel's `~$` lock files are skipped. A file that cannot be read, or lacks the sheet, stops the step and is named; tick **Skip files that cannot be read** to leave such files out. The editor lists the first files it finds with their row counts.

The result is either:
- **One table with the rows of every file**, columns matched by header (ignoring case and spaces). A column only some files have is blank for the rest, or tick **Keep only columns every file has**. The **File** column (rename or clear it) holds the file each row came from. Rows keep their sheet row, so Save file can still update the original files in place.
- **One result per file**, each named after its file (`Sales - Sheet2` when reading every sheet; a repeated name becomes `Sales (2)`). After a Run preview the step shows one output per file, labelled with its name, under a first output **All**:
  - **All** carries every file. A step linked to it runs once per file with the same settings, Save file writes `result-Beirut.xlsx`, `result-Tripoli.xlsx`, and so on, and Append tables stacks them into one table.
  - A file's own output carries only that file, so it can go through its own steps and be saved under its own name.

  The outputs follow the files each preview finds (up to 50 files get their own output; All always has every file). When a file is gone, an output that still has a link stays, and running it says the file is missing, so a link is never dropped silently. A step added straight after Load folder links to All.

In Run mode, a Load folder step without a connected file list asks for its folder.

### Filter & Sort
- Conditions work on a column (pick a column, an operator and a value) or as a free formula such as `$A > 10 && $B == "OK"`. The column operators are `==`, `!=`, `>`, `>=`, `<`, `<=`, contains, starts with, ends with, is empty and is not empty.
- Rows can match all conditions or any one of them.
- Unchecked columns are dropped from the result.
- Add any number of sort keys, each ascending or descending, and move them up or down to set priority. Ties keep the original row order.

### Add columns
Keep all source columns, or tick only the ones you want, and add extra columns. An extra column can be a fixed value (`5` is a number and `$Today` a date, as if typed into Excel; `007` stays text), a copy of a column, combined text (`$A $B`), math (`$A * $B`, `ADDDAYS($Today, 7)`) or a condition (`IF($A > 10, "Big", "Small")`). **Add column** opens a window for one column; the step lists each added column with **Edit** and **Remove**.
### Compare A/B
Two inputs, A and B.
- Match rules compare a formula on A with a formula on B, using `==`, `!=`, `>`, `>=`, `<` or `<=`. A column can be split on a separator, and its parts compared as `$1`, `$2` and so on. **Add** opens a window for one rule; the step lists each rule with **Edit** and **Remove**.
- The result is the rows only in A, the rows only in B, or the rows common to both. When both sides have a column with the same name, the result keeps both, with `_A` and `_B` suffixes.

### Fill columns
Connect the sheet you want to fill and choose **Add fill rule**. Select an existing column or type a new header. Under **Rows to fill**, choose **Every row**, **Only empty cells in this column**, or **Rows that meet a condition**. For example, set `Status` to `"In stock"` when `$Qty > 0`. Rules run in order. The first qualifying rule for a cell supplies its value. To write the filled values straight into the original sheet instead of a new file, connect Fill columns to a Save file step set to **Update the original sheet**.

Choose the input to fill under **Output sheet**. Use the input numbers shown in the editor to reference any connected sheet. An optional **Match formula**, such as `$1_ID == $2_ID && $2_Region == $3_Region`, takes the first combination of rows that satisfies the formula for each output row. If no combination qualifies, the output row keeps its values. Inputs left out of the formula use the same data row number as the output sheet. With a blank formula, all inputs use row order.

Fill rules can use those values, for example `$1_Qty * $2_Price * $3_Rate`. Unqualified columns such as `$Qty` read the selected output row first.

**Match builder...** (next to the match formula) opens a window that shows every connected sheet as a box of columns, with a sample value each: the sheet being filled on the left, the lookup sheets on the right. Drag from a column to a column of another sheet to link them (or click one, then the other). Each link is one test: pick `=`, `≠`, `<`, `>`, `≤`, `≥`, *contains* or *starts with*, and tick *ignore extra spaces* to compare trimmed values. Links in the same group must all match; **Add OR group** starts an alternative group, drawn in its own colour, and a row matches when every link of any one group matches. The window shows the formula it builds, how many rows match, and a few example pairs; **OK** puts the formula in the match formula box. Opening it again reads the formula back as links. A formula typed by hand that is not just links (for example `UPPER($1_ID) == $2_Code`) is kept as it is unless you add a link. One group of `=` links uses the fast lookup; OR groups check every row. Highlight has the same builder.

**When several rows match**, the first one is used; tick **use the last one** to take the last instead. Rules can also look at every matching row:
- `$MatchCount2`: how many rows of input 2 matched (`$MatchCount` counts every matching combination)
- `$Sum2_Qty`, `$Avg2_Qty`, `$Min2_Qty`, `$Max2_Qty`: total, average, smallest and largest of a column over those rows (text is skipped)
- `$Join2_Name`: their values joined with commas

For example, set `Total` to `$Sum2_Qty`, or fill only when `$MatchCount2 == 1`. **Also run the fill rules on rows with no match** fills those rows too, with the other sheets reading blank and `$Matched` false. **Use another sheet** in the rule window fills in these conditions and values from a list.

Below the rules, the editor shows how matching went on the current data, for example *812 of 900 rows matched; 14 matched more than one row (first used). 790 cells filled.*

Match formulas made of `==` tests joined with `&&` (such as `$1_ID == $2_Code` or `TRIM($1_ID) == TRIM($2_Code) && $1_Region == $2_Region`) use a lookup index, so large sheets match in a fraction of a second. The index only narrows down candidate rows; each one is still checked with the full formula, so the result is the same as checking every row. Formulas with `||` still work, but check every row.

Older saved steps that match with match keys are turned into the equivalent match formula when the pipeline opens, when it gives exactly the same result: one sheet to fill and one lookup table. Others (keys on several lookup tables, or several sheets filled one by one) keep their keys and run as before.

## Tidy and reshape steps

- **Clean text** applies every option you tick to the text cells of the ticked columns, or of every column when none is ticked. The options are:
  - trim spaces and turn runs of spaces into one
  - turn line breaks into spaces
  - remove hidden characters (non-breaking spaces, zero-width marks, control codes)
  - change case: upper, lower, Proper or Sentence
  - turn text such as `1,234.50` into a number
  - leave a cell empty when nothing is left

  Numbers and dates are not touched.
- **Split column** cuts one column into several, placed right after it. It can split:
  - on a delimiter (`\t` is a tab)
  - by fixed widths, such as `3,5,2`
  - by a regular expression: without `( )` groups it cuts wherever the pattern matches; with groups, each group is one part, for example `(\w+)@(.+)`

  Max parts makes the last part keep the rest. You can name the new columns, and keep or drop the original.
- **Combine columns** joins the picked columns, in the order you list them, with a separator. It can skip empty values so no separator is doubled. With Remove the joined columns ticked, the result takes the place of the leftmost one; otherwise it goes after the rightmost.
- **Remove duplicates** compares rows on the ticked columns, or on whole rows when none is ticked. Or choose a formula: rows are duplicates when the formula gives the same result, for example `LEFT($Code, 5)` or `LOWER(TRIM($Name)) & "|" & $City`. It can ignore case and spaces at the start and end. It keeps one of:
  - the first of each
  - the last of each
  - only rows that appear once
  - only rows that repeat, for review

  An optional count column says how many rows shared the key. Kept rows stay in their original order.
- **Group rows** turns the rows that share a key into one row. Rows belong together when the ticked key columns match, or when a key formula gives the same result (for example `TRIM($CustomerID)`); case and spaces at the ends can be ignored. Key columns keep their value. Every other column follows the rule picked for all columns (first non-blank by default) or its own rule:
  - first, last, first non-blank or last non-blank value
  - sum, count, count distinct, average, smallest or largest
  - join all values or the distinct ones, with a separator
  - the value from the row where a formula is largest or smallest, for example the latest `$Date`
  - a formula on the grouped row, where `$Qty` is the grouped Qty: `$Qty * $Price`, `$Total / $Rows`
  - leave the column out

  **Add a formula column** adds a new column worked out the same way; formula columns run in order, so one can use another. A row count column (`Rows`) and a conflicts column, listing the columns that kept one value while the grouped rows had different ones, are optional. Groups keep the order of their first row.
- **Arrange columns** lists every column in output order. Click a column's name to select it and use Up and Down to reorder; tick its box to keep it, and type a new name to rename it. Columns an earlier step adds later can be kept at the end or dropped.
- **Edit headers** adds, edits or clears individual header names without removing their data. Choose Text, Formula or Clear for each column; Keep leaves the all-headers formula's result unchanged. An optional formula changes all existing headers first, then individual edits override it. Add blank column appends a new column with empty data cells. Formulas use the shared formula engine: `$Value` / `$Header` is the original header, `$Column` is its Excel letter, `$Index` is its number (starting at 1), and `$A` / `$Name` reads another original header. For example, `upper(trim($Value))` cleans all names, `"Field_" + $Column` generates names, and `if(isblank($Value), "Field_" + $Column, $Value)` fills only missing headers. Clear removes the name, keeping the column. Header settings stay in Builder mode.
- **Append tables** stacks the rows of every linked step, in link order: input 1 first. Columns match by header (the 2nd `Qty` of one table with the 2nd `Qty` of another) or by position. Every column is kept, or only those all tables have. An optional source column holds each row's input step title, so rename the Load steps to label the rows, for example `January`. Deleting a link renumbers the remaining inputs.

## Summaries and charts

- **Summarize** works out totals per group, like a pivot table. Pick a column, or a formula such as `FORMAT($Date, "yyyy-MM")` for months, to make one row per value, or none for one row for the whole table. Add values: sum, count, count rows, count distinct, average, smallest, largest of a column, each with an optional header. **Split into columns by** a second column gives one column per value of it (`2025`, `2026`...), like a pivot table's columns. Rows can be sorted by group or by the first value (with a split, the row total), cut to the first N, and closed by a **Total** row worked out over every row. **Profile every column** instead lists, per input column, how many cells are filled and blank, how many distinct values, how many numbers with their sum, average, smallest and largest, and the most common value.
- **Chart** adds a column, bar, line or pie chart that Save file draws as a real Excel chart, reading the cells it saves. Pick the labels along the axis (or the pie slices) and one or more number columns, one series each (a pie uses the first). Options: title, legend, values on the chart, stacked series, axis titles, size, and **Leave out the last row** for a Total row. The chart goes on the data's sheet to the right of the table, or on a sheet of its own (named `<sheet> chart` unless you name it). Chain Chart steps for several charts; they stack below each other. Chart is a style step: put it, with Highlight and Format sheet, right before Save file. Save file draws charts in **New file** and **New sheet** mode; **Update the original sheet** refuses a table with a chart, and a chart sheet whose name the workbook already has is refused before anything is written.

Example, many similar branch files with repeated customers: Load folder (one table, File column) -> Clean text (trim the ID) -> Group rows (key `ID`; Qty: sum; Price and Name: from the row with the largest `$Date`; File: join distinct; new column Total = `$Qty * $Price`; conflicts column) -> Save file. For a report: ... -> Summarize (by Region, split by Year, Total row) -> Chart (column, leave out the last row) -> Chart (pie, own sheet) -> Save file.

## Style steps

These steps decide how the Save file step writes the sheet. The data itself does not change. The result grid shows the colours. **Put them right before Save:** any other step after them drops the styling, because it can move or remove rows. Highlight and Format sheet can follow each other in either order; Highlight colours stay on top.

    - **Highlight** colours cells or rows that match a condition. Each rule has a formula, what to style, and a look. **Add rule** opens a window for one rule; the step lists each rule with **Edit**, **Up**, **Down** and **Remove**. What to style is one of:
  - the whole row
  - the picked columns in matching rows
  - each picked cell tested on its own, with `$Value` as that cell

  Examples:
  - `$Status == "Late"`: whole row light red
  - `$Value < 0` on Amount and Balance: red bold text
  - `$Due < $Today`: Due column yellow

  The look can set a fill colour, text colour, bold, italic, underline, strikethrough, border, alignment, wrap and number format. Colours are a name from the list or `#RRGGBB`. Later rules paint over earlier ones, unless a rule is set to stop. Build a condition fills in the formula from a column, an operator and a value.

  Like Fill columns, Highlight can take several sheets: each link adds a numbered input. **Sheet to style** picks the one that gets the colours; the others are lookups. An optional **match formula** such as `$1_ID == $2_ID` picks, for each styled row, the first rows of the other sheets that make it true; left blank, rows pair by position. Conditions read the styled row as `$Status` and any input's matched row as `$2_Status` or `$2_C` (blank when nothing matched), and `$Matched` is TRUE when the rows were found. For example, `!$Matched` styles rows missing from the other sheet, and `$Qty != $2_Qty` styles quantities that differ. **Each input on its own** styles every connected sheet separately with the same rules, as older pipelines did.

  Highlight uses the same matching as Fill columns: **use the last one** when several rows match, the lookup index for `==` formulas, and `$MatchCount2`, `$Sum2_Qty`, `$Avg2_Qty`, `$Min2_Qty`, `$Max2_Qty` and `$Join2_Name` over every matching row (for example `$MatchCount2 > 1` styles rows found more than once). **Common checks against other sheets** in the rule window adds *missing from input 2*, *found more than once on input 2* and *differs from input 2* in one click. Unlike Fill columns, Highlight checks its rules on every row, matched or not.

  Under the rules, the editor shows what the rules style, how matching went, and any rule that could not be checked on some rows, for example *Rule 2 could not be checked on 37 rows: DATE needs (year, month, day) numbers.* Those rows are left unstyled.
- **Format sheet** has five sections. Each offers fill and text colours, bold, text wrap, borders, horizontal and vertical alignment, and Excel number formats.
  - **Sheet** applies to the header and the data range. Sheet borders can cover the entire range or only cells with values. This section also controls frozen panes and automatic column widths.
  - **Header row** controls filter buttons and header styling. The default header is bold on light blue with thin borders.
  - **Data rows** styles the rows below the header and can shade every second row.
  - **Column defaults** sets a common width and style for all data columns.
  - **Individual columns** lets you choose any input column and give it its own width and cell style.

  Settings you leave blank or unchanged inherit the broader style. For data cells, the sheet style comes first, followed by data rows, column defaults, row banding, and individual columns. Highlight rules apply on top.

Example: Load file -> Clean text -> Remove duplicates -> Highlight (`$Qty == 0` row light red) -> Format sheet -> Save file.

## File steps

These steps link Excel data to files and folders on disk. Each step's result is a normal table, so you can filter, compare and save it like any other step.

- **List / set / map** builds keys from the step before it with a key formula, such as `$Code` or `TRIM($A)`:
  - A list keeps every row.
  - A set keeps unique keys.
  - A map keeps unique keys, each with the value from a value formula.

  You can also choose Stored values and type the keys in, or click Capture from input to freeze what the input gives today. Stored values are kept in the pipeline, and the step then needs no input.
- **List folder** lists the files, the folders, or both in a folder, with or without its subfolders. A file filter (for example `$Ext == ".pdf"`) and a separate folder filter (for example `STARTSWITH($Name, "20")`) narrow the list. The folder filter only decides which folders are listed: files inside a folder that is not listed are still searched.
- **Find files** searches a folder for the items that match each key of the step before it. An item can match when its name equals the key, when its name without extension equals the key, or when its name contains, starts with or ends with the key. Formula mode uses one formula for files and another for folders, for example `$1 == $Key && $Ext == ".pdf"` for files and `$Name == $Key` for folders. Keep keys with no match adds a row with `Found = FALSE` for each key that matched nothing. When a folder matches, the items inside it are skipped, so the folder is handled as a whole. A formula with an `==` test between a key value and an item value (such as `$Key == $Stem`, joined with `&&` to other tests) looks items up instead of trying every item for every key, so large folders stay fast; the result is the same.
- **Save text / JSON** writes one column, or a list / set / map, to a UTF-8 text or JSON file. It never changes the table it reads.
  - **Text column**: one row per line, in row order, with no header. Choose any column, such as `Key`. Line breaks inside a value are kept.
  - **Text map**: one `key` + tab + `value` line per row, in row order. Choose the key column (usually `Key`) and the value column.
  - **JSON array (list / set)**: a JSON array, `["one", "two"]`. Row order is kept and duplicate values stay, so a set is just the unique list the List / set / map step already made. Numbers, booleans and blank cells stay typed (`null`).
  - **JSON object (map)**: a JSON object, `{"one": "First item"}`. Keys are case-sensitive; duplicate or blank keys stop the step, so use List / set / map (a map) first.

  The output file defaults to `.txt` for the two text formats and `.json` for the two JSON formats. Any explicit extension is kept, and changing the extension does not change the format. Type a full path, or use **Choose output file...**; double-clicking the step also opens the picker. The folder must already exist. Preview shows the plan with `Path`, `Format`, `Rows`, `Content` and `Status` (Ready / Overwrite) and never writes. Existing files are replaced only on Run and save files, after the usual confirmation, and a failed write never truncates the old file. Two save steps (of any kind) may not write the same file in one pipeline.

  Examples:
  - List / set / map (a set) -> Save text / JSON (JSON array) -> `["A100", "B200"]`.
  - List / set / map (a map: key `$Code`, value `$Name`) -> Save text / JSON (JSON object) -> `{"A100": "First item"}`.

## PDF steps

- **Load PDF** opens a PDF chosen in the sidebar. To process several files, connect a table with full PDF paths, such as **List folder** filtered to PDF files. Choose the path column if its header is not Path. Preview shows each page's source, number, size and rotation.
- **Arrange PDF pages** uses an ordered list of pages from input A. Use a list like `1-2, 5, 3-4, 5@90` to reorder, duplicate and rotate pages. Omit a page to remove it. Use `all`, `last`, `odd`, `even`, descending ranges such as `last-1`, or `blank` for an A4 page. To insert from a second PDF, connect it to B and use `1-2, B:1, 3-last`.
- **Merge PDFs** takes PDFs in numbered port order. Connect separate Load PDF steps or a Load PDF step that reads a list of files. Interleave alternates pages from exactly two documents and can reverse the second document first.
- **Split PDF** divides each input PDF into one page per file by default. Enter a different page count or groups separated by semicolons, such as `1-3; 4-last`. Connect Save PDF to write the parts.
- **Save PDF** takes a full output file path. If the step receives multiple documents, `result.pdf` becomes `result-001.pdf`, `result-002.pdf`, and so on. Preview lists every file and page count. The pipeline confirms replacements before writing and requires a different path from any source PDF.

These steps copy PDF pages and their visible content. Encrypted PDFs are unsupported. Bookmarks, forms and other document-level features may be lost, and signatures do not carry over to the new PDF. PDF steps use the managed PDFsharp-WPF 6.2.4 Framework build. The app can run them offline without a separate PDF viewer, native renderer or OCR models.

## Change files steps

These steps change the disk. Run preview and their editors only show the plan, with a Status for each row: Ready, Overwrite, Exists - skip, Missing, Duplicate, and so on. The changes happen only on Run and save files. A Save file step after one of these steps saves the real outcome: Copied, Moved, Recycled, Merged or Failed: ...

- **File action** copies, moves or deletes the paths in one column of the step before it (`Path` by default).
  - Copy and Move take a destination folder and an option to keep the folder structure. Files and folders each have their own optional subfolder formula (for example `$Key`) and new-name formula. A file keeps its extension.
  - When the target exists, the step can skip it, overwrite it, or rename to `name (2).ext`.
  - Delete sends items to the Recycle Bin unless Delete permanently is ticked.
- **Merge folders** finds subfolders of a folder that belong together and moves everything from the others into one of them. A condition such as `$A1 == $B1` looks matching folders up instead of testing every pair.
  - A match formula compares two folder names. `$A` and `$B` are the names, and `$A1` and `$B2` are their parts after a split. `$A1 == $B1` groups folders that share their first part.
  - A keep rule picks the folder that stays: first or last by name, shortest or longest name, or newest or oldest change.
  - Name clashes are renamed to `name (2).ext`.
  - A merged-away folder is deleted only once it is empty.

All file formulas can use `$Name $Stem $Ext $Path $Folder $FolderName $Relative $IsFolder $Size $Modified $1 $2`, plus `$Key` and `$Value`. File action can also use any column of its input row.

Example: Load file -> List / set / map (a set of `$Code`) -> Find files (name without extension = key) -> File action (copy to `D:\Out`, subfolder `$Key`) -> Save file (report).

To find files that are not in the Excel list, link List folder to Compare A/B as A, with the Excel list as B, and keep the rows only in A. Then send the result to a File action.

## Formulas
Every step shares one formula language.

Columns are `$A`, `$B`, `$C`, the first, second and third column of the sheet. Split values add `$1`, `$2` for the parts. A header works too: `$Qty`, or in brackets when it has spaces or symbols: `$[Order Date]`, and `$2_[Order Date]` for another input. A bracketed name is always a header, never a column letter or a built-in name, so it keeps working when columns move.

Operators: `+ - * / ^`, `&` to glue text together, `== != > >= < <=`, `&& || !`, and `IF(condition, then, else)`.

Functions: `TODAY()`, `NOW()`, `DATE()`, `YEAR()`, `MONTH()`, `DAY()`, `WEEKDAY()`, `ADDDAYS()`, `ADDWEEKS()`, `ADDMONTHS()`, `ADDYEARS()`, `STARTOFWEEK()`, `ENDOFWEEK()`, `STARTOFMONTH()`, `ENDOFMONTH()`, `FORMAT(date, fmt)`, `ROUND(number, digits)`, `TRIM()`, `REMOVEDIGITS()`, `CLEARSYMBOLS()`, `FIRSTWORD()`, `LASTWORD()`, `CONTAINS()`, `STARTSWITH()`, `ENDSWITH()`, `UPPER()`, `LOWER()`, `PROPER()`, `LEN()`, `LEFT(text, n)`, `RIGHT(text, n)`, `MID(text, start, n)`, `SUBSTITUTE(text, old, new)`, `ISBLANK()`.

Date variables: `$Today`, `$Yesterday`, `$Tomorrow`, `$WeekAgo`, `$WeekLater`, `$MonthAgo`, `$MonthLater`, `$StartOfWeek`, `$EndOfWeek`, `$StartOfMonth`, `$EndOfMonth`, `$StartOfYear`, `$EndOfYear`, `$CurrentYear`, `$CurrentMonth`, `$CurrentDay`, `$Now`, plus the start and end of next and previous week and month.

### Scan mode

Scan mode drives a scanner through Windows Image Acquisition (WIA), which is part of Windows 7 and later, so any scanner or multifunction printer whose Windows driver supports WIA works without extra software. Pick the scanner (Refresh looks again) and where the paper comes from: the flatbed glass, one page per scan, or the document feeder, every page in the tray. Settings are color, grayscale or black and white, the resolution (100 to 600 DPI), the page size (A4 by default; also whole scanner area, Letter, Legal, A5), brightness and contrast. The scanner may refuse a setting it does not support; the status line then says what it used instead. The choices are remembered in `Documents\Office Work Assistant\scan-settings.xml`.

Each **Scan** adds its pages after the ones already scanned. **Start automatic scanning** scans, waits the chosen number of seconds, scans again, and so on until you press Stop or the scanner reports an error. While it runs, a dashed tile after the last page shows the next page: a ring counts down the seconds with the number in the middle, then it says Scanning while the scanner works. Click the tile to scan right away instead of waiting. Scanned pages show as previews in the pages area. Double-click a page, press Enter, or use the full-size button on it to open it in a window where you can zoom (Fit, 100 %, + / -, Ctrl+wheel), go to the previous or next page (arrow keys, or the wheel when fitted), turn it or delete it. Pointing at a page shows three buttons on it: full size, turn right, and delete. Drag pages (one, or several selected with Ctrl or Shift) to reorder them; a blue line shows where they will land. Right-click for View full size, Turn right / left, Move to start / earlier / later / to end, Delete and Select all. The toolbar above the pages and the keys Delete, Ctrl+Left / Right and Ctrl+Home / End do the same. **Undo delete** in the status bar puts the last deleted pages back. **Add image file...** adds pictures or multi-page TIFFs as pages. **Add PDF...** splits each PDF into its pages and adds every page as an item, so you can reorder, turn, remove or mix them with scans. Instead of the buttons you can drag pictures, PDFs, or folders of them from Explorer and drop them anywhere on the Scan page: a dashed frame shows while you drag. Dropped onto the pages, they go where the blue line shows; dropped anywhere else, they go after the last page. A folder adds the pictures and PDFs directly in it, in name order. A bar above the pages shows which PDF is being read and how far it has got (page 3 of 12), and pages appear one by one as they are ready. Every page shows a real preview, drawn by PDFium (`x86\pdfium.dll` / `x64\pdfium.dll`, from the 2018 PdfiumViewer native packages, which run on Windows 7 and need no C runtime); if PDFium is missing or cannot draw a page, that page shows a stand-in with its page number. Save PDF copies PDF pages unchanged (text stays text), with any turn applied. Protected PDFs cannot be split. **Clear all** starts over. **Save PDF...** writes every page, in order, into one PDF, each page at the paper size it was scanned at; the pages stay until Clear all, so you can save again. Until then the pages wait as images in a temporary folder that is deleted when the app closes; closing with unsaved pages asks first.

Each step editor has a Variables button that lists every variable with the value it has right now.

## Requirements

- Windows 7 SP1 or later
- .NET Framework 4.8 runtime. No SDK is needed to run the app.
- Text is saved as text: a code such as `007`, or `2026-01`, is never turned into a number or a date. To turn numbers stored as text into numbers, use **Clean text**.
- Excel support covers `.xlsx` only, for both reading and writing. A `.xls` file renamed to `.xlsx` will not open.

## Build and run

Use Visual Studio or Framework MSBuild. No modern .NET SDK is required.

Restore packages with the standalone NuGet CLI (`nuget restore OfficeWorkAssistant.sln`) or Visual Studio first.

```
%WINDIR%\Microsoft.NET\Framework\v4.0.30319\MSBuild.exe OfficeWorkAssistant.csproj /p:Configuration=Release /v:minimal
bin\Release\OfficeWorkAssistant.exe
```

Close a running instance before rebuilding, otherwise MSBuild cannot overwrite the exe.

The Save text / JSON smoke checks can be run after building Release.

```
powershell -NoProfile -File Tests\RunSaveTextTests.ps1
```

They cover text and JSON content (including Arabic, quotes, line breaks and typed values), list/set/map results, `.txt` / `.json` defaults and custom extensions, column remapping, pipeline XML and dispatch, preview writing nothing, collision checks between save steps, and that a failed save leaves the old file untouched.

The Highlight smoke checks can be run after building Release.

```
powershell -NoProfile -File Tests\RunHighlightTests.ps1
```

They cover single-sheet rules, the sheet to style, match formulas across sheets, `$2_Name` / `$2_C` and `$Matched` in conditions, rows paired by position, errors for a missing input or column, and the pipeline run with one result (or one per sheet in "each input on its own" mode).

The matching smoke checks (shared by Fill columns and Highlight) can be run after building Release.

```
powershell -NoProfile -File Tests\RunMatchTests.ps1
```

They check that the lookup index finds exactly the rows a full check finds (numbers, numeric text, dates, case, blanks; first and last match; two and three sheets), `$MatchCount2` and the totals, Fill and Highlight summaries and failure counts, 20,000 × 20,000 rows in well under ten seconds, and that older Fill match keys converted to a match formula give the same table as before.

The Load folder, Group rows, Summarize and Chart smoke checks can be run after building Release.

```
powershell -NoProfile -File Tests\RunAnalysisTests.ps1
```

They cover reading a folder (patterns, lock files, extra columns, common columns, every sheet, a file list input, broken files and missing sheets), stacked and per-file results reaching Save, grouping with every kind of rule and formula columns, summaries with splits, sorting, top N, totals and column profiles, charts written into new files and new sheets (validated against the Open XML schema), chart sheet name checks, Update mode refusing charts, and settings surviving the pipeline XML.

The Guided mode smoke checks can be run after building Release.

```
powershell -NoProfile -File Tests\RunGuideTests.ps1
```

They cover `$[Header]` names and `ROUND`, every condition and calculation Guided mode can make, a full set of answers saved, loaded and run on a file with moved columns, updating the original sheet, several files handled one by one or together, every ready-made option on sample data (one file and one result per file), search, every lookup and comparison, which cells every highlight rule colours, and clicking through the page. `-Pictures <folder>` also saves pictures of the page.

The Run mode smoke checks can be run after building Release.

```
powershell -NoProfile -File Tests\RunRunnerTests.ps1
```

They cover the choices Run mode asks for (which file or folder each step needs, the sheet list of the chosen workbook, the output extension, what is still missing), the plain-language summary and headline, a dry run and a real run with the user's own choices, that the pipeline file is never written by a run, what Check reports for each output and file action, the wording of a failure, and the folders offered after a run.

Run the PDF checks after building Release. On 64-bit Windows, run both process architectures.

```
powershell -NoProfile -File Tests\RunPdfTests.ps1 -Platform x86
powershell -NoProfile -File Tests\RunPdfTests.ps1 -Platform x64
```

## Project layout

```
Views/             MainWindow: the Builder / Run / Scan switch over a Frame that shows the page of that mode.
Features/Pipeline/ The main page (Builder mode): canvas, saved pipelines, running. Also Run mode: RunnerPage.xaml (the page the user sees) and RunnerWork.cs (its logic).
Features/Scan/     Scan mode: ScanPage.xaml (the page) and ScanWork.cs (WIA scanning, settings, splitting a loaded PDF into pages, writing the PDF), Pdfium.cs (drawing PDF page previews). Not a pipeline step.
Features/<Name>/   One step per folder: <Name>Page.xaml (the step editor, a UserControl shown in the Step panel) plus <Name>Work.cs (logic, no WPF).
Excel/             Shared .xlsx reading and writing, cell styles (SheetStyle) and the style picker, column letters, RowMatcher (row matching across sheets for Fill columns and Highlight), Aggregate (sum, count, join... for Group rows and Summarize) and SheetChart (the charts Save draws).
Expressions/       Shared formula engine and the Variables help window.
```

Each step keeps its logic in its `Work` class so the editor stays thin. Steps do not reference each other; only the pipeline references them. See `AGENTS.md` for the rules on adding a new step.

Match rules in Compare, Fill columns and Filter & Sort support **AND (all rules)** and **OR (any rule)**. Existing pipelines keep AND unless changed. In Compare, OR with only `==` rules looks matching rows up instead of testing every pair of rows; other OR rules still check every pair. Fill columns steps that still use match keys take the first matching A row in either mode; fill and highlight actions retain their order.

In Builder, enable **Allow editing match rules in Run mode** separately on each step that has matching conditions. It starts off. Run mode then shows that step's match rules, filters or conditions, including its AND/OR choice where applicable. Each rule editor has a **Variables...** button with help for that rule's variables, examples and the shared formula functions. Other step settings remain fixed, and rule edits apply only to the loaded run; the saved pipeline is never overwritten.
