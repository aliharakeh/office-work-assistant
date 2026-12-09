using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using OfficeWorkAssistant.Excel;
using Forms = System.Windows.Forms;

namespace OfficeWorkAssistant.Features.LoadFolder
{
    public partial class LoadFolderPage : UserControl
    {
        // Files the editor opens to show what it finds; the step itself reads them all.
        // Few: opening a workbook reads all of it, and the preview runs again after every edit.
        const int PreviewFiles = 10;

        readonly DataTable _input;
        readonly Action<LoadFolderSettings> _use;
        // The outputs the canvas draws; the pipeline updates them after a run.
        readonly List<string> _files;

        // input: an optional table of file paths (Find files, List folder...); null reads a folder.
        public LoadFolderPage(DataTable input, string label, LoadFolderSettings settings, Action<LoadFolderSettings> use)
        {
            InitializeComponent();
            _input = input;
            _use = use;
            var s = settings ?? new LoadFolderSettings();
            _files = new List<string>(s.Files ?? new List<string>());

            if (input != null)
            {
                InputInfo.Text = label + " - " + input.Rows.Count.ToString("N0", CultureInfo.InvariantCulture) + " rows of file paths";
                FolderPanel.Visibility = Visibility.Collapsed;
                PathPanel.Visibility = Visibility.Visible;
                PathColumnBox.ItemsSource = ExcelColumns.Labels(input);
                int at = ExcelColumns.IndexOf(input, s.PathColumn);
                if (at < 0)
                    at = ExcelColumns.IndexOf(input, "Path");
                PathColumnBox.SelectedIndex = at;
            }
            else
                InputInfo.Text = "Reads every Excel file in a folder. Connect Find files or List folder instead to read the files they list.";

            FolderBox.Text = s.Folder ?? "";
            PatternBox.Text = s.Pattern ?? "";
            SubfoldersBox.IsChecked = s.IncludeSubfolders;
            SheetBox.Text = s.Sheet ?? "";
            FirstSheetBox.IsChecked = s.Sheets == LoadFolderSheets.First;
            NamedSheetBox.IsChecked = s.Sheets == LoadFolderSheets.Named;
            AllSheetsBox.IsChecked = s.Sheets == LoadFolderSheets.All;
            HeaderRowBox.Text = s.HeaderRow.ToString(CultureInfo.InvariantCulture);
            NameBlankBox.IsChecked = s.NameBlankHeaders;
            SkipFailedBox.IsChecked = s.SkipFailed;
            StackedBox.IsChecked = s.Output == LoadFolderOutput.Stacked;
            PerFileBox.IsChecked = s.Output == LoadFolderOutput.PerFile;
            SourceBox.Text = s.SourceHeader ?? "";
            CommonOnlyBox.IsChecked = s.CommonOnly;
            Sheets_Changed(null, null);
            Output_Changed(null, null);
            if (settings != null)
                Preview(s);
        }

        void Sheets_Changed(object sender, RoutedEventArgs e)
        {
            if (SheetBox != null)
                SheetBox.IsEnabled = NamedSheetBox.IsChecked == true;
        }

        void Output_Changed(object sender, RoutedEventArgs e)
        {
            if (StackPanelOptions != null)
                StackPanelOptions.Visibility = StackedBox.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
        }

        void Browse_Click(object sender, RoutedEventArgs e)
        {
            using (var dlg = new Forms.FolderBrowserDialog())
            {
                dlg.Description = "Choose the folder with the Excel files";
                if (Directory.Exists(FolderBox.Text.Trim()))
                    dlg.SelectedPath = FolderBox.Text.Trim();
                if (dlg.ShowDialog() == Forms.DialogResult.OK)
                    FolderBox.Text = dlg.SelectedPath;
            }
        }

        LoadFolderSettings Read(out string error)
        {
            error = null;
            int headerRow;
            if (!int.TryParse(HeaderRowBox.Text.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out headerRow) || headerRow > 1048576)
                error = "Enter the header row as a number: 1 for the first row, 0 when the sheets have no header row.";
            var s = new LoadFolderSettings
            {
                Folder = FolderBox.Text.Trim(),
                Pattern = PatternBox.Text.Trim(),
                IncludeSubfolders = SubfoldersBox.IsChecked == true,
                Sheets = AllSheetsBox.IsChecked == true ? LoadFolderSheets.All
                    : NamedSheetBox.IsChecked == true ? LoadFolderSheets.Named : LoadFolderSheets.First,
                Sheet = SheetBox.Text.Trim(),
                HeaderRow = Math.Max(0, headerRow),
                NameBlankHeaders = NameBlankBox.IsChecked == true,
                SkipFailed = SkipFailedBox.IsChecked == true,
                Output = PerFileBox.IsChecked == true ? LoadFolderOutput.PerFile : LoadFolderOutput.Stacked,
                SourceHeader = SourceBox.Text.Trim(),
                CommonOnly = CommonOnlyBox.IsChecked == true,
                Files = new List<string>(_files)
            };
            if (_input != null)
            {
                if (PathColumnBox.SelectedIndex < 0)
                    error = error ?? "Pick the column with the file paths.";
                else
                    s.PathColumn = ExcelColumns.Letter(PathColumnBox.SelectedIndex);
            }
            else if (error == null && s.Folder.Length == 0)
                error = "Choose the folder with the Excel files.";
            if (error == null && s.Sheets == LoadFolderSheets.Named && s.Sheet.Length == 0)
                error = "Enter the name of the sheet to read from each file.";
            return s;
        }

        // Opens the first files to show what the step will read. False when that already fails.
        bool Preview(LoadFolderSettings s)
        {
            var items = new List<string>();
            FileList.ItemsSource = null;
            try
            {
                var paths = LoadFolderWork.Paths(_input, s);
                if (paths.Count == 0)
                {
                    Status.Text = _input != null ? "The input lists no files." : "No files in the folder match " + s.Pattern + ".";
                    return false;
                }
                var shown = paths.Count > PreviewFiles ? paths.GetRange(0, PreviewFiles) : paths;
                var quiet = PipelineCopy(s);
                quiet.SkipFailed = true;
                var sheets = LoadFolderWork.Load(shown, quiet, 1);
                int failed = 0;
                foreach (var sheet in sheets)
                {
                    if (sheet.Error != null)
                    {
                        failed++;
                        items.Add(sheet.Name + "  -  cannot read: " + sheet.Error);
                    }
                    else
                        items.Add(sheet.Name + "  -  " + sheet.TotalRows.ToString("N0", CultureInfo.InvariantCulture) + " rows, " +
                            sheet.Table.Columns.Count.ToString(CultureInfo.InvariantCulture) + " columns");
                }
                if (paths.Count > shown.Count)
                    items.Add("... and " + (paths.Count - shown.Count).ToString("N0", CultureInfo.InvariantCulture) + " more files");
                FileList.ItemsSource = items;
                Status.Text = paths.Count.ToString("N0", CultureInfo.InvariantCulture) + (paths.Count == 1 ? " file" : " files") +
                    (failed > 0 ? ", " + failed.ToString(CultureInfo.InvariantCulture) + " of the first ones cannot be read" +
                        (s.SkipFailed ? " (they are skipped)." : ". Tick \"Skip files...\" to leave them out.") : ".");
                return failed == 0 || s.SkipFailed;
            }
            catch (Exception ex)
            {
                Status.Text = ex.Message;
                return false;
            }
        }

        static LoadFolderSettings PipelineCopy(LoadFolderSettings s)
        {
            return new LoadFolderSettings
            {
                Folder = s.Folder, Pattern = s.Pattern, IncludeSubfolders = s.IncludeSubfolders, PathColumn = s.PathColumn,
                Sheets = s.Sheets, Sheet = s.Sheet, HeaderRow = s.HeaderRow, NameBlankHeaders = s.NameBlankHeaders,
                SkipFailed = s.SkipFailed, Output = s.Output, SourceHeader = s.SourceHeader, CommonOnly = s.CommonOnly
            };
        }

        void Apply_Click(object sender, RoutedEventArgs e)
        {
            string error;
            var s = Read(out error);
            if (error != null)
            {
                Notices.Show(this, error, "Load folder", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            Preview(s);
            _use(s);
        }
    }
}
