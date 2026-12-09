using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using OfficeWorkAssistant.Excel;

namespace OfficeWorkAssistant.Features.LoadFolder
{
    public enum LoadFolderSheets
    {
        // The first sheet of each file.
        First,
        // The sheet named Sheet in each file.
        Named,
        // Every sheet of every file.
        All
    }

    public enum LoadFolderOutput
    {
        // One table: the rows of every sheet, columns matched by header.
        Stacked,
        // One result per sheet, each named after its file.
        PerFile
    }

    public sealed class LoadFolderSettings
    {
        public string Folder { get; set; }
        // One or more patterns separated by ';', e.g. "*.xlsx;*.xlsm".
        public string Pattern { get; set; }
        public bool IncludeSubfolders { get; set; }
        // With a connected input: the column that holds the file paths.
        public string PathColumn { get; set; }
        public LoadFolderSheets Sheets { get; set; }
        public string Sheet { get; set; }
        // Sheet row with the headers; 0 = no header row (columns are named A, B, C...).
        public int HeaderRow { get; set; }
        public bool NameBlankHeaders { get; set; }
        // Leave out files that cannot be read (or lack the sheet) instead of stopping.
        public bool SkipFailed { get; set; }
        public LoadFolderOutput Output { get; set; }
        // Stacked: a first column with the name each row came from; blank = none.
        public string SourceHeader { get; set; }
        // Stacked: keep only columns every sheet has.
        public bool CommonOnly { get; set; }
        // PerFile: the result names of the last run, one output each after "All". Kept here so the
        // canvas can draw the outputs (and links to them survive) without reading the folder.
        public List<string> Files { get; set; }

        public LoadFolderSettings()
        {
            Folder = "";
            Pattern = "*.xlsx;*.xlsm";
            PathColumn = "Path";
            Sheet = "";
            HeaderRow = 1;
            NameBlankHeaders = true;
            SourceHeader = "File";
            Files = new List<string>();
        }
    }

    // One sheet that was read, or why it could not be.
    public sealed class LoadedSheet
    {
        public string Path { get; set; }
        public string Sheet { get; set; }
        // The file name without its extension, plus " - <sheet>" when every sheet is read.
        public string Name { get; set; }
        public DataTable Table { get; set; }
        public int TotalRows { get; set; }
        // Null when it was read.
        public string Error { get; set; }
    }

    // Pure logic: the Excel files of a folder (or of a list of paths), each read the same way. No WPF.
    public static class LoadFolderWork
    {
        static LoadFolderWork()
        {
            var patterns = Patterns(" *.xlsx ; *.XLSM;;");
            if (patterns.Count != 2 || patterns[0] != "*.xlsx" || patterns[1] != "*.XLSM")
                throw new InvalidOperationException("LoadFolderWork pattern check failed.");
            if (!IsTempFile("~$Book.xlsx") || IsTempFile("Book.xlsx"))
                throw new InvalidOperationException("LoadFolderWork temp file check failed.");
        }

        public static List<string> Patterns(string text)
        {
            var list = new List<string>();
            foreach (var part in (text ?? "").Split(';'))
            {
                var p = part.Trim();
                if (p.Length > 0)
                    list.Add(p);
            }
            return list;
        }

        // Excel's lock file for an open workbook.
        static bool IsTempFile(string path)
        {
            return System.IO.Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal);
        }

        // The files to read: from the input's path column when there is an input, otherwise from the folder.
        public static List<string> Paths(DataTable input, LoadFolderSettings s)
        {
            if (s == null)
                throw new InvalidOperationException("Set up the step first.");
            var paths = new List<string>();
            if (input != null)
            {
                int column = ExcelColumns.Index(input, s.PathColumn);
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (DataRow row in input.Rows)
                {
                    string path = Convert.ToString(row[column], CultureInfo.InvariantCulture).Trim();
                    if (path.Length == 0 || IsTempFile(path) || Directory.Exists(path))
                        continue;
                    if (seen.Add(System.IO.Path.GetFullPath(path)))
                        paths.Add(System.IO.Path.GetFullPath(path));
                }
                return paths;
            }

            if (string.IsNullOrWhiteSpace(s.Folder))
                throw new InvalidOperationException("Choose the folder with the Excel files.");
            if (!Directory.Exists(s.Folder))
                throw new InvalidOperationException("The folder does not exist: " + s.Folder);
            var patterns = Patterns(s.Pattern);
            if (patterns.Count == 0)
                patterns.Add("*.xlsx");
            var found = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var option = s.IncludeSubfolders ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
            foreach (var pattern in patterns)
            {
                foreach (var file in Directory.GetFiles(s.Folder, pattern, option))
                {
                    if (!IsTempFile(file))
                        found.Add(System.IO.Path.GetFullPath(file));
                }
            }
            paths.AddRange(found);
            paths.Sort(StringComparer.OrdinalIgnoreCase);
            return paths;
        }

        // Every sheet the settings ask for. maxRows > 0 reads only that many rows of each (for the editor).
        // A file that fails stops the step, unless SkipFailed: then it comes back with its Error.
        public static List<LoadedSheet> Load(IList<string> paths, LoadFolderSettings s, int maxRows)
        {
            if (s.HeaderRow < 0)
                throw new InvalidOperationException("The header row cannot be below 0.");
            if (s.Sheets == LoadFolderSheets.Named && string.IsNullOrWhiteSpace(s.Sheet))
                throw new InvalidOperationException("Enter the name of the sheet to read from each file.");
            var sheets = new List<LoadedSheet>();
            foreach (var path in paths)
            {
                string stem = System.IO.Path.GetFileNameWithoutExtension(path);
                try
                {
                    var results = ExcelFile.LoadSheets(path, s.Sheets == LoadFolderSheets.Named ? s.Sheet.Trim() : null,
                        s.Sheets == LoadFolderSheets.All, maxRows, s.HeaderRow, s.NameBlankHeaders);
                    foreach (var result in results)
                    {
                        result.Table.TableName = stem;
                        sheets.Add(new LoadedSheet
                        {
                            Path = path,
                            Sheet = result.Sheet,
                            Name = s.Sheets == LoadFolderSheets.All ? stem + " - " + result.Sheet : stem,
                            Table = result.Table,
                            TotalRows = result.TotalRows
                        });
                    }
                }
                catch (Exception ex)
                {
                    if (!s.SkipFailed)
                        throw new InvalidOperationException(System.IO.Path.GetFileName(path) + ": " + ex.Message, ex);
                    sheets.Add(new LoadedSheet { Path = path, Name = stem, Error = ex.Message });
                }
            }
            return sheets;
        }

        // At most this many files get an output of their own; "All" always carries every file.
        public const int MaxFileOutputs = 50;

        // Unique result names: a second "Sales" (same file name in another subfolder) becomes "Sales (2)".
        public static void NameUniquely(List<LoadedSheet> sheets)
        {
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var sheet in sheets)
            {
                string name = sheet.Name;
                for (int n = 2; !used.Add(name); n++)
                    name = sheet.Name + " (" + n.ToString(CultureInfo.InvariantCulture) + ")";
                sheet.Name = name;
            }
        }

        // The sheets that were read, leaving out the failed ones.
        public static List<LoadedSheet> Read(List<LoadedSheet> sheets)
        {
            return sheets.FindAll(sheet => sheet.Error == null);
        }

        // Without a folder the step reads the paths of its input (or still needs a folder).
        public static string Summary(LoadFolderSettings s)
        {
            string where = string.IsNullOrWhiteSpace(s.Folder) ? "Paths from the input's " + s.PathColumn + " column, or choose a folder"
                : (s.Pattern ?? "") + " in " + s.Folder + (s.IncludeSubfolders ? " and below" : "");
            string sheets = s.Sheets == LoadFolderSheets.All ? "every sheet"
                : s.Sheets == LoadFolderSheets.Named ? "sheet " + s.Sheet : "first sheet";
            return where + ", " + sheets + (s.Output == LoadFolderOutput.Stacked ? ", stacked" : ", one result per sheet");
        }
    }
}
