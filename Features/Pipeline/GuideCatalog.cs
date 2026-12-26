using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using OfficeWorkAssistant.Excel;

namespace OfficeWorkAssistant.Features.Pipeline
{
    // The topics of the menu, in its order.
    public enum GuideGroup
    {
        Compare,
        Fill,
        AddRows,
        Rows,
        Dates,
        Duplicates,
        Totals,
        Sort,
        Columns,
        Clean,
        Numbers,
        DateMath,
        Text,
        Colours,
        Format,
        Charts
    }

    public enum GuideAskKind
    {
        // One column, or several to tick.
        Column,
        Columns,
        // Something to type.
        Text,
        Number,
        // The values of a condition: ticks, one box, or a number of days.
        Ticks,
        Value,
        Days,
        // Which rows of the two files belong together, and which columns do.
        Match,
        Maps,
        Color
    }

    public delegate void GuideSet<T>(GuideTask task, T answer, DataTable here, DataTable there);

    // One question of a ready-made option.
    public sealed class GuideAsk
    {
        public GuideAskKind Kind;
        public string Label;
        // Column: from the other file. Joint: stored the way GuideFiles.Joint names it.
        public bool There;
        public bool Joint;
        // What the column should hold, and words its name may have: only used to suggest one.
        public GuideColumnType? Type;
        public string Words = "";
        public Func<GuideTask, string> Get;
        public GuideSet<string> Set;
        public Func<GuideTask, List<string>> List;
        public GuideSet<List<string>> SetList;
        // Ticks, Value and Days: the condition, and which of its values.
        public Func<GuideTask, GuideTest> Test;
        public int At;
        public Func<GuideTask, GuideMark> Mark;
    }

    // A ready-made option: a task with its settings made, and the few questions that are left.
    public sealed class GuideRecipe
    {
        public string Id;
        public GuideGroup Group;
        public GuideTaskKind Kind;
        public string Title;
        public string Hint;
        // More words to find it by.
        public string Words = "";
        public Action<GuideTask> Start;
        public readonly List<GuideAsk> Asks = new List<GuideAsk>();
        // Works out what follows from the answers and the columns, such as a formula.
        public GuideSet<object> Settle;
        // Opens with every question of its kind instead of a few.
        public bool Full;
        // Adds rows of the other file, so it needs one table and not one per file.
        public bool OneTable;

        public bool ReadsOther
        {
            get { return GuideFiles.UsesOther(New(null)); }
        }

        public GuideRecipe Ask(params GuideAsk[] asks)
        {
            Asks.AddRange(asks);
            return this;
        }

        public GuideTask New(DataTable here)
        {
            var task = new GuideTask { Kind = Kind, Recipe = Full ? "" : Id };
            if (Start != null)
                Start(task);
            if (here != null && Kind == GuideTaskKind.Calculate && task.Calc.Header.Length > 0)
                task.Calc.Header = GuideFiles.Free(here, task.Calc.Header);
            return task;
        }

        // Suggests what can be told from the data for questions without an answer. Changes no answer.
        public void Prepare(GuideTask task, DataTable here, DataTable there)
        {
            foreach (var ask in Asks)
                if (ask.Kind == GuideAskKind.Match && task.Match == GuideMatch.AllPairs && task.Pairs.Count == 0)
                    task.Pairs.Add(GuideFiles.Suggest(here, there));
            foreach (var ask in Asks)
            {
                if (ask.Kind != GuideAskKind.Column || ask.Get(task).Length > 0)
                    continue;
                var used = new List<string>();
                foreach (var other in Asks)
                    if (other.Kind == GuideAskKind.Column && other.There == ask.There && other.Joint == ask.Joint)
                        used.Add(other.Get(task));
                string name = GuideCatalog.Suggest(ask, there != null && ask.There ? there : here, used);
                if (name != null)
                    ask.Set(task, ask.Joint ? GuideFiles.JointName(here, there, name) : name, here, there);
            }
            if (Settle != null)
                Settle(task, null, here, there);
        }

        // The first question without an answer, or null.
        public string Unanswered(GuideTask task, DataTable here, DataTable there)
        {
            foreach (var ask in Asks)
            {
                if (ask.Kind == GuideAskKind.Columns && ask.List(task).Count == 0)
                    return "Tick at least one column under \"" + ask.Label + "\".";
                if (ask.Kind != GuideAskKind.Column)
                    continue;
                string name = ask.Get(task);
                if (name.Length == 0)
                    return "Choose a column for \"" + ask.Label + "\".";
                var table = ask.Joint ? GuideFiles.Joint(here, there) : ask.There ? there : here;
                if (GuideWork.IndexOf(table, name) < 0)
                    return ask.There ? "The other file has no column \"" + name + "\"." : GuideWork.MissingColumn(table, name);
            }
            return null;
        }
    }

    // Every ready-made option of Guided mode (listed in GuideRecipes.cs), and finding them. Pure logic, no WPF.
    public static class GuideCatalog
    {
        static readonly List<GuideRecipe> Recipes = GuideRecipes.Build();

        public static IList<GuideRecipe> All
        {
            get { return Recipes; }
        }

        // Null for a blank or unknown id: then every question is shown.
        public static GuideRecipe Find(string id)
        {
            return string.IsNullOrEmpty(id) ? null : Recipes.Find(r => r.Id == id);
        }

        // Every word has to be somewhere; a null group is all of them.
        public static List<GuideRecipe> Search(string text, GuideGroup? group, bool perFile)
        {
            var words = (text ?? "").Split(new[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
            return Recipes.FindAll(r =>
            {
                if ((group != null && r.Group != group) || (perFile && r.OneTable))
                    return false;
                string all = r.Title + " " + r.Hint + " " + r.Words + " " + Label(r.Group);
                foreach (var word in words)
                    if (all.IndexOf(word, StringComparison.OrdinalIgnoreCase) < 0)
                        return false;
                return true;
            });
        }

        // The topics in menu order; with two files, what to do with both comes first.
        public static List<GuideGroup> Groups(bool twoFiles)
        {
            var groups = new List<GuideGroup>((GuideGroup[])Enum.GetValues(typeof(GuideGroup)));
            if (twoFiles)
                return groups;
            // The three two-file topics go right before how the result looks.
            var two = groups.GetRange(0, 3);
            groups.RemoveRange(0, 3);
            groups.InsertRange(groups.IndexOf(GuideGroup.Colours), two);
            return groups;
        }

        public static string Label(GuideGroup group)
        {
            switch (group)
            {
                case GuideGroup.Compare: return "Compare two files";
                case GuideGroup.Fill: return "Fill from another file";
                case GuideGroup.AddRows: return "Add rows from another file";
                case GuideGroup.Rows: return "Keep or remove rows";
                case GuideGroup.Dates: return "Rows by date";
                case GuideGroup.Duplicates: return "Duplicates";
                case GuideGroup.Totals: return "Totals and groups";
                case GuideGroup.Sort: return "Sort";
                case GuideGroup.Columns: return "Columns";
                case GuideGroup.Clean: return "Clean up";
                case GuideGroup.Numbers: return "Calculate";
                case GuideGroup.DateMath: return "Work with dates";
                case GuideGroup.Text: return "Work with text";
                case GuideGroup.Colours: return "Colours";
                case GuideGroup.Format: return "Format";
                default: return "Charts";
            }
        }

        public static string Hint(GuideGroup group)
        {
            switch (group)
            {
                case GuideGroup.Compare: return "A is the file you work on, B the other one. Another sheet of the same file works too.";
                case GuideGroup.Fill: return "Find the matching row of B for each row of A (like VLOOKUP, SUMIF and COUNTIF).";
                case GuideGroup.AddRows: return "Put the rows of B under those of A.";
                case GuideGroup.Numbers:
                case GuideGroup.DateMath: return "Each one adds a new column.";
                case GuideGroup.Colours:
                case GuideGroup.Format:
                case GuideGroup.Charts: return "How the result looks: always done last.";
                default: return null;
            }
        }

        // A likely column: one whose name has one of the words, or else the only date or number column. Null when unsure.
        internal static string Suggest(GuideAsk ask, DataTable table, List<string> used)
        {
            var fits = new List<int>();
            for (var i = 0; i < table.Columns.Count; i++)
            {
                string name = ExcelColumns.StableName(table, i);
                if (!ExcelFile.IsGeneratedHeader(table.Columns[i]) && !used.Contains(name) &&
                    (ask.Type == null || GuideWork.ColumnType(table, i) == ask.Type))
                    fits.Add(i);
            }
            foreach (var word in ask.Words.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
                foreach (var i in fits)
                    if (HasWord(ExcelFile.Header(table.Columns[i]), word))
                        return ExcelColumns.StableName(table, i);
            if (ask.Type == null || ask.Type == GuideColumnType.Text)
                return null;
            // Order and customer numbers are not amounts.
            if (ask.Type == GuideColumnType.Number)
                fits.RemoveAll(i => Array.Exists(new[] { "no", "nr", "id", "code", "number", "ref", "zip", "phone" }, w => HasWord(ExcelFile.Header(table.Columns[i]), w)));
            return fits.Count == 1 ? ExcelColumns.StableName(table, fits[0]) : null;
        }

        // The word stands in the header as a word of its own, or with an s.
        static bool HasWord(string header, string word)
        {
            foreach (var part in header.Split(' ', '_', '-', '.', '/', '(', ')', '#'))
                if (string.Equals(part, word, StringComparison.OrdinalIgnoreCase) || string.Equals(part, word + "s", StringComparison.OrdinalIgnoreCase))
                    return true;
            return false;
        }

        internal static string Text(int number)
        {
            return number.ToString(CultureInfo.InvariantCulture);
        }
    }
}
