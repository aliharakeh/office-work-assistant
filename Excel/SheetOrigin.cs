using System;
using System.Collections.Generic;
using System.Data;
using System.Runtime.CompilerServices;

namespace OfficeWorkAssistant.Excel
{
    // One loaded sheet: where rows came from, so Save can update that sheet in place.
    public sealed class SheetSource
    {
        public string Path { get; private set; }
        public string Sheet { get; private set; }
        // Sheet row of the header; 0 = the sheet has no header row.
        public int HeaderRow { get; private set; }

        public SheetSource(string path, string sheet, int headerRow)
        {
            Path = path;
            Sheet = sheet;
            HeaderRow = headerRow;
        }

        public string Key
        {
            get { return Path.ToUpperInvariant() + "|" + Sheet.ToUpperInvariant(); }
        }
    }

    public sealed class RowOrigin
    {
        public SheetSource Source { get; private set; }
        // 1-based sheet row.
        public int Row { get; private set; }

        public RowOrigin(SheetSource source, int row)
        {
            Source = source;
            Row = row;
        }
    }

    // Origins ride along with the data without adding columns, so no step sees them.
    // Rows: kept per DataRow object, so a row a step builds from scratch has none, and a
    // row can never point at the wrong sheet row. Steps that keep or reorder rows copy it.
    // Columns: kept in DataColumn.ExtendedProperties (Clone and Copy keep it) as the sheet
    // column per source sheet, so appended tables from several sheets still map.
    public static class SheetOrigin
    {
        const string ColumnKey = "OfficeWorkAssistant.Origin";

        sealed class ColumnSources
        {
            public readonly Dictionary<string, int> Numbers = new Dictionary<string, int>(StringComparer.Ordinal);
        }

        static readonly ConditionalWeakTable<DataRow, RowOrigin> Rows = new ConditionalWeakTable<DataRow, RowOrigin>();

        public static RowOrigin Of(DataRow row)
        {
            RowOrigin origin;
            return row != null && Rows.TryGetValue(row, out origin) ? origin : null;
        }

        public static void Set(DataRow row, RowOrigin origin)
        {
            if (row == null || origin == null)
                return;
            Rows.Remove(row);
            Rows.Add(row, origin);
        }

        // For a step that builds `to` from `from`: the new row stands for the same sheet row.
        public static void CopyRow(DataRow from, DataRow to)
        {
            var origin = Of(from);
            if (origin != null && to != null && Of(to) == null)
                Rows.Add(to, origin);
        }

        // For a step whose result has exactly the input's rows in the same order (Copy and friends).
        public static void CopyRows(DataTable from, DataTable to)
        {
            if (from == null || to == null || from == to || from.Rows.Count != to.Rows.Count)
                return;
            for (var r = 0; r < from.Rows.Count; r++)
                CopyRow(from.Rows[r], to.Rows[r]);
        }

        public static bool HasRows(DataTable table)
        {
            if (table == null)
                return false;
            foreach (DataRow row in table.Rows)
            {
                if (Of(row) != null)
                    return true;
            }
            return false;
        }

        // The 1-based column of `source` this column came from; 0 when it is not from that sheet.
        public static int ColumnIn(DataColumn column, SheetSource source)
        {
            var sources = SourcesOf(column);
            int number;
            return sources != null && source != null && sources.Numbers.TryGetValue(source.Key, out number) ? number : 0;
        }

        public static bool HasColumn(DataColumn column)
        {
            var sources = SourcesOf(column);
            return sources != null && sources.Numbers.Count > 0;
        }

        public static void SetColumn(DataColumn column, SheetSource source, int number)
        {
            if (column == null || source == null || number < 1)
                return;
            var next = new ColumnSources();
            next.Numbers[source.Key] = number;
            column.ExtendedProperties[ColumnKey] = next;
        }

        // `to` stands for `from` (maybe renamed): it gets its sheet columns, merged with any it has.
        // A generated name stays generated only while the header is unchanged.
        public static void CopyColumn(DataColumn from, DataColumn to)
        {
            if (from == null || to == null || from == to)
                return;
            var source = SourcesOf(from);
            if (source != null)
            {
                // Stored values are shared between copies, so build a new one.
                var next = new ColumnSources();
                var old = SourcesOf(to);
                if (old != null)
                    foreach (var pair in old.Numbers)
                        next.Numbers[pair.Key] = pair.Value;
                foreach (var pair in source.Numbers)
                {
                    if (!next.Numbers.ContainsKey(pair.Key))
                        next.Numbers[pair.Key] = pair.Value;
                }
                to.ExtendedProperties[ColumnKey] = next;
            }
            if (ExcelFile.IsGeneratedHeader(from) &&
                string.Equals(ExcelFile.Header(from), ExcelFile.Header(to), StringComparison.Ordinal))
                ExcelFile.MarkGeneratedHeader(to, true);
        }

        // After a step that rebuilt its columns: each result column with no origin takes it from
        // the input column it plainly came from, by id and header, else by a header only one has.
        public static void InheritColumns(IList<DataTable> inputs, DataTable output)
        {
            if (output == null || inputs == null)
                return;
            foreach (DataColumn column in output.Columns)
            {
                if (HasColumn(column) || ExcelFile.IsGeneratedHeader(column))
                    continue;
                var same = new List<DataColumn>();
                var header = new List<DataColumn>();
                foreach (var input in inputs)
                {
                    if (input == null || input == output)
                        continue;
                    foreach (DataColumn candidate in input.Columns)
                    {
                        if (!string.Equals(ExcelFile.Header(candidate), ExcelFile.Header(column), StringComparison.Ordinal))
                            continue;
                        header.Add(candidate);
                        if (string.Equals(candidate.ColumnName, column.ColumnName, StringComparison.Ordinal))
                            same.Add(candidate);
                    }
                }
                var from = same.Count > 0 ? same : header;
                if (from == same || UniqueTables(header))
                    foreach (var candidate in from)
                        CopyColumn(candidate, column);
            }
        }

        // A header matched once in every input table: no doubt which column it is.
        static bool UniqueTables(List<DataColumn> columns)
        {
            var tables = new HashSet<DataTable>();
            foreach (var column in columns)
            {
                if (!tables.Add(column.Table))
                    return false;
            }
            return true;
        }

        static ColumnSources SourcesOf(DataColumn column)
        {
            if (column == null || !column.ExtendedProperties.ContainsKey(ColumnKey))
                return null;
            return column.ExtendedProperties[ColumnKey] as ColumnSources;
        }
    }
}
