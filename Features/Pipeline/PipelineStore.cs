using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Microsoft.VisualBasic.FileIO;

namespace OfficeWorkAssistant.Features.Pipeline
{
    public sealed class SavedPipeline
    {
        public string Name { get; set; }
        public string Path { get; set; }
        public DateTime Modified { get; set; }

        public string ModifiedText
        {
            get { return Modified.ToString("dd/MM/yyyy HH:mm", CultureInfo.InvariantCulture); }
        }
    }

    // Saved pipelines live as <name>.xml in Documents\Office Work Assistant\Pipelines.
    // The file name is the pipeline's name. No WPF.
    public static class PipelineStore
    {
        static readonly char[] Illegal = System.IO.Path.GetInvalidFileNameChars();

        static string _folder;

        // Only tests set it, to leave the real pipelines alone.
        public static string Folder
        {
            set { _folder = value; }
            get
            {
                return _folder ?? System.IO.Path.Combine(System.IO.Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Office Work Assistant"), "Pipelines");
            }
        }

        // Newest first.
        public static List<SavedPipeline> List()
        {
            var list = new List<SavedPipeline>();
            if (!Directory.Exists(Folder))
                return list;
            foreach (var path in Directory.GetFiles(Folder, "*.xml"))
            {
                list.Add(new SavedPipeline
                {
                    Name = System.IO.Path.GetFileNameWithoutExtension(path),
                    Path = path,
                    Modified = File.GetLastWriteTime(path)
                });
            }
            list.Sort((a, b) => b.Modified.CompareTo(a.Modified));
            return list;
        }

        // One pipeline name per line, in the order Run mode shows them.
        static string OrderPath
        {
            get { return System.IO.Path.Combine(Folder, "order.txt"); }
        }

        // The order chosen in Run mode. Pipelines saved since come first, newest first.
        public static List<SavedPipeline> ListInOrder()
        {
            return Arrange(List(), ReadOrder());
        }

        public static List<SavedPipeline> Arrange(List<SavedPipeline> saved, IList<string> names)
        {
            var ordered = new List<SavedPipeline>(saved);
            foreach (var name in names)
            {
                var one = ordered.Find(p => string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase));
                if (one == null)
                    continue;
                ordered.Remove(one);
                ordered.Add(one);
            }
            return ordered;
        }

        static string[] ReadOrder()
        {
            try
            {
                return File.Exists(OrderPath) ? File.ReadAllLines(OrderPath) : new string[0];
            }
            catch (IOException)
            {
                // Only the order is lost, not a pipeline.
                return new string[0];
            }
        }

        public static void SaveOrder(IList<string> names)
        {
            Directory.CreateDirectory(Folder);
            File.WriteAllLines(OrderPath, names);
        }

        public static string CheckName(string name)
        {
            var n = (name ?? "").Trim();
            if (n.Length == 0)
                return "Give the pipeline a name.";
            if (n.IndexOfAny(Illegal) >= 0)
                return "A name cannot contain \\ / : * ? \" < > |";
            if (n.EndsWith(".", StringComparison.Ordinal))
                return "A name cannot end with a dot.";
            return null;
        }

        public static string PathFor(string name)
        {
            return System.IO.Path.Combine(Folder, name.Trim() + ".xml");
        }

        // Writes def under name. oldPath is the file it was opened from (or null): when the
        // name changed, that file is removed so a rename does not leave a copy behind.
        public static string Save(PipelineDefinition def, string name, string oldPath)
        {
            var error = CheckName(name);
            if (error != null)
                throw new InvalidOperationException(error);
            Directory.CreateDirectory(Folder);
            var path = PathFor(name);
            def.Name = name.Trim();
            // Write beside, then swap, so a failed save never damages the old file.
            var temp = path + ".tmp";
            PipelineWork.SaveFile(def, temp);
            if (File.Exists(path))
                File.Delete(path);
            File.Move(temp, path);
            if (!string.IsNullOrEmpty(oldPath) && !string.Equals(System.IO.Path.GetFullPath(oldPath), System.IO.Path.GetFullPath(path), StringComparison.OrdinalIgnoreCase) &&
                File.Exists(oldPath))
            {
                File.Delete(oldPath);
                // A renamed pipeline keeps its place in Run mode.
                var order = ReadOrder();
                int at = Array.FindIndex(order, n => string.Equals(n, System.IO.Path.GetFileNameWithoutExtension(oldPath), StringComparison.OrdinalIgnoreCase));
                if (at >= 0)
                {
                    order[at] = def.Name;
                    SaveOrder(order);
                }
            }
            return path;
        }

        public static PipelineDefinition Load(string path)
        {
            var def = PipelineWork.LoadFile(path);
            def.Name = System.IO.Path.GetFileNameWithoutExtension(path);
            return def;
        }

        // "name (copy)", "name (copy 2)", ... not yet taken.
        public static string Duplicate(string path)
        {
            var stem = System.IO.Path.GetFileNameWithoutExtension(path) + " (copy";
            var name = stem + ")";
            for (var i = 2; File.Exists(PathFor(name)); i++)
                name = stem + " " + i.ToString(CultureInfo.InvariantCulture) + ")";
            File.Copy(path, PathFor(name));
            return PathFor(name);
        }

        // To the Recycle Bin, so a wrong click can be undone.
        public static void Delete(string path)
        {
            FileSystem.DeleteFile(path, UIOption.OnlyErrorDialogs, RecycleOption.SendToRecycleBin, UICancelOption.ThrowException);
        }

        // Copies a pipeline file from elsewhere into the folder; returns its new path.
        public static string Import(string source)
        {
            PipelineWork.LoadFile(source); // throws when it is not a pipeline
            Directory.CreateDirectory(Folder);
            var stem = System.IO.Path.GetFileNameWithoutExtension(source);
            var name = stem;
            for (var i = 2; File.Exists(PathFor(name)); i++)
                name = stem + " (" + i.ToString(CultureInfo.InvariantCulture) + ")";
            File.Copy(source, PathFor(name));
            return PathFor(name);
        }
    }
}
