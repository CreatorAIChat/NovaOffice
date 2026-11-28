using System;
using System.Collections.Generic;
using System.IO;
using System.Windows.Forms;

namespace NovaOffice.Core
{
    public enum EditorKind { None, Doc, Sheet, Slide, Mail, Notes, Database, Publisher }

    /// <summary>三种编辑器对主窗体暴露的统一接口。</summary>
    public interface IEditor
    {
        EditorKind Kind { get; }
        Control View { get; }
        bool IsDirty { get; }
        bool CanUndo { get; }
        bool CanRedo { get; }
        string StatusInfo { get; }
        string SuggestedExt { get; }
        string DefaultFileName { get; }
        event EventHandler StateChanged;

        void NewBlank();
        void LoadFile(string path);
        void SaveTo(string path);
        void Undo();
        void Redo();
        void ZoomIn();
        void ZoomOut();
        void ResetZoom();
        void MarkDirty();
    }

    public static class RecentFiles
    {
        private static string StorePath
        {
            get
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "NovaOffice");
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                return Path.Combine(dir, "recent.txt");
            }
        }

        public static List<string> Get()
        {
            var list = new List<string>();
            try
            {
                if (File.Exists(StorePath))
                {
                    foreach (var line in File.ReadAllLines(StorePath))
                    {
                        if (!string.IsNullOrWhiteSpace(line) && File.Exists(line) && !list.Contains(line)) list.Add(line);
                    }
                }
            }
            catch { }
            return list;
        }

        public static void Add(string path)
        {
            try
            {
                var list = Get();
                list.RemoveAll(p => string.Equals(p, path, StringComparison.OrdinalIgnoreCase));
                list.Insert(0, path);
                while (list.Count > 8) list.RemoveAt(list.Count - 1);
                File.WriteAllLines(StorePath, list.ToArray());
            }
            catch { }
        }
    }
}
