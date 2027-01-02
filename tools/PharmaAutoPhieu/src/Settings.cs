using System;
using System.IO;
using System.Xml;
using System.Xml.Serialization;

namespace PharmaAutoPhieu
{
    public sealed class WorkflowException : Exception
    { public WorkflowException(string message) : base(message) { } }

    public sealed class MacroPoint
    {
        public int X, Y, Width, Height, Dpi;
        public bool Captured;
    }

    public sealed class MacroSettings
    {
        // Retain legacy profile fields for XML compatibility. They do not select the target.
        public string ProcessName = "";
        public string MainTitle = "";
        public string ScreenTitle = "";
        public string LookupTitle = "List of Values";
        public int DelayMs = 100;
        public bool FilterByDepartment;
        public bool ExportRpt;
        public bool RequireSaveNotice;
        public string TypedDepartmentName = "";
        public MacroPoint Department = new MacroPoint();
        public MacroPoint VoucherField = new MacroPoint();
        public MacroPoint Lookup = new MacroPoint();
        public MacroPoint ExportButtonPoint = new MacroPoint();
        [XmlIgnore] public bool ImportedLegacy;
        [XmlIgnore] public bool HasDepartmentPoint { get { return Department != null && Department.Captured; } }
        [XmlIgnore] public bool Ready { get { return Lookup != null && Lookup.Captured; } }
    }

    public static class MacroSettingsStore
    {
        public static string DirectoryPath { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "PharmaAutoPhieu"); } }
        public static string SettingsPath { get { return Path.Combine(DirectoryPath, "macro-settings.xml"); } }

        public static MacroSettings Load()
        {
            if (File.Exists(SettingsPath))
            {
                using (FileStream s = File.OpenRead(SettingsPath)) return (MacroSettings)new XmlSerializer(typeof(MacroSettings)).Deserialize(s);
            }
            MacroSettings settings = new MacroSettings();
            string previous = Path.Combine(DirectoryPath, "profile.xml");
            if (!File.Exists(previous)) return settings;
            XmlDocument doc = new XmlDocument(); doc.XmlResolver = null;
            using (XmlReader r = XmlReader.Create(previous, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null })) doc.Load(r);
            XmlNode root = doc.SelectSingleNode("/Profile"); if (root == null) return settings;
            settings.ProcessName = Text(root, "ProcessName", "");
            settings.MainTitle = Text(root, "MainTitle", settings.MainTitle);
            settings.ScreenTitle = Text(root, "ScreenTitle", settings.ScreenTitle);
            settings.LookupTitle = Text(root, "LookupTitle", settings.LookupTitle);
            settings.Lookup = OldPoint(root.SelectSingleNode("Points/CalibrationPoint[Key='lookup']"));
            settings.Department = OldPoint(root.SelectSingleNode("Points/CalibrationPoint[Key='department']"));
            settings.ImportedLegacy = settings.Lookup.Captured;
            return settings;
        }

        private static string Text(XmlNode n, string key, string fallback)
        { XmlNode child = n.SelectSingleNode(key); return child == null ? fallback : child.InnerText; }
        private static int Number(XmlNode n, string key)
        { int number; return Int32.TryParse(Text(n, key, "0"), out number) ? number : 0; }
        private static MacroPoint OldPoint(XmlNode node)
        {
            MacroPoint p = new MacroPoint(); if (node == null) return p;
            p.X = Number(node, "X"); p.Y = Number(node, "Y"); p.Width = Number(node, "Width"); p.Height = Number(node, "Height"); p.Dpi = Number(node, "Dpi");
            p.Captured = Text(node, "Captured", "false").Equals("true", StringComparison.OrdinalIgnoreCase) && p.Width > 0 && p.Height > 0 && p.X >= 0 && p.Y >= 0 && p.X < p.Width && p.Y < p.Height;
            return p;
        }

        public static void Save(MacroSettings settings)
        {
            Directory.CreateDirectory(DirectoryPath); string temporary = SettingsPath + ".tmp";
            using (FileStream stream = new FileStream(temporary, FileMode.Create, FileAccess.Write, FileShare.None))
            { new XmlSerializer(typeof(MacroSettings)).Serialize(stream, settings); stream.Flush(true); }
            if (File.Exists(SettingsPath)) File.Replace(temporary, SettingsPath, null); else File.Move(temporary, SettingsPath);
        }
    }
}
