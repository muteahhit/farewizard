using System;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;

namespace FareWizard
{
    public class AppConfig
    {
        public bool DarkMode { get; set; }
        public int DefaultAircraftCapacity { get; set; }
        public string LastAllDataFilePath { get; set; }
        public bool ManualRefAnchorEnabled { get; set; }
        public string ManualRefYoYIncreaseMode { get; set; } // "PCT" veya "USD"
        public double ManualRefYoYIncreaseValue { get; set; }

        public AppConfig()
        {
            DarkMode = false;
            DefaultAircraftCapacity = 189;
            LastAllDataFilePath = "";
            ManualRefAnchorEnabled = true;
            ManualRefYoYIncreaseMode = "PCT";
            ManualRefYoYIncreaseValue = 3.0;
        }

        public static string AppBaseDir
        {
            get
            {
                string envDir = Environment.GetEnvironmentVariable("FAREWIZARD_APP_DIR");
                if (!string.IsNullOrWhiteSpace(envDir) && Directory.Exists(envDir))
                {
                    return envDir.TrimEnd('\\', '/');
                }

                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                if (!string.IsNullOrEmpty(baseDir) &&
                    baseDir.IndexOf("WindowsPowerShell", StringComparison.OrdinalIgnoreCase) < 0 &&
                    baseDir.IndexOf("System32", StringComparison.OrdinalIgnoreCase) < 0)
                {
                    return baseDir.TrimEnd('\\', '/');
                }
                return Environment.CurrentDirectory.TrimEnd('\\', '/');
            }
        }

        private static string ConfigPath
        {
            get { return Path.Combine(AppBaseDir, "config.json"); }
        }

        public void EnsureDefaults()
        {
            if (DefaultAircraftCapacity <= 0)
                DefaultAircraftCapacity = 189;
            if (LastAllDataFilePath == null)
                LastAllDataFilePath = "";
            if (!string.Equals(ManualRefYoYIncreaseMode, "USD", StringComparison.OrdinalIgnoreCase))
                ManualRefYoYIncreaseMode = "PCT";
            else
                ManualRefYoYIncreaseMode = "USD";
            if (double.IsNaN(ManualRefYoYIncreaseValue) || double.IsInfinity(ManualRefYoYIncreaseValue))
                ManualRefYoYIncreaseValue = 3.0;
        }

        public static AppConfig Load()
        {
            try
            {
                if (File.Exists(ConfigPath))
                {
                    string json = File.ReadAllText(ConfigPath, Encoding.UTF8);
                    JavaScriptSerializer ser = new JavaScriptSerializer();
                    AppConfig cfg = ser.Deserialize<AppConfig>(json);
                    if (cfg != null)
                    {
                        cfg.EnsureDefaults();
                        return cfg;
                    }
                }
            }
            catch { }

            AppConfig def = new AppConfig();
            def.EnsureDefaults();
            def.Save();
            return def;
        }

        public void Save()
        {
            try
            {
                EnsureDefaults();
                JavaScriptSerializer ser = new JavaScriptSerializer();
                string json = FormatJson(ser.Serialize(this));
                File.WriteAllText(ConfigPath, json, new UTF8Encoding(true));
            }
            catch { }
        }

        private static string FormatJson(string json)
        {
            int indent = 0;
            bool quoted = false;
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < json.Length; i++)
            {
                char ch = json[i];
                switch (ch)
                {
                    case '{':
                    case '[':
                        sb.Append(ch);
                        if (!quoted)
                        {
                            sb.AppendLine();
                            indent++;
                            sb.Append(new string(' ', indent * 2));
                        }
                        break;
                    case '}':
                    case ']':
                        if (!quoted)
                        {
                            sb.AppendLine();
                            indent--;
                            sb.Append(new string(' ', indent * 2));
                        }
                        sb.Append(ch);
                        break;
                    case '"':
                        sb.Append(ch);
                        bool escaped = false;
                        int index = i;
                        while (index > 0 && json[--index] == '\\')
                            escaped = !escaped;
                        if (!escaped)
                            quoted = !quoted;
                        break;
                    case ',':
                        sb.Append(ch);
                        if (!quoted)
                        {
                            sb.AppendLine();
                            sb.Append(new string(' ', indent * 2));
                        }
                        break;
                    case ':':
                        sb.Append(ch);
                        if (!quoted)
                            sb.Append(" ");
                        break;
                    default:
                        sb.Append(ch);
                        break;
                }
            }
            return sb.ToString();
        }
    }
}
