using System;
using System.IO;
using System.Text;
using LiveWebPresenter.Models;

namespace LiveWebPresenter.Services
{
    /// <summary>Loads and saves <see cref="GlobalSettings"/>. Never throws: falls back to defaults.</summary>
    public static class SettingsStore
    {
        private static GlobalSettings _current;
        public static event EventHandler Changed;

        public static GlobalSettings Current
        {
            get { return _current ?? (_current = Load()); }
        }

        public static GlobalSettings Load()
        {
            try
            {
                string file = AppPaths.SettingsFile;
                if (File.Exists(file))
                {
                    GlobalSettings s;
                    if (JsonUtil.TryDeserialize(File.ReadAllText(file, Encoding.UTF8), out s)) return s.Normalize();
                    Log.Warn("Settings file was unreadable; using defaults.");
                }
            }
            catch (Exception ex) { Log.Error("Loading settings failed", ex); }
            return new GlobalSettings();
        }

        public static void Save(GlobalSettings settings)
        {
            settings.Normalize();
            _current = settings;
            try
            {
                string file = AppPaths.SettingsFile;
                string tmp = file + ".tmp";
                File.WriteAllText(tmp, JsonUtil.Serialize(settings), Encoding.UTF8);
                if (File.Exists(file)) File.Replace(tmp, file, null); else File.Move(tmp, file);
            }
            catch (Exception ex) { Log.Error("Saving settings failed", ex); }
            Log.Enabled = settings.DiagnosticLogging || Log.ForcedByEnvironment;
            Changed?.Invoke(null, EventArgs.Empty);
        }

        /// <summary>For tests.</summary>
        public static void ResetForTests() { _current = null; }
    }
}
