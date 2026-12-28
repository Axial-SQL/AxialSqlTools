using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.IO;

namespace AxialSqlTools
{
    public static class SavedConnectionStore
    {
        private static readonly string PathToFile =
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "AxialSqlTools", "data-transfer-connections.json");

        public static List<SettingsManager.DataTransferSavedConnection> Load()
        {
            if (!File.Exists(PathToFile)) return new List<SettingsManager.DataTransferSavedConnection>();
            // An unreadable file must not look like a new, empty store to the editor.
            var entries = JsonConvert.DeserializeObject<List<SettingsManager.DataTransferSavedConnection>>(File.ReadAllText(PathToFile));
            if (entries == null || entries.Exists(entry => entry == null))
                throw new InvalidDataException("Invalid saved connection list.");
            return entries;
        }

        public static void Save(IEnumerable<SettingsManager.DataTransferSavedConnection> connections)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(PathToFile));
            string temp = PathToFile + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                File.WriteAllText(temp, JsonConvert.SerializeObject(connections, Formatting.Indented));
                if (File.Exists(PathToFile)) File.Replace(temp, PathToFile, null);
                else File.Move(temp, PathToFile);
            }
            finally
            {
                if (File.Exists(temp)) File.Delete(temp);
            }
        }
    }
}
