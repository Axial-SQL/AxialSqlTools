using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.IO;

internal sealed class ProfileStore
{
    private readonly string path;
    private string loaded;
    private bool ready;

    internal ProfileStore(string profilePath = null)
    {
        path = profilePath ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "AxialSqlTools", "github-sync-profiles.json");
    }

    internal List<GitHubSyncProfile> Load()
    {
        ready = false;
        loaded = File.Exists(path) ? File.ReadAllText(path) : null;
        var profiles = loaded == null ? new List<GitHubSyncProfile>() :
            JsonConvert.DeserializeObject<List<GitHubSyncProfile>>(loaded);
        if (profiles == null || profiles.Exists(p => p == null))
            throw new InvalidDataException("The saved profile list is incomplete.");
        ready = true;
        return profiles;
    }

    internal void Save(IEnumerable<GitHubSyncProfile> profiles)
    {
        if (!ready) throw new InvalidOperationException("Reopen the profiles before saving.");
        var json = JsonConvert.SerializeObject(profiles, Formatting.Indented);
        Directory.CreateDirectory(Path.GetDirectoryName(path));
        var temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            File.WriteAllText(temp, json);
            if (loaded == null) File.Move(temp, path);
            else
            {
                if (File.ReadAllText(path) != loaded)
                    throw new InvalidOperationException("The profiles changed on disk. Reload them before saving.");
                File.Replace(temp, path, null);
            }
            loaded = json;
        }
        finally
        {
            if (File.Exists(temp)) File.Delete(temp);
        }
    }
}
