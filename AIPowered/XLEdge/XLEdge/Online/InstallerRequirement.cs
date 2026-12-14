using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Text.Json;

namespace XLEdge.Online
{
    /// <summary>
    /// The "requiresInstaller" date of a release: the MSI its zip was built against (OISR-23149, GLSense's InstallerRequirement,
    /// XLEdge-named). A release whose date is later than this shell's InstallerRelease can't be loaded with Reload - the user
    /// installs the new MSI instead. Missing, blank or unparseable means no requirement (every zip published before the field
    /// existed). Read from the raw JSON, not VersionInfo: VersionInfo crosses the AppDomain boundary.
    /// </summary>
    internal static class InstallerRequirement
    {
        private const string DateFormat = "yyyy-MM-dd";

        /// <summary>This shell's InstallerRelease (XLEdgeSharedVersion.cs), or DateTime.MinValue when missing.</summary>
        public static DateTime Installed() => Read(typeof(InstallerRequirement).Assembly) ?? DateTime.MinValue;

        /// <summary>The InstallerRelease metadata of <paramref name="assembly"/>, or null.</summary>
        public static DateTime? Read(Assembly assembly) =>
            TryParse(assembly?.GetCustomAttributes<AssemblyMetadataAttribute>()
                .FirstOrDefault(a => string.Equals(a.Key, "InstallerRelease", StringComparison.OrdinalIgnoreCase))?.Value);

        public static DateTime? TryParse(string text) =>
            DateTime.TryParseExact(text?.Trim(), DateFormat, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date)
                ? date : (DateTime?)null;

        public static string Display(DateTime date) => date.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture);

        /// <summary>folderName -> required installer date, for the index entries that have both. Invalid JSON: empty.</summary>
        public static Dictionary<string, DateTime> ReadIndex(string indexJson)
        {
            var result = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
            foreach (JsonElement entry in Entries(indexJson))
            {
                string folder = Text(entry, "folderName");
                DateTime? required = TryParse(Text(entry, "requiresInstaller"));
                if (!string.IsNullOrWhiteSpace(folder) && required.HasValue)
                    result[folder] = required.Value;
            }
            return result;
        }

        /// <summary>The requirement of a manifest.json (one object, or an array: the latest of its entries), or null.</summary>
        public static DateTime? ReadManifest(string manifestJson)
        {
            DateTime? latest = null;
            foreach (JsonElement entry in Entries(manifestJson))
            {
                DateTime? required = TryParse(Text(entry, "requiresInstaller"));
                if (required.HasValue && (!latest.HasValue || required > latest)) latest = required;
            }
            return latest;
        }

        private static List<JsonElement> Entries(string json)
        {
            var list = new List<JsonElement>();
            try
            {
                using (JsonDocument doc = JsonDocument.Parse(json ?? string.Empty))
                {
                    JsonElement root = doc.RootElement;
                    if (root.ValueKind == JsonValueKind.Array)
                        foreach (JsonElement e in root.EnumerateArray()) list.Add(e.Clone());
                    else if (root.ValueKind == JsonValueKind.Object)
                        list.Add(root.Clone());
                }
            }
            catch (JsonException) { }
            return list;
        }

        private static string Text(JsonElement entry, string name)
        {
            if (entry.ValueKind != JsonValueKind.Object) return null;
            foreach (JsonProperty p in entry.EnumerateObject())
                if (string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase))
                    return p.Value.ValueKind == JsonValueKind.String ? p.Value.GetString() : null;
            return null;
        }
    }
}
