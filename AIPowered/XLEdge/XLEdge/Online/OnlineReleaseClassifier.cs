using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using XLEdge.Contracts;
using XLEdge.Shared;

namespace XLEdge.Online
{
    /// <summary>Result of the post-login check (<see cref="OnlineReleaseClassifier.Decide"/>).</summary>
    internal sealed class UpdateCheckResult
    {
        public OnlineReleaseRow Reload;
        public bool NeedsInstaller;
        public DateTime? RequiredInstaller;
    }

    /// <summary>
    /// The reload picker's Online list from the server's index and this machine's release history (GLSense's
    /// OnlineReleaseClassifier, XLEdge-named): loaded, already downloaded or new; newest first; the newest new one ticked.
    /// </summary>
    internal static class OnlineReleaseClassifier
    {
        /// <param name="requiredInstallers">
        /// OISR-23149: folderName -> the MSI date each release needs (<see cref="InstallerRequirement.ReadIndex"/>); null = none.
        /// A release needing a later MSI than <paramref name="installedInstaller"/> is marked before the newest new one is ticked.
        /// </param>
        public static List<OnlineReleaseRow> Classify(IEnumerable<VersionInfo> serverEntries, IReadOnlyList<ReleaseEntry> localEntries,
                                                      string currentVersion, string currentReleaseDate,
                                                      IReadOnlyDictionary<string, DateTime> requiredInstallers = null, DateTime installedInstaller = default)
        {
            var rows = new List<OnlineReleaseRow>();
            if (serverEntries == null) return rows;
            localEntries = localEntries ?? new List<ReleaseEntry>();
            foreach (VersionInfo entry in serverEntries)
            {
                if (entry == null || string.IsNullOrWhiteSpace(entry.Version)) continue;
                bool loaded = Same(entry.Version, currentVersion) && Same(entry.ReleaseDate, currentReleaseDate);
                bool downloaded = !loaded && localEntries.Any(l => l != null && Same(l.Version, entry.Version) && Same(l.ReleaseDate, entry.ReleaseDate));
                DateTime? requiredInstaller = null;
                if (!loaded && !downloaded && entry.FolderName != null && requiredInstallers != null &&
                    requiredInstallers.TryGetValue(entry.FolderName, out DateTime required) && required > installedInstaller)
                    requiredInstaller = required;
                rows.Add(new OnlineReleaseRow
                {
                    Version = entry.Version, ReleaseDate = entry.ReleaseDate, Mandatory = entry.Mandatory, FolderName = entry.FolderName,
                    FileName = entry.FileName, Checksum = entry.Checksum,
                    IsCurrentlyLoaded = loaded, IsAlreadyDownloaded = downloaded,
                    RequiredInstaller = requiredInstaller,
                    NeedsNewerInstall = !loaded && !downloaded &&
                        (requiredInstaller.HasValue || XLEdge.Loader.Core.ContractCompatibility.RefusalReason(entry.ContractVersion) != null),
                });
            }
            rows = rows.OrderByDescending(r => ReleaseDateOrMin(r.ReleaseDate)).ToList();
            OnlineReleaseRow newestNew = rows.FirstOrDefault(r => r.IsSelectable);
            if (newestNew != null) newestNew.IsChecked = true;
            return rows;
        }

        /// <summary>
        /// The post-login decision over classified rows (OISR-23149): when any release newer than <paramref name="loaded"/> needs a
        /// newer XLEdge install, no reload is offered - the user installs the new MSI (RequiredInstaller = the latest MSI date
        /// needed, null when only the contract version says so). Otherwise Reload = the newest newer release, or null.
        /// </summary>
        public static UpdateCheckResult Decide(IEnumerable<OnlineReleaseRow> rows, DateTime loaded)
        {
            List<OnlineReleaseRow> newer = (rows ?? Enumerable.Empty<OnlineReleaseRow>())
                .Where(r => !r.IsCurrentlyLoaded && !string.IsNullOrEmpty(r.FolderName) && ReleaseDateOrMin(r.ReleaseDate) > loaded)
                .ToList();
            List<OnlineReleaseRow> needsInstall = newer.Where(r => r.NeedsNewerInstall).ToList();
            if (needsInstall.Count > 0)
                return new UpdateCheckResult
                {
                    NeedsInstaller = true,
                    RequiredInstaller = needsInstall.Where(r => r.RequiredInstaller.HasValue).Select(r => r.RequiredInstaller).Max(),
                };
            return new UpdateCheckResult { Reload = newer.OrderByDescending(r => ReleaseDateOrMin(r.ReleaseDate)).FirstOrDefault() };
        }

        /// <summary>Newest/oldest is decided by the release date in one place (the list order and which release loads).</summary>
        public static DateTime ReleaseDateOrMin(string releaseDate) =>
            DateTime.TryParse(releaseDate, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date) ? date : DateTime.MinValue;

        private static bool Same(string a, string b) => string.Equals((a ?? "").Trim(), (b ?? "").Trim(), StringComparison.OrdinalIgnoreCase);
    }
}
