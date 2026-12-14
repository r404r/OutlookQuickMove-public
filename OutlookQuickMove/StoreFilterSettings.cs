using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OutlookQuickMove
{
    internal static class StoreFilterSettings
    {
        private const string FilterFileName = "store-filter.txt";
        private const string RootFileName = "store-filter-roots.txt";
        // Older builds skip lines without four tab-separated fields.
        private const string PartialScanMarker = "#partial";
        private static readonly object RootGate = new object();

        public static bool TryLoadEnabledStoreKeys(out HashSet<string> keys)
        {
            keys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            string raw;
            if (!StateFile.TryRead(FilterFileName, out raw))
            {
                return false;
            }

            foreach (var line in raw.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var key = DecodeKey(line.Trim());
                if (!string.IsNullOrWhiteSpace(key))
                {
                    keys.Add(key);
                }
            }

            return true;
        }

        // A successfully read, empty baseline permits bootstrap. A failed read must never
        // authorize a full scan or a read-modify-write against an empty list.
        public static bool TryLoadStoreRoots(out List<StoreFilterEntry> entries, out bool incomplete)
        {
            incomplete = false;
            entries = new List<StoreFilterEntry>();
            string raw;
            if (!StateFile.TryRead(RootFileName, out raw))
            {
                return false;
            }

            foreach (var line in raw.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                if (line == PartialScanMarker)
                {
                    incomplete = true;
                    continue;
                }

                var entry = ParseEntry(line);
                if (entry == null || string.IsNullOrWhiteSpace(entry.StoreKey) || !entry.HasRootIdentity)
                {
                    QuickMoveLog.Write("Invalid store root record. Use Settings to rebuild the baseline.");
                    return false;
                }

                entries.Add(entry);
            }

            return true;
        }

        public static bool SaveSelection(StoreEnumerationResult scan, HashSet<string> previous, List<string> selected)
        {
            var allVisibleSelected = selected.Count == scan.Stores.Count;
            if (scan.Errors.Count == 0)
            {
                // Only a complete scan can establish that a subset became "all".
                return SaveEnabledStoreKeys(allVisibleSelected ? new List<string>() : selected);
            }

            var enabled = new HashSet<string>(previous, StringComparer.OrdinalIgnoreCase);
            if (previous.Count == 0)
            {
                if (allVisibleSelected)
                {
                    return true;
                }

                // Leaving "all" mode needs the previously known, currently hidden keys.
                List<StoreFilterEntry> roots;
                if (!TryLoadStoreRoots(out roots, out _))
                {
                    return false;
                }

                enabled.UnionWith(roots.Select(root => root.StoreKey));
            }

            enabled.ExceptWith(scan.Stores.Select(store => store.StoreKey));
            enabled.UnionWith(selected);
            return SaveEnabledStoreKeys(enabled);
        }

        /// <summary>
        /// Persists the enabled store keys to the per-user settings file, which is the single
        /// source of truth (it survives VSTO deployment refreshes that reset per-version
        /// application settings). Returns false (and logs) when the file could not be written so
        /// callers can warn the user instead of silently losing the selection.
        /// </summary>
        public static bool SaveEnabledStoreKeys(IEnumerable<string> storeKeys)
        {
            var encodedKeys = storeKeys == null
                ? Enumerable.Empty<string>()
                : storeKeys
                    .Where(key => !string.IsNullOrWhiteSpace(key))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .Select(EncodeKey);

            var settingsText = string.Join(Environment.NewLine, encodedKeys);

            return StateFile.TryWrite(FilterFileName, settingsText);
        }

        /// <summary>
        /// Replaces the saved root baseline with the given stores. Use only after a clean full scan;
        /// because it replaces the whole file, stores no longer present are pruned. Called with all
        /// known stores, not just the enabled subset, so the enable filter and the root baseline stay
        /// decoupled.
        /// </summary>
        public static bool SaveEnabledStoreEntries(IEnumerable<StoreCandidate> stores)
        {
            var entries = ToStoreEntries(stores);

            lock (RootGate)
            {
                return WriteStoreEntries(entries, incomplete: false);
            }
        }

        /// <summary>
        /// Adds/updates roots from a partial store scan without pruning roots that were not observed.
        /// Use this when the scan reported errors or returned stores with missing root identities.
        /// </summary>
        public static bool MergeStoreRoots(IEnumerable<StoreCandidate> stores)
        {
            return MergeRoots(ToStoreEntries(stores), partialScan: true);
        }

        /// <summary>
        /// Adds or updates (by store key) a single store's root identity in the baseline, used by
        /// the <c>StoreAdd</c> tracker to pick up a newly mounted data file without a full scan.
        /// </summary>
        public static bool MergeStoreRoot(StoreFilterEntry entry)
        {
            if (entry == null || string.IsNullOrEmpty(entry.StoreKey) || !entry.HasRootIdentity)
            {
                return false;
            }

            return MergeRoots(new[] { entry }, partialScan: false);
        }

        private static bool MergeRoots(IEnumerable<StoreFilterEntry> entries, bool partialScan)
        {
            lock (RootGate)
            {
                List<StoreFilterEntry> merged;
                bool incomplete;
                if (!TryLoadStoreRoots(out merged, out incomplete))
                {
                    return false;
                }

                foreach (var entry in entries)
                {
                    MergeEntry(merged, entry);
                }

                return WriteStoreEntries(merged, incomplete || partialScan);
            }
        }

        private static IEnumerable<StoreFilterEntry> ToStoreEntries(IEnumerable<StoreCandidate> stores)
        {
            return (stores ?? Enumerable.Empty<StoreCandidate>())
                .Where(store => store != null
                    && !string.IsNullOrWhiteSpace(store.StoreKey)
                    && store.HasRootIdentity)
                .Select(store => new StoreFilterEntry(store.StoreKey, store.DisplayName, store.RootEntryId, store.RootStoreId));
        }

        private static void MergeEntry(List<StoreFilterEntry> entries, StoreFilterEntry entry)
        {
            if (entries == null || entry == null || string.IsNullOrWhiteSpace(entry.StoreKey) || !entry.HasRootIdentity)
            {
                return;
            }

            var replaced = false;
            for (var i = entries.Count - 1; i >= 0; i--)
            {
                if (string.Equals(entries[i].StoreKey, entry.StoreKey, StringComparison.OrdinalIgnoreCase))
                {
                    if (!replaced)
                    {
                        entries[i] = entry;
                        replaced = true;
                    }
                    else
                    {
                        entries.RemoveAt(i);
                    }
                }
            }

            if (!replaced)
            {
                entries.Add(entry);
            }
        }

        /// <summary>
        /// Removes a single store's root from the baseline (strict lazy prune when a saved root is
        /// definitively not found). Returns false when nothing matched.
        /// </summary>
        public static bool RemoveStoreRoot(string storeKey)
        {
            if (string.IsNullOrEmpty(storeKey))
            {
                return false;
            }

            lock (RootGate)
            {
                List<StoreFilterEntry> entries;
                bool incomplete;
                if (!TryLoadStoreRoots(out entries, out incomplete))
                {
                    return false;
                }

                var removed = entries.RemoveAll(e => string.Equals(e.StoreKey, storeKey, StringComparison.OrdinalIgnoreCase));
                return removed > 0 && WriteStoreEntries(entries, incomplete);
            }
        }

        private static bool WriteStoreEntries(IEnumerable<StoreFilterEntry> entries, bool incomplete)
        {
            var builder = new StringBuilder();
            if (incomplete)
            {
                builder.Append(PartialScanMarker).Append('\n');
            }

            foreach (var entry in entries)
            {
                if (entry == null || string.IsNullOrWhiteSpace(entry.StoreKey) || !entry.HasRootIdentity)
                {
                    continue;
                }

                builder.Append(EncodeKey(entry.StoreKey)).Append('\t')
                    .Append(EncodeKey(entry.DisplayName)).Append('\t')
                    .Append(EncodeKey(entry.RootEntryId)).Append('\t')
                    .Append(EncodeKey(entry.RootStoreId)).Append('\n');
            }

            return StateFile.TryWrite(RootFileName, builder.ToString());
        }

        public static bool IsStoreEnabled(string storeKey, HashSet<string> enabledStoreKeys)
        {
            if (string.IsNullOrEmpty(storeKey))
            {
                return false;
            }

            return enabledStoreKeys == null
                || enabledStoreKeys.Count == 0
                || enabledStoreKeys.Contains(storeKey);
        }

        // Store keys are Base64-encoded so values containing line breaks or other delimiter
        // characters survive the line-based file format. This is encoding for safe storage, not
        // encryption: the keys are local identifiers (file paths / store IDs), not secrets.
        private static string EncodeKey(string key)
        {
            return Convert.ToBase64String(Encoding.UTF8.GetBytes(key));
        }

        private static string DecodeKey(string encodedKey)
        {
            try
            {
                return Encoding.UTF8.GetString(Convert.FromBase64String(encodedKey));
            }
            catch (FormatException)
            {
                return encodedKey;
            }
        }

        private static StoreFilterEntry ParseEntry(string line)
        {
            try
            {
                var fields = line.Split('\t');
                if (fields.Length < 4)
                {
                    return null;
                }

                return new StoreFilterEntry(
                    DecodeKey(fields[0]),
                    DecodeKey(fields[1]),
                    DecodeKey(fields[2]),
                    DecodeKey(fields[3]));
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("Failed to parse a store root filter entry.", ex);
                return null;
            }
        }
    }
}
