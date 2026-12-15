using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OutlookQuickMove
{
    /// <summary>
    /// Persists the recent Quick Move history so moves can be undone, plus the configurable cap on
    /// how many moved items are remembered. The cap bounds the stored history by recency (newest
    /// kept, oldest evicted) and is applied only when recording; reads return whatever is stored so
    /// turning the feature off (cap 0) stops new recording but keeps existing history undoable until
    /// it is cleared. Single source of truth is the per-user data folder, so the history survives
    /// Outlook restarts and VSTO deployment refreshes. All operations are best-effort: failures are
    /// logged and never thrown so they cannot disrupt a move or an undo.
    /// </summary>
    internal static class UndoStore
    {
        public const int DefaultMaxCount = 50;
        public const int MaxAllowedCount = 500;

        private const string ListFileName = "undo-history.txt";
        private const string MaxFileName = "undo-max.txt";

        public static bool TryGetMaxCount(out int count)
        {
            return StateFile.TryReadCap(MaxFileName, DefaultMaxCount, MaxAllowedCount, out count);
        }

        public static bool SaveMaxCount(int maxCount)
        {
            return StateFile.TryWrite(MaxFileName, Math.Max(0, Math.Min(maxCount, MaxAllowedCount)).ToString());
        }

        /// <summary>The full stored history, newest first. Drives the Undo dialog.</summary>
        public static List<UndoEntry> LoadAll()
        {
            List<UndoEntry> history;
            TryLoadHistory(out history);
            return history;
        }

        /// <summary>Whether any undo history exists. Drives the ribbon button's enabled state.</summary>
        public static bool HasAny()
        {
            bool available;
            return TryHasAny(out available) && available;
        }

        internal static bool TryHasAny(out bool available)
        {
            // Validate the entire file as before, but the Ribbon needs no ordering or trimming.
            List<UndoEntry> records;
            var ok = StateFile.TryReadRecords(ListFileName, ParseLine, out records);
            available = ok && records.Count != 0;
            return ok;
        }

        /// <summary>
        /// Records the items moved by one Quick Move action, trimming the stored history to the
        /// current cap (oldest evicted). No-op when the feature is off (cap 0) or nothing has the
        /// identity needed to undo; existing history is preserved either way.
        /// </summary>
        public static bool Append(IEnumerable<UndoEntry> entries)
        {
            var toAdd = (entries ?? Enumerable.Empty<UndoEntry>()).Where(e => e != null && e.HasUndoIdentity).ToList();
            if (toAdd.Count == 0)
            {
                return true;
            }

            int cap;
            List<UndoEntry> history;
            if (!TryGetMaxCount(out cap))
            {
                return false;
            }

            if (cap == 0)
            {
                return true;
            }

            if (!TryLoadHistory(out history))
            {
                return false;
            }

            history.AddRange(toAdd);
            return SaveList(SortAndTrim(history, cap));
        }

        /// <summary>
        /// Replaces the stored history with the given set (used after a rollback removes the
        /// undone entries, or when the user clears history), bounded only by the safety cap so a
        /// smaller display cap never silently discards still-undoable entries.
        /// </summary>
        public static bool Save(IEnumerable<UndoEntry> entries)
        {
            var list = entries == null ? new List<UndoEntry>() : entries.ToList();
            return SaveList(SortAndTrim(list, MaxAllowedCount));
        }

        private static List<UndoEntry> SortAndTrim(List<UndoEntry> list, int max)
        {
            var ordered = list
                .OrderByDescending(e => e.MovedAtUtc)
                .ThenBy(e => e.Subject, StringComparer.OrdinalIgnoreCase)
                .ToList();

            if (max >= 0 && ordered.Count > max)
            {
                ordered = ordered.GetRange(0, max);
            }

            return ordered;
        }

        public static bool TryLoadHistory(out List<UndoEntry> history)
        {
            List<UndoEntry> records;
            var ok = StateFile.TryReadRecords(ListFileName, ParseLine, out records);
            history = SortAndTrim(records, MaxAllowedCount);
            return ok;
        }

        private static UndoEntry ParseLine(string line)
        {
            try
            {
                var fields = line.Split('\t');
                if (fields.Length < 9)
                {
                    return null;
                }

                if (!long.TryParse(fields[0], out var ticks) || !int.TryParse(fields[1], out var unread)
                    || unread < -1 || unread > 1)
                {
                    return null;
                }

                var movedEntryId = Decode(fields[2]);
                var movedStoreId = Decode(fields[3]);
                var sourceEntryId = Decode(fields[4]);
                var sourceStoreId = Decode(fields[5]);
                var sourcePath = Decode(fields[6]);
                var targetPath = Decode(fields[7]);
                var subject = Decode(fields[8]);
                var batchId = fields.Length >= 10 ? Decode(fields[9]) : string.Empty;

                if (string.IsNullOrEmpty(movedEntryId) || string.IsNullOrEmpty(movedStoreId))
                {
                    return null;
                }

                return new UndoEntry(
                    new DateTime(ticks, DateTimeKind.Utc),
                    movedEntryId,
                    movedStoreId,
                    sourceEntryId,
                    sourceStoreId,
                    sourcePath,
                    targetPath,
                    unread == -1 ? (bool?)null : unread == 1,
                    subject,
                    batchId);
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("Failed to parse an undo-history record.", ex);
                return null;
            }
        }

        private static bool SaveList(List<UndoEntry> list)
        {
            try
            {
                var builder = new StringBuilder();
                foreach (var entry in list)
                {
                    builder.Append(entry.MovedAtUtc.Ticks).Append('\t')
                        .Append(entry.OriginalUnRead.HasValue ? (entry.OriginalUnRead.Value ? 1 : 0) : -1).Append('\t')
                        .Append(Encode(entry.MovedEntryId)).Append('\t')
                        .Append(Encode(entry.MovedStoreId)).Append('\t')
                        .Append(Encode(entry.SourceFolderEntryId)).Append('\t')
                        .Append(Encode(entry.SourceFolderStoreId)).Append('\t')
                        .Append(Encode(entry.SourceFolderPath)).Append('\t')
                        .Append(Encode(entry.TargetFolderPath)).Append('\t')
                        .Append(Encode(entry.Subject)).Append('\t')
                        .Append(Encode(entry.BatchId))
                        .Append('\n');
                }

                return StateFile.TryWrite(ListFileName, builder.ToString());
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("Failed to save undo history.", ex);
                return false;
            }
        }

        private static string Encode(string value)
        {
            return Convert.ToBase64String(Encoding.UTF8.GetBytes(value ?? string.Empty));
        }

        private static string Decode(string value)
        {
            return Encoding.UTF8.GetString(Convert.FromBase64String(value));
        }
    }
}
