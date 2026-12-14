using System;

namespace OutlookQuickMove
{
    /// <summary>
    /// Persists the "Mark as read before moving" checkbox so its state survives closing the
    /// dialog and restarting Outlook. Stored next to the store filter in the per-user data
    /// folder. Best-effort: any failure is logged and the default (false) is used.
    /// </summary>
    internal static class MarkAsReadSetting
    {
        private const string FileName = "mark-as-read.txt";

        public static bool Load()
        {
            string raw;
            if (!StateFile.TryRead(FileName, out raw))
            {
                return false;
            }

            raw = raw.Trim();
            return raw == "1" || string.Equals(raw, "true", StringComparison.OrdinalIgnoreCase);
        }

        public static void Save(bool markAsRead)
        {
            StateFile.TryWrite(FileName, markAsRead ? "1" : "0");
        }
    }
}
