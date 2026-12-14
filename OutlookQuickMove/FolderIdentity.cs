using System;

namespace OutlookQuickMove
{
    // Immutable snapshot. Both moving and navigation use the same comparison.
    internal sealed class FolderIdentity
    {
        public FolderIdentity(string entryId, string storeId, string path)
        {
            EntryId = entryId ?? string.Empty;
            StoreId = storeId ?? string.Empty;
            Path = path ?? string.Empty;
            NormalizedPath = Path.Trim().TrimStart('\\');
        }

        public string EntryId { get; }
        public string StoreId { get; }
        public string Path { get; }
        private string NormalizedPath { get; }
        public string DisplayPath => string.IsNullOrWhiteSpace(Path) ? "(unknown target folder)" : Path;

        public bool Matches(FolderIdentity other)
        {
            if (other == null || (StoreId.Length > 0 && other.StoreId.Length > 0
                && !string.Equals(StoreId, other.StoreId, StringComparison.OrdinalIgnoreCase)))
            {
                return false;
            }

            if (EntryId.Length > 0 && other.EntryId.Length > 0)
            {
                return string.Equals(EntryId, other.EntryId, StringComparison.OrdinalIgnoreCase);
            }

            return NormalizedPath.Length > 0
                && string.Equals(NormalizedPath, other.NormalizedPath, StringComparison.OrdinalIgnoreCase);
        }
    }
}
