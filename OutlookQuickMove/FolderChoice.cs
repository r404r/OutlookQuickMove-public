using System;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookQuickMove
{
    internal sealed class FolderChoice
    {
        public string EntryId { get; private set; }
        public string StoreId { get; private set; }
        public MoveScope Scope { get; private set; }
        public bool IgnoreSubjectPrefixes { get; private set; }
        public bool MarkAsRead { get; private set; }
        public FolderEnumerationWarnings Warnings { get; private set; }

        private FolderChoice() { }

        public static FolderChoice Pick(Outlook.Application application, FolderPickerOptions options)
        {
            FolderEnumerationResult result;
            using (BusyCursor.Show())
            {
                result = OutlookFolderEnumerator.GetMailFolders(application);
            }

            if (result.Folders.Count == 0)
            {
                ShowEmptyFolderList(result, options.Title);
                return null;
            }

            using (var form = new FolderPickerForm(result.Folders, options, result.Warnings,
                () => OutlookFolderEnumerator.GetMailFolders(application, refresh: true)))
            {
                if (form.ShowDialog() != DialogResult.OK)
                {
                    return null;
                }

                if (string.IsNullOrEmpty(form.SelectedFolderEntryId) || string.IsNullOrEmpty(form.SelectedFolderStoreId))
                {
                    MessageBox.Show("Select a target folder.", options.Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return null;
                }

                var choice = new FolderChoice
                {
                    Scope = options.AllowExpandedMoves ? form.Scope : MoveScope.Selected,
                    IgnoreSubjectPrefixes = form.Scope == MoveScope.Subject && form.IgnoreSubjectPrefixes,
                    EntryId = form.SelectedFolderEntryId,
                    StoreId = form.SelectedFolderStoreId,
                    MarkAsRead = options.ShowMarkAsRead && form.MarkAsReadBeforeMoving,
                    Warnings = form.FolderWarnings
                };
                if (choice.Scope == MoveScope.Selected)
                {
                    choice.Remember(options, form.SelectedFolderPath);
                }
                return choice;
            }
        }

        // Both expanded modes defer writes until the user approves the preview.
        public void Remember(FolderPickerOptions options, string path)
        {
            if (options.ShowMarkAsRead) MarkAsReadSetting.Save(MarkAsRead);
            if (options.RecordFrequentUse) FrequentTargetStore.RecordUse(StoreId, EntryId, path);
        }

        private static void ShowEmptyFolderList(FolderEnumerationResult result, string title)
        {
            var message = result.Warnings.Count > 0
                ? "Could not load mail folders. Try again shortly or check the Quick Move log."
                : "No suitable mail folders were found. Open Settings to check the selected data files and save to refresh the list.";
            MessageBox.Show(message, title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        public static void AppendWarnings(StringBuilder message, FolderEnumerationWarnings warnings)
        {
            foreach (var pair in warnings.Counts.OrderByDescending(p => p.Value))
            {
                message.AppendLine("- " + FolderEnumerationWarnings.Describe(pair.Key) + ": " + pair.Value);
            }

            if (HasStoreUnreadableWarnings(warnings))
            {
                message.AppendLine(StoreRetryHint);
            }

            message.AppendLine("Details are in the log: %TEMP%\\OutlookQuickMove.log");
        }

        // Shown when one or more data files could not be read. Rebuilding the list binds every data
        // file, which can transiently fail when Outlook is busy (e.g. still mounting stores at
        // startup), so a retry often succeeds.
        private const string StoreRetryHint =
            "Tip: if Outlook is busy, press Refresh in the dialog (or reopen Settings) again in a minute.";

        private static bool HasStoreUnreadableWarnings(FolderEnumerationWarnings folderWarnings)
        {
            int count;
            return folderWarnings != null
                && folderWarnings.Counts.TryGetValue(FolderWarningKind.StoreUnreadable, out count)
                && count > 0;
        }
    }
}
