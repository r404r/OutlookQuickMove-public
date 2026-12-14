using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookQuickMove
{
    internal static class UndoService
    {
        public static void Execute(Outlook.Application application, Action undoChanged)
        {
            List<UndoEntry> history;
            if (!UndoStore.TryLoadHistory(out history))
            {
                MessageBox.Show("Could not read undo history. Check the Quick Move log.", "Quick Move",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (history.Count == 0)
            {
                MessageBox.Show("There are no Quick Move actions to undo.", "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            List<UndoEntry> selected;
            bool clearAll;
            using (var form = new UndoHistoryForm(history))
            {
                if (form.ShowDialog() != DialogResult.OK)
                {
                    return;
                }

                selected = form.SelectedEntries;
                clearAll = form.ClearAllRequested;
            }

            if (clearAll)
            {
                if (!UndoStore.Save(new List<UndoEntry>()))
                {
                    MessageBox.Show("Could not clear undo history.", "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                undoChanged();
                return;
            }

            if (selected == null || selected.Count == 0)
            {
                return;
            }

            using (BusyCursor.Show())
            {
                RestoreEntries(application, history, selected, undoChanged);
            }
        }

        private static void RestoreEntries(Outlook.Application application, List<UndoEntry> history, List<UndoEntry> selected, Action undoChanged)
        {
            Outlook.NameSpace session = null;
            var restored = 0;
            var readStateFailures = 0;
            var notFound = 0;
            var failed = 0;

            // Keys to drop from history: successfully undone, plus entries whose item no longer
            // exists (they can never be undone, so keeping them just clutters the list). Entries
            // that failed for other reasons are kept so the user can retry.
            var keysToDrop = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            try
            {
                session = application.Session;
                foreach (var entry in selected)
                {
                    switch (RestoreOne(session, entry))
                    {
                        case RestoreOutcome.Restored:
                            restored++;
                            keysToDrop.Add(entry.Key);
                            break;
                        case RestoreOutcome.MovedOnly:
                            readStateFailures++;
                            keysToDrop.Add(entry.Key);
                            break;
                        case RestoreOutcome.NotFound:
                            notFound++;
                            keysToDrop.Add(entry.Key);
                            break;
                        default:
                            failed++;
                            break;
                    }
                }
            }
            finally
            {
                ComUtil.Release(session);
            }

            var remaining = history.Where(e => !keysToDrop.Contains(e.Key)).ToList();
            var saved = keysToDrop.Count == 0 || UndoStore.Save(remaining);
            undoChanged();

            ShowUndoSummary(restored, notFound, failed, readStateFailures, saved);
        }

        private static RestoreOutcome RestoreOne(Outlook.NameSpace session, UndoEntry entry)
        {
            object item = null;
            Outlook.MAPIFolder sourceFolder = null;
            object movedBack = null;
            try
            {
                try
                {
                    item = session.GetItemFromID(entry.MovedEntryId, entry.MovedStoreId);
                }
                catch (Exception ex)
                {
                    if (ComUtil.IsMapiNotFound(ex))
                    {
                        QuickMoveLog.Write("undo: moved item no longer found for '" + entry.Subject + "'.", ex);
                        return RestoreOutcome.NotFound;
                    }

                    QuickMoveLog.Write("undo: lookup failed, keeping history for '" + entry.Subject + "'.", ex);
                    return RestoreOutcome.Failed;
                }

                var mail = item as Outlook.MailItem;
                if (mail == null)
                {
                    QuickMoveLog.Write("undo: lookup did not return a mail item for '" + entry.Subject + "'.");
                    return RestoreOutcome.Failed;
                }

                try
                {
                    sourceFolder = session.GetFolderFromID(entry.SourceFolderEntryId, entry.SourceFolderStoreId);
                }
                catch (Exception ex)
                {
                    QuickMoveLog.Write("undo: original folder no longer available for '" + entry.Subject + "'.", ex);
                    return RestoreOutcome.Failed;
                }

                if (sourceFolder == null)
                {
                    return RestoreOutcome.Failed;
                }

                movedBack = mail.Move(sourceFolder);
                var restoredMail = movedBack as Outlook.MailItem;
                if (restoredMail == null || !entry.OriginalUnRead.HasValue)
                {
                    QuickMoveLog.Write("undo: cannot restore original read state after moving back.");
                    return RestoreOutcome.MovedOnly;
                }

                try
                {
                    restoredMail.UnRead = entry.OriginalUnRead.Value;
                    restoredMail.Save();
                }
                catch (Exception ex)
                {
                    QuickMoveLog.Write("undo: failed to restore read state for '" + entry.Subject + "'.", ex);
                    return RestoreOutcome.MovedOnly;
                }

                return RestoreOutcome.Restored;
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("undo: failed to move '" + entry.Subject + "' back.", ex);
                return RestoreOutcome.Failed;
            }
            finally
            {
                // 'mail'/'restoredMail' alias 'item'/'movedBack', so release only the originals to
                // avoid over-releasing the same RCW.
                ComUtil.Release(movedBack);
                ComUtil.Release(sourceFolder);
                ComUtil.Release(item);
            }
        }

        private static void ShowUndoSummary(int restored, int notFound, int failed, int movedOnly, bool saved)
        {
            if (saved && notFound == 0 && failed == 0 && movedOnly == 0)
            {
                MessageBox.Show("Moved " + restored + " item(s) back to the original folder(s).", "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var message = new StringBuilder();
            message.AppendLine("Undo summary:");
            message.AppendLine("Restored: " + restored);
            if (!saved)
            {
                message.AppendLine("Could not update undo history. Check the items before retrying.");
            }

            if (movedOnly > 0)
            {
                message.AppendLine("Moved back but could not restore read state: " + movedOnly);
            }

            if (notFound > 0)
            {
                message.AppendLine("No longer found: " + notFound);
            }

            if (failed > 0)
            {
                message.AppendLine("Could not be restored (kept in history): " + failed);
            }

            MessageBox.Show(message.ToString(), "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private enum RestoreOutcome
        {
            Restored,
            MovedOnly,
            NotFound,
            Failed
        }
    }
}
