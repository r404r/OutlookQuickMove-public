using System;
using System.Collections.Generic;
using System.Text;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookQuickMove
{
    // One invocation owns one undo batch. No Outlook objects are stored here.
    internal sealed class MoveBatch
    {
        private readonly string batchId = Guid.NewGuid().ToString("N");
        private readonly List<UndoEntry> undoEntries = new List<UndoEntry>();
        private readonly List<string> skippedSameFolder = new List<string>();
        private readonly List<string> failures = new List<string>();
        private readonly FolderIdentity targetIdentity;
        private readonly FolderChoice choice;
        private int moved;
        private int readBeforeFailure;
        private int changed;

        public MoveBatch(FolderChoice choice, FolderIdentity targetIdentity)
        {
            this.choice = choice;
            this.targetIdentity = targetIdentity;
        }

        public void MoveListed(Outlook.NameSpace session, Outlook.MAPIFolder targetFolder, ConversationItem approved)
        {
            object item = null;
            try
            {
                item = session.GetItemFromID(approved.EntryId, approved.StoreId);
                var mail = item as Outlook.MailItem;
                if (mail == null || !ConversationPlanner.Eligible(mail))
                {
                    changed++;
                    return;
                }
                Move(mail, targetFolder, approved);
            }
            catch (Exception ex)
            {
                failures.Add(approved.Subject);
                QuickMoveLog.Write("Quick Move: cannot reopen a listed message.", ex);
            }
            finally
            {
                ComUtil.Release(item);
            }
        }

        public void Move(Outlook.MailItem mail, Outlook.MAPIFolder targetFolder, ConversationItem approved = null)
        {
            var subject = OutlookMail.GetMailSubject(mail);
            object movedItem = null;
            bool marked = false;
            bool completed = false;
            try
            {
                var source = OutlookMail.CaptureSource(mail, subject);
                if (approved != null && (!approved.IsSameItem(mail.EntryID, source) || !approved.Source.Matches(source)
                    || (choice.Scope == MoveScope.Subject && !string.Equals(subject, approved.Subject, StringComparison.Ordinal))))
                {
                    changed++;
                    return;
                }
                if (source.Matches(targetIdentity))
                {
                    skippedSameFolder.Add(subject);
                    return;
                }

                var originalUnRead = GetUnRead(mail);
                if (choice.MarkAsRead)
                {
                    mail.UnRead = false;
                    mail.Save();
                    marked = originalUnRead == true;
                }

                movedItem = mail.Move(targetFolder);
                completed = true;
                moved++;
                var entry = new UndoEntry(DateTime.UtcNow, GetMovedEntryId(movedItem), choice.StoreId,
                    source.EntryId, source.StoreId, source.Path, targetIdentity.DisplayPath,
                    originalUnRead, subject, batchId);
                if (entry.HasUndoIdentity) undoEntries.Add(entry);
                else QuickMoveLog.Write("Moved a message without sufficient IDs for undo.");
            }
            catch (Exception ex)
            {
                if (completed)
                {
                    QuickMoveLog.Write("Cannot record the moved message for undo.", ex);
                    return;
                }
                if (marked) readBeforeFailure++;
                failures.Add(subject);
                QuickMoveLog.Write("Failed to move a message.", ex);
            }
            finally
            {
                ComUtil.Release(movedItem);
            }
        }

        public void Finish(Action undoChanged, bool stopped, int skippedNonMail = 0, int unavailable = 0)
        {
            var historySaved = UndoStore.Append(undoEntries);
            if (undoEntries.Count > 0) undoChanged();
            LogSameFolderSkips(skippedSameFolder, targetIdentity);
            var folderWarnings = choice.Warnings;
            var missingUndo = moved - undoEntries.Count;
            var warningCount = folderWarnings == null ? 0 : folderWarnings.Count;
            if (!stopped && changed == 0 && unavailable == 0 && missingUndo == 0
                && historySaved && skippedNonMail == 0 && skippedSameFolder.Count == 0 && failures.Count == 0 && warningCount == 0)
            {
                return;
            }

            var message = new StringBuilder();
            message.AppendLine("Quick Move summary:");
            message.AppendLine("Moved: " + moved);

            if (stopped) message.AppendLine("Stopped. Completed moves have been kept.");
            if (unavailable > 0) message.AppendLine("Unavailable selections: " + unavailable);
            if (changed > 0) message.AppendLine("Skipped changed or missing messages: " + changed);
            if (readBeforeFailure > 0) message.AppendLine("Marked as read but could not move: " + readBeforeFailure);
            if (missingUndo > 0) message.AppendLine("Moved without an undo identity: " + missingUndo);

            if (!historySaved)
            {
                message.AppendLine("Undo history could not be saved for this move. Check the Quick Move log.");
            }

            if (skippedNonMail > 0)
            {
                message.AppendLine("Skipped non-mail items: " + skippedNonMail);
            }

            if (skippedSameFolder.Count > 0)
            {
                message.AppendLine("Skipped because source and target folder are the same: " + skippedSameFolder.Count);
                foreach (var subject in skippedSameFolder.GetRange(0, Math.Min(5, skippedSameFolder.Count)))
                {
                    message.AppendLine("- " + subject);
                }
            }

            if (failures.Count > 0)
            {
                message.AppendLine("Failed to move: " + failures.Count);
                foreach (var subject in failures.GetRange(0, Math.Min(5, failures.Count)))
                {
                    message.AppendLine("- " + subject);
                }
            }

            if (warningCount > 0)
            {
                message.AppendLine("Folder enumeration warnings: " + warningCount);
                FolderChoice.AppendWarnings(message, folderWarnings);
            }

            MessageBox.Show(message.ToString(), "Quick Move", MessageBoxButtons.OK, !historySaved || missingUndo > 0 || changed > 0 || failures.Count > 0 || skippedSameFolder.Count > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
        }

        private static bool? GetUnRead(Outlook.MailItem mail)
        {
            try
            {
                return mail.UnRead;
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("failed to read mail read state.", ex);
                return null;
            }
        }

        private static string GetMovedEntryId(object movedItem)
        {
            try
            {
                var mail = movedItem as Outlook.MailItem;
                return mail == null ? string.Empty : mail.EntryID;
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("failed to read moved item entry id.", ex);
                return string.Empty;
            }
        }

        private static void LogSameFolderSkips(List<string> skippedSameFolder, FolderIdentity targetIdentity)
        {
            if (skippedSameFolder.Count == 0)
            {
                return;
            }

            var sampleSubjects = skippedSameFolder.GetRange(0, Math.Min(5, skippedSameFolder.Count));
            var suffix = skippedSameFolder.Count > sampleSubjects.Count ? "; ..." : string.Empty;
            QuickMoveLog.Write("skipped " + skippedSameFolder.Count + " item(s) because source and target folders are the same: "
                + targetIdentity.DisplayPath + ". Subjects: " + string.Join("; ", sampleSubjects) + suffix);
        }
    }
}
