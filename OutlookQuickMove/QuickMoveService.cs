using System;
using System.Collections.Generic;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookQuickMove
{
    internal static class QuickMoveService
    {
        public static void Execute(Outlook.Application application, Action undoChanged)
        {
            var selectedMail = new List<Outlook.MailItem>();
            try
            {
                int skippedNonMail, unavailable;
                if (!ReadSelection(application, selectedMail, out skippedNonMail, out unavailable)) return;
                if (selectedMail.Count == 0)
                {
                    MessageBox.Show("No readable mail items in this selection.", "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                var choice = FolderChoice.Pick(application, FolderPickerOptions.ForQuickMove());
                if (choice == null) return;

                Outlook.NameSpace session = null;
                try
                {
                    session = application.Session;
                    if (choice.Scope == MoveScope.Selected)
                    {
                        MoveSelected(session, selectedMail, choice, skippedNonMail, unavailable, undoChanged);
                        return;
                    }

                    SubjectMatch subjects = null;
                    if (choice.Scope == MoveScope.Subject)
                    {
                        subjects = SubjectMatch.ForCurrentFolder(application, choice.IgnoreSubjectPrefixes);
                        if (subjects == null)
                        {
                            MessageBox.Show("Cannot identify the current folder. Open a mail folder and try again.",
                                "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                        }
                    }
                    MoveWithPreview(session, selectedMail, choice, skippedNonMail, unavailable, undoChanged, subjects);
                }
                finally
                {
                    ComUtil.Release(session);
                }
            }
            finally
            {
                ReleaseSelection(selectedMail);
            }
        }

        private static bool ReadSelection(Outlook.Application application, List<Outlook.MailItem> selectedMail,
            out int skippedNonMail, out int unavailable)
        {
            Outlook.Explorer explorer = null;
            Outlook.Selection selection = null;
            skippedNonMail = 0;
            unavailable = 0;

            try
            {
                explorer = application.ActiveExplorer();
                if (explorer == null)
                {
                    MessageBox.Show("No active Outlook explorer window is available.", "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return false;
                }

                selection = explorer.Selection;
                if (selection == null || selection.Count == 0)
                {
                    MessageBox.Show("Select one or more messages. Expand a conversation and select a message inside it if needed.", "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return false;
                }

                for (int i = selection.Count; i >= 1; i--)
                {
                    object item = null;
                    try
                    {
                        item = selection[i];
                        var mail = item as Outlook.MailItem;
                        if (mail == null) skippedNonMail++;
                        else
                        {
                            selectedMail.Add(mail);
                            item = null; // ReleaseSelection owns this reference.
                        }
                    }
                    catch (Exception ex)
                    {
                        unavailable++;
                        QuickMoveLog.Write("Failed to read selected item at index " + i + ".", ex);
                    }
                    finally
                    {
                        ComUtil.Release(item);
                    }
                }
            }
            finally
            {
                ComUtil.Release(selection);
                ComUtil.Release(explorer);
            }
            return true;
        }

        private static void ReleaseSelection(List<Outlook.MailItem> selected)
        {
            foreach (var mail in selected) ComUtil.Release(mail);
            selected.Clear();
        }

        private static Outlook.MAPIFolder Resolve(Outlook.NameSpace session, FolderChoice choice)
        {
            try
            {
                var folder = session.GetFolderFromID(choice.EntryId, choice.StoreId);
                if (folder != null) return folder;
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("Failed to resolve target folder.", ex);
            }
            TargetUnavailable();
            return null;
        }

        private static void TargetUnavailable()
        {
            MessageBox.Show("The destination has changed or is unavailable. Refresh the folder list and try again.",
                "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private static void MoveSelected(Outlook.NameSpace session, List<Outlook.MailItem> selected,
            FolderChoice choice, int nonMail, int unavailable, Action undoChanged)
        {
            Outlook.MAPIFolder folder = null;
            try
            {
                folder = Resolve(session, choice);
                if (folder == null) return;
                var batch = new MoveBatch(choice, OutlookMail.ReadFolder(folder));
                foreach (var mail in selected) batch.Move(mail, folder);
                batch.Finish(undoChanged, false, nonMail, unavailable);
            }
            finally
            {
                ComUtil.Release(folder);
            }
        }

        private static FolderIdentity CheckDestination(Outlook.MAPIFolder folder, FolderChoice choice)
        {
            var identity = OutlookMail.ReadFolder(folder);
            if (!string.IsNullOrWhiteSpace(identity.Path)
                && string.Equals(identity.StoreId, choice.StoreId, StringComparison.OrdinalIgnoreCase)
                && string.Equals(identity.EntryId, choice.EntryId, StringComparison.OrdinalIgnoreCase))
                return identity;

            TargetUnavailable();
            return null;
        }

        private static void MoveWithPreview(Outlook.NameSpace session, List<Outlook.MailItem> selected,
            FolderChoice choice, int nonMail, int unavailable, Action undoChanged, SubjectMatch subjects)
        {
            Outlook.MAPIFolder folder = null;
            FolderIdentity destination;
            try
            {
                folder = Resolve(session, choice);
                if (folder == null) return;
                destination = CheckDestination(folder, choice);
                if (destination == null) return;
            }
            finally
            {
                ComUtil.Release(folder);
            }

            var planner = new ConversationPlanner(destination, choice.MarkAsRead, nonMail, unavailable, subjects);
            var title = subjects == null ? "Reading conversations" : "Matching subjects";
            if (!ConversationProgressForm.Run(title, Prepare(session, selected, planner))) return;
            var plan = planner.Plan;
            if (!ConversationPreviewForm.Confirm(plan) || plan.Items.Count == 0) return;

            folder = null;
            try
            {
                folder = Resolve(session, choice);
                if (folder == null) return;
                var current = CheckDestination(folder, choice);
                if (current == null) return;
                if (!string.Equals(destination.Path, current.Path, StringComparison.Ordinal))
                {
                    TargetUnavailable();
                    return;
                }

                choice.Remember(FolderPickerOptions.ForQuickMove(), current.Path);
                var batch = new MoveBatch(choice, current);
                bool completed = false;
                try
                {
                    completed = ConversationProgressForm.Run("Moving listed messages", MoveListed(session, folder, plan, batch));
                }
                finally
                {
                    batch.Finish(undoChanged, !completed);
                }
            }
            finally
            {
                ComUtil.Release(folder);
            }
        }

        private static IEnumerable<string> Prepare(Outlook.NameSpace session, List<Outlook.MailItem> selected,
            ConversationPlanner planner)
        {
            try
            {
                for (int i = 0; i < selected.Count; i++)
                {
                    planner.AddSelection(selected[i]);
                    yield return "Reading selected messages " + (i + 1) + " / " + selected.Count;
                }
            }
            finally
            {
                ReleaseSelection(selected);
            }
            foreach (var status in planner.Inspect(session)) yield return status;
        }

        private static IEnumerable<string> MoveListed(Outlook.NameSpace session, Outlook.MAPIFolder folder,
            ConversationPlan plan, MoveBatch batch)
        {
            for (int i = 0; i < plan.Items.Count; i++)
            {
                batch.MoveListed(session, folder, plan.Items[i]);
                yield return "Processed " + (i + 1) + " / " + plan.Items.Count;
            }
        }
    }
}
