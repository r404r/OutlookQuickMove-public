using System;
using System.Text;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookQuickMove
{
    internal static class FolderNavigationService
    {
        public static void GoToFolder(Outlook.Application application)
        {
            Outlook.Explorer explorer = null;
            try
            {
                explorer = application.ActiveExplorer();
                if (explorer == null)
                {
                    MessageBox.Show("No active Outlook explorer window is available.", "Go to Folder", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                var choice = FolderChoice.Pick(application, FolderPickerOptions.ForGoToFolder());
                if (choice == null)
                {
                    return;
                }

                ShowGoToFolderEnumerationWarnings(choice.Warnings);
                NavigateToFolder(application, explorer, choice.EntryId, choice.StoreId);
            }
            finally
            {
                ComUtil.Release(explorer);
            }
        }

        public static void GoToSelectedMailFolder(Outlook.Application application)
        {
            const string title = "Go to Mail Folder";

            Outlook.Explorer explorer = null;
            Outlook.Selection selection = null;
            Outlook.MailItem selectedMail = null;

            try
            {
                explorer = application.ActiveExplorer();
                if (explorer == null)
                {
                    MessageBox.Show("No active Outlook explorer window is available.", title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                selection = explorer.Selection;
                if (selection == null || selection.Count == 0)
                {
                    MessageBox.Show("Select a mail item before using Go to Mail Folder.", title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                if (selection.Count > 1)
                {
                    var result = MessageBox.Show(
                        "Multiple items are selected. Go to Mail Folder will jump to the folder of the first mail item in the current selection. Continue?",
                        title,
                        MessageBoxButtons.OKCancel,
                        MessageBoxIcon.Warning);
                    if (result != DialogResult.OK)
                    {
                        return;
                    }
                }

                for (int i = 1; i <= selection.Count; i++)
                {
                    object selectedItem = null;
                    try
                    {
                        selectedItem = selection[i];
                    }
                    catch (Exception ex)
                    {
                        QuickMoveLog.Write("go to mail folder: failed to read selected item at index " + i + ".", ex);
                        continue;
                    }

                    selectedMail = selectedItem as Outlook.MailItem;
                    if (selectedMail != null)
                    {
                        break;
                    }

                    ComUtil.Release(selectedItem);
                }

                if (selectedMail == null)
                {
                    MessageBox.Show("The current selection does not contain a mail item.", title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                var subject = OutlookMail.GetMailSubject(selectedMail);
                var source = OutlookMail.CaptureSource(selectedMail, subject);
                if (string.IsNullOrEmpty(source.EntryId) || string.IsNullOrEmpty(source.StoreId))
                {
                    QuickMoveLog.Write("go to mail folder: could not determine source folder for '" + subject + "'.");
                    MessageBox.Show("Could not determine the selected mail item's folder. Check the Quick Move log for details.", title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (IsCurrentFolder(explorer, source))
                {
                    var folderPath = string.IsNullOrWhiteSpace(source.Path) ? "(unknown folder)" : source.Path;
                    MessageBox.Show("Already in this folder:" + Environment.NewLine + folderPath, title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                NavigateToFolder(application, explorer, source.EntryId, source.StoreId, title, "go to mail folder");
            }
            finally
            {
                ComUtil.Release(selectedMail);
                ComUtil.Release(selection);
                ComUtil.Release(explorer);
            }
        }

        private static void ShowGoToFolderEnumerationWarnings(FolderEnumerationWarnings folderWarnings)
        {
            if (folderWarnings == null || folderWarnings.Count == 0)
            {
                return;
            }

            var message = new StringBuilder();
            message.AppendLine("Some folders could not be read, so the list may be incomplete (" + folderWarnings.Count + "):");
            FolderChoice.AppendWarnings(message, folderWarnings);

            MessageBox.Show(message.ToString(), "Go to Folder", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private static void NavigateToFolder(Outlook.Application application, Outlook.Explorer explorer, string targetEntryId, string targetStoreId)
        {
            NavigateToFolder(application, explorer, targetEntryId, targetStoreId, "Go to Folder", "go to folder");
        }

        private static void NavigateToFolder(Outlook.Application application, Outlook.Explorer explorer, string targetEntryId, string targetStoreId, string title, string logPrefix)
        {
            Outlook.NameSpace session = null;
            Outlook.MAPIFolder targetFolder = null;
            try
            {
                try
                {
                    session = application.Session;
                    targetFolder = session.GetFolderFromID(targetEntryId, targetStoreId);
                }
                catch (Exception ex)
                {
                    QuickMoveLog.Write(logPrefix + ": failed to resolve target folder.", ex);
                    MessageBox.Show("The selected folder is no longer available. It may have been moved, renamed, or deleted.", title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (targetFolder == null)
                {
                    MessageBox.Show("Select a folder to go to.", title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                try
                {
                    explorer.CurrentFolder = targetFolder;
                    explorer.Activate();
                }
                catch (Exception ex)
                {
                    QuickMoveLog.Write(logPrefix + ": failed to navigate to the selected folder.", ex);
                    MessageBox.Show("Could not switch to the selected folder. Check the Quick Move log for details.", title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            finally
            {
                ComUtil.Release(targetFolder);
                ComUtil.Release(session);
            }
        }

        private static bool IsCurrentFolder(Outlook.Explorer explorer, FolderIdentity target)
        {
            Outlook.MAPIFolder currentFolder = null;
            try
            {
                currentFolder = explorer.CurrentFolder as Outlook.MAPIFolder;
                if (currentFolder == null)
                {
                    return false;
                }

                return target.Matches(OutlookMail.ReadFolder(currentFolder));
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("go to mail folder: failed to compare current folder.", ex);
                return false;
            }
            finally
            {
                ComUtil.Release(currentFolder);
            }
        }
    }
}
