using System;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookQuickMove
{
    internal static class OutlookMail
    {
        public static string GetMailSubject(Outlook.MailItem mail)
        {
            try
            {
                return string.IsNullOrWhiteSpace(mail.Subject) ? "(no subject)" : mail.Subject;
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("failed to read mail subject.", ex);
                return "(unavailable subject)";
            }
        }

        /// <summary>
        /// Reads the mail's current (source) folder identity once, before the move, for both the
        /// same-folder check and the undo record. Never throws; missing fields come back empty.
        /// </summary>
        public static FolderIdentity CaptureSource(Outlook.MailItem mail, string subject)
        {
            object parent = null;
            try
            {
                parent = mail.Parent;
                var sourceFolder = parent as Outlook.MAPIFolder;
                if (sourceFolder == null)
                {
                    return new FolderIdentity(string.Empty, string.Empty, string.Empty);
                }

                return ReadFolder(sourceFolder);
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("failed to resolve source folder for '" + subject + "'.", ex);
                return new FolderIdentity(string.Empty, string.Empty, string.Empty);
            }
            finally
            {
                ComUtil.Release(parent);
            }
        }

        public static FolderIdentity ReadFolder(Outlook.MAPIFolder folder)
        {
            return new FolderIdentity(GetFolderEntryId(folder), GetFolderStoreId(folder), GetFolderPath(folder));
        }

        private static string GetFolderStoreId(Outlook.MAPIFolder folder)
        {
            try
            {
                return folder.StoreID;
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("failed to read folder store id.", ex);
                return string.Empty;
            }
        }

        private static string GetFolderEntryId(Outlook.MAPIFolder folder)
        {
            try
            {
                return folder.EntryID;
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("failed to read folder entry id.", ex);
                return string.Empty;
            }
        }

        private static string GetFolderPath(Outlook.MAPIFolder folder)
        {
            try
            {
                return folder.FolderPath;
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("failed to read folder path.", ex);
                return string.Empty;
            }
        }
    }
}
