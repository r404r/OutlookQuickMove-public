using System;
using System.Collections.Generic;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookQuickMove
{
    // One operation, one folder, one set of nonempty subjects. Never use a display
    // placeholder such as "(no subject)" to look up additional messages.
    internal sealed class SubjectMatch
    {
        private readonly FolderIdentity folder;
        private readonly bool ignorePrefixes;
        private readonly HashSet<string> keys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        private SubjectMatch(FolderIdentity folder, bool ignorePrefixes)
        {
            this.folder = folder;
            this.ignorePrefixes = ignorePrefixes;
        }

        public string Description => (ignorePrefixes ? "Ignoring RE:, FW:, FWD: in " : "Matching full subjects in ")
            + folder.DisplayPath;

        public static SubjectMatch ForCurrentFolder(Outlook.Application application, bool ignorePrefixes)
        {
            Outlook.Explorer explorer = null;
            Outlook.MAPIFolder current = null;
            try
            {
                explorer = application.ActiveExplorer();
                current = explorer?.CurrentFolder;
                if (current == null) return null;
                var identity = OutlookMail.ReadFolder(current);
                if (string.IsNullOrWhiteSpace(identity.StoreId) || string.IsNullOrWhiteSpace(identity.EntryId))
                    return null;
                return new SubjectMatch(identity, ignorePrefixes);
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("Subject: cannot read the current folder.", ex);
                return null;
            }
            finally
            {
                ComUtil.Release(current);
                ComUtil.Release(explorer);
            }
        }

        private string Key(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) return string.Empty;
            if (!ignorePrefixes) return value;
            var text = value.Trim();
            while (text.StartsWith("RE:", StringComparison.OrdinalIgnoreCase)
                || text.StartsWith("FW:", StringComparison.OrdinalIgnoreCase)
                || text.StartsWith("FWD:", StringComparison.OrdinalIgnoreCase))
                text = text.Substring(text.IndexOf(':') + 1).TrimStart();
            return text;
        }

        public bool Add(FolderIdentity source, string subject)
        {
            var key = Key(subject);
            if (!source.Matches(folder) || key.Length == 0) return false;
            keys.Add(key);
            return true;
        }

        public bool Matches(FolderIdentity source, string subject) =>
            source.Matches(folder) && keys.Contains(Key(subject));

        // Fetch only two columns in bounded pages. No queries built from user text,
        // no MailItem RCWs for unrelated messages, no subfolders or store enumeration.
        public IEnumerable<string> Expand(Outlook.NameSpace session, ConversationPlan plan, Action<string, string> include)
        {
            if (keys.Count == 0 || folder.Matches(plan.Destination)) yield break;
            Outlook.MAPIFolder current = null;
            Outlook.Table table = null;
            int checkedRows = 0;
            try
            {
                while (true)
                {
                    try
                    {
                        if (table == null)
                        {
                            current = session.GetFolderFromID(folder.EntryId, folder.StoreId);
                            if (current == null || !folder.Matches(OutlookMail.ReadFolder(current)))
                                throw new InvalidOperationException("Source folder is unavailable.");
                            table = current.GetTable();
                            SelectColumns(table);
                        }
                        if (table.EndOfTable) yield break;
                        // The CLR marshals Outlook's SAFEARRAY as [row, column].
                        // The VBA documentation uses the opposite index order.
                        var rows = table.GetArray(256) as object[,];
                        if (rows == null || rows.GetLength(1) != 2 || rows.GetLength(0) == 0)
                            throw new InvalidOperationException("Unexpected subject table page.");
                        for (int i = 0; i < rows.GetLength(0); i++)
                        {
                            if (!keys.Contains(Key(rows[i, 1] as string))) continue;
                            var id = rows[i, 0] as string;
                            if (string.IsNullOrWhiteSpace(id)) plan.Unavailable++;
                            else include(folder.StoreId, id);
                        }
                        checkedRows += rows.GetLength(0);
                    }
                    catch (Exception ex)
                    {
                        plan.Incomplete++;
                        QuickMoveLog.Write("Subject: could not finish reading the current folder.", ex);
                        yield break;
                    }
                    yield return "Checked subjects: " + checkedRows;
                }
            }
            finally
            {
                ComUtil.Release(table);
                ComUtil.Release(current);
            }
        }

        private static void SelectColumns(Outlook.Table table)
        {
            Outlook.Columns columns = null;
            Outlook.Column entry = null;
            Outlook.Column subject = null;
            try
            {
                columns = table.Columns;
                columns.RemoveAll();
                entry = columns.Add("EntryID");
                subject = columns.Add("Subject");
            }
            finally
            {
                ComUtil.Release(subject);
                ComUtil.Release(entry);
                ComUtil.Release(columns);
            }
        }
    }
}
