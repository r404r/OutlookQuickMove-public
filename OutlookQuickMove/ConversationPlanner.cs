using System;
using System.Collections.Generic;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookQuickMove
{
    internal sealed class ConversationPlanner
    {
        private const string StoreProperty = "schemas.microsoft.com/mapi/proptag/0x0FFB0102";
        private readonly Dictionary<string, ConversationItem> byId =
            new Dictionary<string, ConversationItem>(StringComparer.OrdinalIgnoreCase);
        private readonly List<ConversationItem> candidates = new List<ConversationItem>();
        private readonly HashSet<string> covered = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        private readonly SubjectMatch subjects;

        public ConversationPlanner(FolderIdentity destination, bool markAsRead, int nonMail, int unavailable,
            SubjectMatch subjects = null)
        {
            this.subjects = subjects;
            Plan = new ConversationPlan(destination, markAsRead)
            {
                NonMail = nonMail, Unavailable = unavailable, SubjectScope = subjects?.Description
            };
        }

        public ConversationPlan Plan { get; }

        private ConversationItem Include(string storeId, string entryId)
        {
            if (string.IsNullOrWhiteSpace(storeId) || string.IsNullOrWhiteSpace(entryId))
                throw new InvalidOperationException("Missing message identity.");

            var key = UndoEntry.BuildKey(storeId, entryId);
            ConversationItem item;
            if (!byId.TryGetValue(key, out item))
            {
                item = new ConversationItem(storeId, entryId);
                byId.Add(key, item);
                candidates.Add(item);
            }
            return item;
        }

        // The caller owns the selected MailItem. A selected message already in the
        // destination can still identify other messages that need to move.
        public void AddSelection(Outlook.MailItem mail)
        {
            ConversationItem seed;
            FolderIdentity source;
            try
            {
                source = OutlookMail.CaptureSource(mail, OutlookMail.GetMailSubject(mail));
                seed = Include(source.StoreId, mail.EntryID);
            }
            catch (Exception ex)
            {
                Plan.Unavailable++;
                QuickMoveLog.Write("Quick Move: cannot identify a selected message.", ex);
                return;
            }

            if (seed.Selected) return;
            seed.Selected = true;
            Plan.Selected++;
            if (covered.Contains(seed.Key)) return;

            Outlook.Conversation conversation = null;
            try
            {
                if (!Eligible(mail)) return;
                if (subjects != null)
                {
                    if (!subjects.Add(source, mail.Subject)) Plan.SelectionOnly++;
                    return;
                }
                conversation = mail.GetConversation();
                if (conversation == null)
                {
                    Plan.NoConversation++;
                    return;
                }
                Expand(conversation, seed.StoreId);
            }
            catch (Exception ex)
            {
                Plan.Incomplete++;
                QuickMoveLog.Write("Quick Move: could not finish expansion.", ex);
            }
            finally
            {
                ComUtil.Release(conversation);
            }
        }

        private void Expand(Outlook.Conversation conversation, string seedStore)
        {
            Outlook.Table table = null;
            Outlook.Columns columns = null;
            Outlook.Column column = null;
            try
            {
                table = conversation.GetTable();
                columns = table.Columns;
                var property = "http://" + StoreProperty;
                try
                {
                    column = columns.Add(property);
                }
                catch (Exception ex)
                {
                    QuickMoveLog.Write("Conversation: retrying the store column with the alternate namespace.", ex);
                    property = "https://" + StoreProperty;
                    column = columns.Add(property);
                }

                var sameStore = new List<string>();
                var complete = true;
                while (!table.EndOfTable)
                {
                    Outlook.Row row = null;
                    try
                    {
                        // A failure advancing the cursor must terminate this table, not retry forever.
                        row = table.GetNextRow();
                        if (row == null) throw new InvalidOperationException("Empty conversation row.");
                        try
                        {
                            var member = Include(row.BinaryToString(property), row["EntryID"] as string);
                            if (string.Equals(member.StoreId, seedStore, StringComparison.OrdinalIgnoreCase))
                                sameStore.Add(member.Key);
                        }
                        catch (Exception ex)
                        {
                            complete = false;
                            Plan.Unavailable++;
                            QuickMoveLog.Write("Conversation: skipped a row without usable IDs.", ex);
                        }
                    }
                    finally
                    {
                        ComUtil.Release(row);
                    }
                }

                // Only an entirely read table can suppress another selected seed.
                // Different stores can expose overlapping but non-identical tables.
                if (complete) covered.UnionWith(sameStore);
                else Plan.Incomplete++;
            }
            finally
            {
                ComUtil.Release(column);
                ComUtil.Release(columns);
                ComUtil.Release(table);
            }
        }

        public static bool Eligible(Outlook.MailItem mail) => mail.Sent && !mail.Submitted;

        // Inspect each unique item once. The preview must describe the exact set
        // of source identities that execution will later revalidate.
        public IEnumerable<string> Inspect(Outlook.NameSpace session)
        {
            if (subjects != null)
            {
                foreach (var status in subjects.Expand(session, Plan, (store, id) => Include(store, id)))
                    yield return status;
            }
            int index = 0;
            foreach (var candidate in candidates)
            {
                InspectOne(session, candidate);
                yield return "Checking messages " + (++index) + " / " + candidates.Count;
            }
        }

        private void InspectOne(Outlook.NameSpace session, ConversationItem candidate)
        {
            object item = null;
            try
            {
                item = session.GetItemFromID(candidate.EntryId, candidate.StoreId);
                if (item == null)
                {
                    Plan.Unavailable++;
                    return;
                }
                var mail = item as Outlook.MailItem;
                if (mail == null)
                {
                    Plan.NonMail++;
                    return;
                }
                if (!Eligible(mail))
                {
                    Plan.Unsent++;
                    return;
                }

                var rawSubject = subjects == null ? null : mail.Subject;
                var subject = subjects == null ? OutlookMail.GetMailSubject(mail)
                    : string.IsNullOrWhiteSpace(rawSubject) ? "(no subject)" : rawSubject;
                var source = OutlookMail.CaptureSource(mail, subject);
                if (!candidate.IsSameItem(mail.EntryID, source) ||
                    (subjects != null && !candidate.Selected && !subjects.Matches(source, rawSubject)))
                {
                    Plan.Unavailable++;
                    return;
                }
                if (source.Matches(Plan.Destination))
                {
                    Plan.AlreadyThere++;
                    return;
                }

                candidate.Source = source;
                candidate.Subject = subject;
                Plan.Items.Add(candidate);
            }
            catch (Exception ex)
            {
                Plan.Unavailable++;
                QuickMoveLog.Write("Quick Move: could not check a message.", ex);
            }
            finally
            {
                ComUtil.Release(item);
            }
        }
    }
}
