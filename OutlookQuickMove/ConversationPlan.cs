using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OutlookQuickMove
{
    // No live Outlook objects cross the preview/confirmation boundary.
    internal sealed class ConversationItem
    {
        public ConversationItem(string storeId, string entryId)
        {
            StoreId = storeId;
            EntryId = entryId;
        }

        public string StoreId { get; }
        public string EntryId { get; }
        public string Key => UndoEntry.BuildKey(StoreId, EntryId);
        public bool Selected { get; set; }
        public FolderIdentity Source { get; set; }
        public string Subject { get; set; }

        public bool IsSameItem(string entryId, FolderIdentity source)
        {
            return !string.IsNullOrEmpty(source.EntryId)
                && string.Equals(EntryId, entryId, StringComparison.OrdinalIgnoreCase)
                && string.Equals(StoreId, source.StoreId, StringComparison.OrdinalIgnoreCase);
        }
    }

    internal sealed class ConversationPlan
    {
        public ConversationPlan(FolderIdentity destination, bool markAsRead)
        {
            Destination = destination;
            MarkAsRead = markAsRead;
        }

        public FolderIdentity Destination { get; }
        public bool MarkAsRead { get; }
        public string SubjectScope { get; set; }
        public bool BySubject => SubjectScope != null;
        public int SelectionOnly { get; set; }
        public List<ConversationItem> Items { get; } = new List<ConversationItem>();
        public int Selected { get; set; }
        public int AlreadyThere { get; set; }
        public int NonMail { get; set; }
        public int Unsent { get; set; }
        public int Unavailable { get; set; }
        public int NoConversation { get; set; }
        public int Incomplete { get; set; }
        public int CrossStore => Items.Count(item =>
            !string.Equals(item.StoreId, Destination.StoreId, StringComparison.OrdinalIgnoreCase));

        public string Summary(int? undoCap)
        {
            var text = new StringBuilder();
            if (BySubject) text.AppendLine(SubjectScope);
            if (SelectionOnly > 0)
                text.AppendLine("Selected only (blank subject or outside the current folder): " + SelectionOnly);
            text.AppendLine("Selected mail: " + Selected + "     Additional to move: " + Items.Count(i => !i.Selected)
                + "     Already in destination: " + AlreadyThere);
            if (CrossStore > 0)
                text.AppendLine("Moving between data files: " + CrossStore + ". Check the source folders below.");
            if (NonMail + Unsent + Unavailable > 0)
                text.AppendLine("Skipped: " + NonMail + " non-mail, " + Unsent + " unsent or pending, "
                    + Unavailable + " unavailable.");
            if (NoConversation > 0)
                text.AppendLine("No conversation available for " + NoConversation + " selected message(s).");
            if (Incomplete + Unavailable > 0)
                text.AppendLine("Some items could not be checked. Only the listed messages will move.");
            if (Items.Count > 0)
            {
                text.AppendLine(MarkAsRead ? "Mark all listed messages as read before moving." : "Keep current read status.");
                if (!undoCap.HasValue)
                    text.AppendLine("Undo settings unavailable. Undo may not be possible.");
                else if (undoCap == 0)
                    text.AppendLine("Undo recording is off.");
                else if (Items.Count > undoCap.Value)
                    text.AppendLine("Undo can keep only " + undoCap.Value + " of these " + Items.Count + " messages.");
            }
            return text.ToString().TrimEnd();
        }
    }
}
