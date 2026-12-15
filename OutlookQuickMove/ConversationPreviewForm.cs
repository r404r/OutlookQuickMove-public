using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace OutlookQuickMove
{
    internal sealed class ConversationPreviewForm : Form
    {
        public static bool Confirm(ConversationPlan plan)
        {
            int cap;
            int? available = UndoStore.TryGetMaxCount(out cap) ? cap : (int?)null;
            using (var dialog = new ConversationPreviewForm(plan, available))
            {
                return dialog.ShowDialog() == DialogResult.OK;
            }
        }

        private ConversationPreviewForm(ConversationPlan plan, int? undoCap)
        {
            Text = plan.BySubject ? "Quick Move — Subject preview" : "Quick Move — Conversation preview";
            Font = SystemFonts.MessageBoxFont;
            AutoScaleMode = AutoScaleMode.Font;
            StartPosition = FormStartPosition.CenterScreen;
            MinimizeBox = false;
            MinimumSize = new Size(620, 480);
            Size = new Size(820, 570);
            QuickMoveIcon.ApplyTo(this);

            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4, Padding = new Padding(14)
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var heading = new Label
            {
                AutoSize = true, Dock = DockStyle.Fill, UseMnemonic = false,
                Text = plan.Items.Count == 0 ? "No messages to move" : "Move to " + plan.Destination.DisplayPath,
                Font = new Font(Font, FontStyle.Bold), Padding = new Padding(0, 0, 0, 8)
            };
            var summary = new Label
            {
                AutoSize = true, Dock = DockStyle.Fill, UseMnemonic = false,
                Text = plan.Summary(undoCap), Padding = new Padding(0, 0, 0, 10)
            };
            var list = new ListView
            {
                Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true,
                MultiSelect = false, ShowItemToolTips = true, HideSelection = false
            };
            list.Columns.Add("Included by", 120);
            list.Columns.Add("Subject", 550);
            list.Resize += delegate { list.Columns[1].Width = Math.Max(200, list.ClientSize.Width - 145); };
            list.BeginUpdate();
            foreach (var group in plan.Items.GroupBy(i => UndoEntry.BuildKey(i.Source.StoreId, i.Source.EntryId),
                StringComparer.OrdinalIgnoreCase))
            {
                var folder = group.First().Source;
                var path = string.IsNullOrEmpty(folder.Path) ? "(unknown source folder)" : folder.Path;
                var crossStore = !string.Equals(folder.StoreId, plan.Destination.StoreId, StringComparison.OrdinalIgnoreCase);
                var section = new ListViewGroup(path + "  (" + group.Count() + ")" + (crossStore ? "  •  Other data file" : ""));
                list.Groups.Add(section);
                foreach (var item in group)
                {
                    var reason = item.Selected ? "Selection" : plan.BySubject ? "Subject" : "Conversation";
                    var row = new ListViewItem(reason, section);
                    row.SubItems.Add(item.Subject);
                    row.ToolTipText = path + Environment.NewLine + item.Subject;
                    list.Items.Add(row);
                }
            }
            list.EndUpdate();

            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true };
            var confirm = new Button
            {
                Text = "Move listed messages (" + plan.Items.Count + ")",
                DialogResult = DialogResult.OK, AutoSize = true, Enabled = plan.Items.Count > 0
            };
            var buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill, AutoSize = true, FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(0, 8, 0, 0)
            };
            foreach (var button in new[] { cancel, confirm })
            {
                button.MinimumSize = new Size(100, 32);
                buttons.Controls.Add(button);
            }
            layout.Controls.Add(heading, 0, 0);
            layout.Controls.Add(summary, 0, 1);
            layout.Controls.Add(list, 0, 2);
            layout.Controls.Add(buttons, 0, 3);
            Controls.Add(layout);
            CancelButton = cancel;
            AcceptButton = cancel;
            Shown += delegate { cancel.Focus(); };
        }
    }
}
