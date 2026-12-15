using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace OutlookQuickMove
{
    /// <summary>
    /// Lists recent Quick Move actions with checkboxes so the user picks exactly which moved items
    /// to send back to their original folder. The most recent action's items are pre-checked (the
    /// common "undo what I just did" case). The form only collects the choice; the actual rollback
    /// and persistence are performed by the caller.
    /// </summary>
    internal sealed class UndoHistoryForm : Form
    {
        private readonly CheckedListBox listEntries;
        private readonly TableLayoutPanel actions;

        public UndoHistoryForm(IList<UndoEntry> entries)
        {
            var items = entries == null ? new List<UndoEntry>() : entries.ToList();

            Text = "Undo Quick Move";
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new Size(560, 360);
            Size = new Size(780, 480);
            Font = SystemFonts.MessageBoxFont;
            QuickMoveIcon.ApplyTo(this);

            var layout = new TableLayoutPanel
            {
                ColumnCount = 1,
                Dock = DockStyle.Fill,
                Padding = new Padding(12),
                RowCount = 3
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var label = new Label
            {
                AutoSize = true,
                Margin = new Padding(0, 0, 0, 6),
                Text = "Select messages to move back to their original folders."
            };

            listEntries = new CheckedListBox
            {
                CheckOnClick = true,
                Dock = DockStyle.Fill,
                HorizontalScrollbar = true,
                Margin = new Padding(0),
                IntegralHeight = false
            };

            // Pre-check the most recent action. Entries from one Quick Move share a BatchId; if it
            // is missing (older records), fall back to checking just the single newest entry.
            var newestBatch = items.Count > 0 ? items[0].BatchId : string.Empty;
            listEntries.BeginUpdate();
            try
            {
                for (var i = 0; i < items.Count; i++)
                {
                    var isChecked = !string.IsNullOrEmpty(newestBatch)
                        ? string.Equals(items[i].BatchId, newestBatch, StringComparison.Ordinal)
                        : i == 0;
                    listEntries.Items.Add(items[i], isChecked);
                }
            }
            finally
            {
                listEntries.EndUpdate();
            }

            layout.Controls.Add(label, 0, 0);
            layout.Controls.Add(listEntries, 0, 1);
            actions = BuildButtonRow();
            layout.Controls.Add(actions, 0, 2);
            Controls.Add(layout);
            FitActionRow();
        }

        /// <summary>The entries the user chose to undo (only set when <see cref="DialogResult.OK"/>).</summary>
        public List<UndoEntry> SelectedEntries { get; private set; }

        /// <summary>True when the user asked to clear all history instead of undoing.</summary>
        public bool ClearAllRequested { get; private set; }

        protected override void OnFontChanged(EventArgs e)
        {
            base.OnFontChanged(e);
            FitActionRow();
        }

        private void FitActionRow()
        {
            if (actions?.Parent == null) return;
            var width = actions.Controls.Cast<Button>().Sum(button =>
                Math.Max(button.MinimumSize.Width, button.PreferredSize.Width) + button.Margin.Horizontal);
            MinimumSize = new Size(Math.Max(560, width + actions.Parent.Padding.Horizontal + Width - ClientSize.Width), 360);
        }

        private static Button ActionButton(string text, int leftGap)
        {
            return new Button
            {
                Text = text,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                MinimumSize = new Size(88, 32),
                Dock = DockStyle.Fill,
                Margin = new Padding(leftGap, 0, 0, 0),
                Padding = new Padding(8, 0, 8, 0)
            };
        }

        private TableLayoutPanel BuildButtonRow()
        {
            // One shared height. Only the gap between the two groups grows with the window.
            var row = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 6,
                RowCount = 1,
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 12, 0, 0)
            };
            row.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            for (int i = 0; i < row.ColumnCount; i++)
                row.ColumnStyles.Add(i == 3 ? new ColumnStyle(SizeType.Percent, 100F) : new ColumnStyle(SizeType.AutoSize));

            var buttonSelectAll = ActionButton("Select All", 0);
            buttonSelectAll.Click += delegate { SetAllChecked(true); };

            var buttonClear = ActionButton("Deselect All", 8);
            buttonClear.Click += delegate { SetAllChecked(false); };

            var buttonClearHistory = ActionButton("Clear History", 20);
            buttonClearHistory.Click += delegate { ClearHistory(); };

            var buttonUndo = ActionButton("Undo Selected", 24);
            buttonUndo.Click += delegate { ConfirmUndo(); };

            var buttonCancel = ActionButton("Cancel", 8);
            buttonCancel.DialogResult = DialogResult.Cancel;

            row.Controls.Add(buttonSelectAll, 0, 0);
            row.Controls.Add(buttonClear, 1, 0);
            row.Controls.Add(buttonClearHistory, 2, 0);
            row.Controls.Add(buttonUndo, 4, 0);
            row.Controls.Add(buttonCancel, 5, 0);
            AcceptButton = buttonUndo;
            CancelButton = buttonCancel;
            return row;
        }

        private void SetAllChecked(bool isChecked)
        {
            for (var i = 0; i < listEntries.Items.Count; i++)
            {
                listEntries.SetItemChecked(i, isChecked);
            }
        }

        private void ConfirmUndo()
        {
            var selected = listEntries.CheckedItems.Cast<UndoEntry>().ToList();
            if (selected.Count == 0)
            {
                MessageBox.Show("Check at least one move to undo, or press Cancel.", "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            SelectedEntries = selected;
            DialogResult = DialogResult.OK;
            Close();
        }

        private void ClearHistory()
        {
            var confirm = MessageBox.Show(
                "Remove all remembered Quick Move actions? This only clears the undo history; it does not move any mail.",
                "Quick Move",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);
            if (confirm != DialogResult.Yes)
            {
                return;
            }

            ClearAllRequested = true;
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
