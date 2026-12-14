using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace OutlookQuickMove
{
    internal sealed class FolderPickerForm : Form
    {
        private readonly FolderPickerOptions options;
        private readonly Func<FolderEnumerationResult> refreshFolders;
        private List<FolderCandidate> allFolders;
        private FolderEnumerationWarnings folderWarnings;
        private readonly Dictionary<string, FrequentTarget> frequentByKey;
        private readonly TextBox textSearch;
        private readonly ListBox listFolders;
        private readonly CheckBox checkMarkAsRead;
        private readonly Button buttonOk;
        private readonly Button buttonConversation;
        private readonly Button buttonRefresh;
        private static readonly Size ActionButtonSize = new Size(104, 32);

        public FolderPickerForm(
            IEnumerable<FolderCandidate> folders,
            FolderPickerOptions options,
            FolderEnumerationWarnings folderWarnings,
            Func<FolderEnumerationResult> refreshFolders)
        {
            this.options = options ?? FolderPickerOptions.ForQuickMove();
            this.folderWarnings = folderWarnings ?? new FolderEnumerationWarnings();
            this.refreshFolders = refreshFolders;
            allFolders = folders == null ? new List<FolderCandidate>() : folders.ToList();

            frequentByKey = new Dictionary<string, FrequentTarget>(StringComparer.OrdinalIgnoreCase);
            foreach (var target in FrequentTargetStore.LoadAll())
            {
                frequentByKey[target.Key] = target;
            }

            Text = this.options.Title;
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new Size(560, 420);
            Size = new Size(720, 520);
            Font = SystemFonts.MessageBoxFont;
            QuickMoveIcon.ApplyTo(this);

            var layout = new TableLayoutPanel
            {
                ColumnCount = 1,
                Dock = DockStyle.Fill,
                Padding = new Padding(12),
                RowCount = 4
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            textSearch = new TextBox
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 0, 0, 6)
            };
            textSearch.TextChanged += delegate { ApplyFilter(); };
            textSearch.KeyDown += HandleSearchKeyDown;

            buttonRefresh = new Button
            {
                Enabled = this.refreshFolders != null,
                Margin = new Padding(8, 0, 0, 6),
                Size = ActionButtonSize,
                Text = "Refresh"
            };
            buttonRefresh.Click += delegate { RefreshFolderList(); };

            var searchPanel = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                Dock = DockStyle.Fill,
                Margin = new Padding(0),
                Padding = new Padding(0),
                RowCount = 1
            };
            searchPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            searchPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            searchPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            searchPanel.Controls.Add(textSearch, 0, 0);
            searchPanel.Controls.Add(buttonRefresh, 1, 0);

            listFolders = new ListBox
            {
                DisplayMember = nameof(FolderCandidate.DisplayPath),
                Dock = DockStyle.Fill,
                IntegralHeight = false,
                Margin = new Padding(0, 0, 0, 8)
            };
            listFolders.SelectedIndexChanged += delegate { UpdateOkState(); };
            listFolders.DoubleClick += delegate { ConfirmSelection(); };
            listFolders.KeyDown += HandleListKeyDown;

            checkMarkAsRead = new CheckBox
            {
                AutoSize = true,
                Checked = MarkAsReadSetting.Load(),
                Dock = DockStyle.Left,
                Margin = new Padding(0, 0, 0, 8),
                Text = "Mark as read before moving"
            };

            buttonOk = new Button
            {
                DialogResult = DialogResult.None,
                Enabled = false,
                Margin = new Padding(8, 0, 0, 0),
                Size = ActionButtonSize,
                Text = this.options.ConfirmButtonText
            };
            buttonOk.Click += delegate { ConfirmSelection(); };

            var buttonCancel = new Button
            {
                DialogResult = DialogResult.Cancel,
                Margin = new Padding(8, 0, 0, 0),
                Size = ActionButtonSize,
                Text = "Cancel"
            };

            var buttonPanel = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.RightToLeft,
                Margin = new Padding(0),
                Padding = new Padding(0)
            };
            buttonPanel.Controls.Add(buttonCancel);
            if (this.options.AllowConversation)
            {
                buttonConversation = new Button
                {
                    AutoSize = true, MinimumSize = ActionButtonSize, Enabled = false,
                    Margin = buttonOk.Margin, Padding = new Padding(8, 0, 8, 0),
                    Text = "OK(Conversation)"
                };
                buttonConversation.Click += delegate { ConfirmSelection(true); };
                buttonPanel.Controls.Add(buttonConversation);
            }
            buttonPanel.Controls.Add(buttonOk);

            layout.Controls.Add(searchPanel, 0, 0);
            layout.Controls.Add(listFolders, 0, 1);
            if (this.options.ShowMarkAsRead)
            {
                layout.Controls.Add(checkMarkAsRead, 0, 2);
            }

            layout.Controls.Add(buttonPanel, 0, 3);

            Controls.Add(layout);

            AcceptButton = buttonOk;
            CancelButton = buttonCancel;

            Shown += delegate { textSearch.Focus(); };
            ApplyFilter();
        }

        public bool IncludeConversation { get; private set; }
        public string SelectedFolderPath { get; private set; }
        public string SelectedFolderEntryId { get; private set; }

        public string SelectedFolderStoreId { get; private set; }

        public bool MarkAsReadBeforeMoving
        {
            get { return checkMarkAsRead.Checked; }
        }

        public FolderEnumerationWarnings FolderWarnings
        {
            get { return folderWarnings; }
        }

        private void ApplyFilter()
        {
            var terms = textSearch.Text
                .Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(term => term.Trim())
                .Where(term => term.Length > 0)
                .ToArray();

            // Frequent targets float to the top, ordered by usage (then recency); everything
            // else keeps its alphabetical order below them.
            var filtered = allFolders
                .Where(folder => MatchesAllTerms(folder.DisplayPath, terms))
                .OrderByDescending(FrequencyCount)
                .ThenByDescending(FrequencyTicks)
                .ThenBy(folder => folder.DisplayPath, StringComparer.OrdinalIgnoreCase)
                .ToList();

            listFolders.BeginUpdate();
            try
            {
                listFolders.DataSource = null;
                listFolders.DataSource = filtered;
                listFolders.DisplayMember = nameof(FolderCandidate.DisplayPath);

                if (filtered.Count > 0)
                {
                    listFolders.SelectedIndex = 0;
                }
            }
            finally
            {
                listFolders.EndUpdate();
            }

            UpdateOkState();
        }

        private FrequentTarget GetFrequency(FolderCandidate folder)
        {
            FrequentTarget target;
            return frequentByKey.TryGetValue(FrequentTarget.BuildKey(folder.StoreId, folder.EntryId), out target)
                ? target
                : null;
        }

        private int FrequencyCount(FolderCandidate folder)
        {
            var target = GetFrequency(folder);
            return target == null ? 0 : target.Count;
        }

        private long FrequencyTicks(FolderCandidate folder)
        {
            var target = GetFrequency(folder);
            return target == null ? 0L : target.LastUsedUtc.Ticks;
        }

        private static bool MatchesAllTerms(string displayPath, IEnumerable<string> terms)
        {
            foreach (var term in terms)
            {
                if (displayPath.IndexOf(term, StringComparison.OrdinalIgnoreCase) < 0)
                {
                    return false;
                }
            }

            return true;
        }

        private void UpdateOkState()
        {
            buttonOk.Enabled = (refreshFolders == null || buttonRefresh.Enabled) && listFolders.SelectedItem is FolderCandidate;
            if (buttonConversation != null) buttonConversation.Enabled = buttonOk.Enabled;
        }

        private void RefreshFolderList()
        {
            if (refreshFolders == null)
            {
                return;
            }

            var selectedKey = GetSelectedFolderKey();
            buttonRefresh.Enabled = false;
            UpdateOkState();
            try
            {
                FolderEnumerationResult refreshed;
                using (BusyCursor.Show())
                {
                    refreshed = refreshFolders();
                }

                if (refreshed == null || refreshed.Folders.Count == 0)
                {
                    MessageBox.Show("No suitable mail folders were found after refresh.", options.Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                allFolders = refreshed.Folders.ToList();
                folderWarnings = refreshed.Warnings ?? new FolderEnumerationWarnings();
                QuickMoveLog.Write("folder picker refreshed: folders=" + allFolders.Count
                    + ", warnings=" + folderWarnings.Count + ".");
                ApplyFilter();
                RestoreSelection(selectedKey);
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("folder picker refresh failed.", ex);
                MessageBox.Show("The folder list could not be refreshed. Check the Quick Move log for details.", options.Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                buttonRefresh.Enabled = true;
                UpdateOkState();
                textSearch.Focus();
            }
        }

        private string GetSelectedFolderKey()
        {
            var selected = listFolders.SelectedItem as FolderCandidate;
            return selected == null ? string.Empty : FrequentTarget.BuildKey(selected.StoreId, selected.EntryId);
        }

        private void RestoreSelection(string folderKey)
        {
            if (string.IsNullOrEmpty(folderKey))
            {
                return;
            }

            for (int i = 0; i < listFolders.Items.Count; i++)
            {
                var folder = listFolders.Items[i] as FolderCandidate;
                if (folder != null
                    && string.Equals(FrequentTarget.BuildKey(folder.StoreId, folder.EntryId), folderKey, StringComparison.OrdinalIgnoreCase))
                {
                    listFolders.SelectedIndex = i;
                    return;
                }
            }
        }

        private void HandleSearchKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Down)
            {
                MoveListSelection(1);
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.Up)
            {
                MoveListSelection(-1);
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
        }

        private void HandleListKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                ConfirmSelection();
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
        }

        private void MoveListSelection(int offset)
        {
            if (listFolders.Items.Count == 0)
            {
                return;
            }

            if (listFolders.SelectedIndex < 0)
            {
                listFolders.SelectedIndex = offset < 0 ? listFolders.Items.Count - 1 : 0;
                return;
            }

            var nextIndex = Math.Max(0, Math.Min(listFolders.Items.Count - 1, listFolders.SelectedIndex + offset));
            listFolders.SelectedIndex = nextIndex;
        }

        private void ConfirmSelection(bool includeConversation = false)
        {
            var candidate = listFolders.SelectedItem as FolderCandidate;
            if (candidate == null || !buttonOk.Enabled) return;

            IncludeConversation = includeConversation && options.AllowConversation;
            SelectedFolderPath = candidate.DisplayPath;
            SelectedFolderEntryId = candidate.EntryId;
            SelectedFolderStoreId = candidate.StoreId;
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
