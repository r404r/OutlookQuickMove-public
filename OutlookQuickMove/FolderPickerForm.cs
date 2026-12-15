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
        private readonly CheckBox checkIgnorePrefixes;
        private readonly Button buttonOk;
        private readonly Button buttonSubject;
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

            buttonOk = CreateActionButton(this.options.ConfirmButtonText);
            buttonOk.Enabled = false;
            buttonOk.Click += delegate { ConfirmSelection(); };

            var buttonCancel = CreateActionButton(this.options.AllowExpandedMoves ? "&Cancel" : "Cancel");
            buttonCancel.DialogResult = DialogResult.Cancel;

            var buttonPanel = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = false,
                Margin = new Padding(0),
                Padding = new Padding(0)
            };
            buttonPanel.Controls.Add(buttonCancel);
            buttonPanel.Controls.Add(buttonOk);
            if (this.options.AllowExpandedMoves)
            {
                // RightToLeft lays the default action next to Cancel on the right.
                buttonConversation = CreateActionButton("OK (Con&versation)");
                buttonConversation.Enabled = false;
                buttonConversation.Click += delegate { ConfirmSelection(MoveScope.Conversation); };
                buttonPanel.Controls.Add(buttonConversation);
                buttonSubject = CreateActionButton("OK (&Subject)");
                buttonSubject.Enabled = false;
                buttonSubject.Click += delegate { ConfirmSelection(MoveScope.Subject); };
                buttonPanel.Controls.Add(buttonSubject);
                buttonSubject.TabIndex = 0;
                buttonConversation.TabIndex = 1;
                buttonOk.TabIndex = 2;
                buttonCancel.TabIndex = 3;
            }

            layout.Controls.Add(searchPanel, 0, 0);
            layout.Controls.Add(listFolders, 0, 1);
            if (this.options.ShowMarkAsRead)
            {
                checkIgnorePrefixes = new CheckBox
                {
                    AutoSize = true,
                    Margin = new Padding(0, 0, 0, 8),
                    Text = "Ignore RE:, FW: and FWD: in subject matches"
                };
                var checks = new FlowLayoutPanel
                {
                    AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    Dock = DockStyle.Fill, Margin = new Padding(0)
                };
                checkMarkAsRead.Margin = new Padding(0, 0, 20, 8);
                checks.Controls.Add(checkMarkAsRead);
                checks.Controls.Add(checkIgnorePrefixes);
                layout.Controls.Add(checks, 0, 2);
            }

            layout.Controls.Add(buttonPanel, 0, 3);

            Controls.Add(layout);
            FitActionRow();

            AcceptButton = buttonOk;
            CancelButton = buttonCancel;

            Shown += delegate { textSearch.Focus(); };
            ApplyFilter();
        }

        protected override void OnFontChanged(EventArgs e)
        {
            base.OnFontChanged(e);
            FitActionRow();
        }

        private void FitActionRow()
        {
            var row = buttonSubject?.Parent;
            if (row?.Parent == null) return;
            int width = row.Controls.Cast<Button>().Sum(b =>
                Math.Max(b.MinimumSize.Width, b.PreferredSize.Width) + b.Margin.Horizontal);
            MinimumSize = new Size(Math.Max(560, width + row.Parent.Padding.Horizontal + Width - ClientSize.Width), 420);
        }

        private static Button CreateActionButton(string text)
        {
            // Share the tallest preferred height in this row, including at large system fonts.
            return new Button
            {
                Text = text,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                MinimumSize = ActionButtonSize,
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom,
                Margin = new Padding(8, 0, 0, 0),
                Padding = new Padding(8, 0, 8, 0)
            };
        }

        public MoveScope Scope { get; private set; }
        public bool IgnoreSubjectPrefixes => checkIgnorePrefixes != null && checkIgnorePrefixes.Checked;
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
            if (buttonSubject != null) buttonSubject.Enabled = buttonOk.Enabled;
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

        private void ConfirmSelection(MoveScope scope = MoveScope.Selected)
        {
            var candidate = listFolders.SelectedItem as FolderCandidate;
            if (candidate == null || !buttonOk.Enabled) return;

            Scope = options.AllowExpandedMoves ? scope : MoveScope.Selected;
            SelectedFolderPath = candidate.DisplayPath;
            SelectedFolderEntryId = candidate.EntryId;
            SelectedFolderStoreId = candidate.StoreId;
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
