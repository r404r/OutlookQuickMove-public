using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

namespace OutlookQuickMove
{
    internal static class ConversationProgressForm
    {
        // A modal WinForms timer keeps Outlook calls on the original STA. Stop is
        // cooperative between steps, never partway through Save + Move + undo capture.
        public static bool Run(string title, IEnumerable<string> steps)
        {
            using (var work = steps.GetEnumerator())
            using (var timer = new Timer { Interval = 15 })
            using (var dialog = new Form
            {
                Text = "Quick Move — " + title, Font = SystemFonts.MessageBoxFont,
                FormBorderStyle = FormBorderStyle.FixedDialog, StartPosition = FormStartPosition.CenterScreen,
                MaximizeBox = false, MinimizeBox = false, ShowInTaskbar = false,
                ClientSize = new Size(400, 100), Padding = new Padding(14)
            })
            {
                var status = new Label { Text = title + "…", AutoSize = true, Dock = DockStyle.Top };
                var stop = new Button { Text = "Stop", AutoSize = true, DialogResult = DialogResult.Cancel, Dock = DockStyle.Bottom };
                dialog.Controls.Add(status);
                dialog.Controls.Add(stop);
                dialog.CancelButton = stop;
                Exception failure = null;
                timer.Tick += delegate
                {
                    timer.Stop();
                    try
                    {
                        var slice = Stopwatch.StartNew();
                        do
                        {
                            if (!work.MoveNext())
                            {
                                dialog.DialogResult = DialogResult.OK;
                                return;
                            }
                            status.Text = work.Current;
                        }
                        while (slice.ElapsedMilliseconds < 40 && dialog.DialogResult == DialogResult.None);
                        if (dialog.DialogResult == DialogResult.None) timer.Start();
                    }
                    catch (Exception ex)
                    {
                        failure = ex;
                        dialog.DialogResult = DialogResult.Cancel;
                    }
                };
                dialog.Shown += delegate { timer.Start(); };
                var result = dialog.ShowDialog();
                timer.Stop();
                if (failure != null) throw new InvalidOperationException(title + " failed.", failure);
                return result == DialogResult.OK;
            }
        }
    }
}
