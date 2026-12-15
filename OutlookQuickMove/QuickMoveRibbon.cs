using System;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;

namespace OutlookQuickMove
{
    [ComVisible(true)]
    public sealed class QuickMoveRibbon : Office.IRibbonExtensibility
    {
        private const string UndoButtonId = "QuickMoveUndoButton";
        private const string QuickMoveImageId = "QuickMove32";
        private const string GoToFolderImageId = "GoToFolder32";
        private const string GoToMailFolderImageId = "GoToMailFolder32";
        private const int UndoDeferralMs = 1500;

        private static string ImageResource(string id)
        {
            switch (id)
            {
                case "QuickMove16":
                case QuickMoveImageId:
                case "GoToFolder16":
                case GoToFolderImageId:
                case "GoToMailFolder16":
                case GoToMailFolderImageId:
                    return "OutlookQuickMove.Assets." + id + ".png";
                default:
                    return null;
            }
        }

        private Office.IRibbonUI ribbonUi;
        private readonly int createdAt = Environment.TickCount;
        private Timer undoTimer;
        private bool starting = true;
        private bool undoRequested;
        private bool? undoEnabled;

        public string GetCustomUI(string ribbonId)
        {
            if (!string.Equals(ribbonId, "Microsoft.Outlook.Explorer", StringComparison.OrdinalIgnoreCase))
            {
                return string.Empty;
            }

            return @"<?xml version=""1.0"" encoding=""UTF-8""?>
<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"" onLoad=""OnRibbonLoad"" loadImage=""LoadImage"">
  <ribbon>
    <tabs>
      <tab id=""OutlookQuickMoveTab"" label=""Quick Move"" insertAfterMso=""TabMail"">
        <group id=""OutlookQuickMoveActionsGroup"" label=""Actions"">
          <button id=""QuickMoveButton""
                  label=""Quick Move""
                  size=""large""
                  image=""" + QuickMoveImageId + @"""
                  onAction=""OnQuickMove"" />
          <button id=""QuickJumpButton""
                  label=""Go to Folder""
                  size=""large""
                  image=""" + GoToFolderImageId + @"""
                  onAction=""OnGoToFolder"" />
          <button id=""QuickJumpSelectedMailFolderButton""
                  label=""Go to Mail Folder""
                  size=""large""
                  image=""" + GoToMailFolderImageId + @"""
                  onAction=""OnGoToSelectedMailFolder"" />
          <button id=""QuickMoveUndoButton""
                  label=""Undo Quick Move...""
                  size=""large""
                  imageMso=""Undo""
                  getEnabled=""OnGetUndoEnabled""
                  onAction=""OnUndo"" />
          <button id=""QuickMoveSettingsButton""
                  label=""Settings""
                  size=""large""
                  imageMso=""ApplicationOptionsDialog""
                  onAction=""OnSettings"" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        public stdole.IPictureDisp LoadImage(string imageId)
        {
            try
            {
                var resourceName = ImageResource(imageId);
                if (resourceName == null)
                {
                    QuickMoveLog.Write("Ribbon image id was not recognized: " + (imageId ?? "(null)"));
                    return null;
                }

                using (var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName))
                {
                    if (stream == null)
                    {
                        QuickMoveLog.Write("Ribbon image resource was not found: " + resourceName);
                        return null;
                    }

                    using (var image = Image.FromStream(stream))
                    {
                        return PictureDispConverter.ToPictureDisp(image);
                    }
                }
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("Failed to load ribbon image: " + (imageId ?? "(null)"), ex);
                return null;
            }
        }

        public void OnQuickMove(Office.IRibbonControl control)
        {
            try
            {
                QuickMoveService.Execute(Globals.ThisAddIn.Application, InvalidateUndoButton);
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("unexpected error.", ex);
                MessageBox.Show("Quick Move failed unexpectedly. Check the Quick Move log for details.", "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void OnGoToFolder(Office.IRibbonControl control)
        {
            try
            {
                FolderNavigationService.GoToFolder(Globals.ThisAddIn.Application);
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("go to folder failed unexpectedly.", ex);
                MessageBox.Show("Go to Folder failed unexpectedly. Check the Quick Move log for details.", "Go to Folder", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void OnGoToSelectedMailFolder(Office.IRibbonControl control)
        {
            try
            {
                FolderNavigationService.GoToSelectedMailFolder(Globals.ThisAddIn.Application);
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("go to mail folder failed unexpectedly.", ex);
                MessageBox.Show("Go to Mail Folder failed unexpectedly. Check the Quick Move log for details.", "Go to Mail Folder", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void OnSettings(Office.IRibbonControl control)
        {
            try
            {
                SettingsService.Execute(Globals.ThisAddIn.Application, InvalidateUndoButton);
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("settings failed unexpectedly.", ex);
                MessageBox.Show("Quick Move settings failed unexpectedly. Check the Quick Move log for details.", "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void OnRibbonLoad(Office.IRibbonUI ribbonUI)
        {
            ribbonUi = ribbonUI;
            if (!starting && undoRequested) InvalidateUndoButton();
        }

        internal void FinishStartup()
        {
            CancelTimer();
            starting = false;
            if (undoRequested && ribbonUi != null) InvalidateUndoButton();
        }

        internal void Stop()
        {
            CancelTimer();
            ribbonUi = null;
            undoRequested = false;
        }

        private void CancelTimer()
        {
            if (undoTimer == null) return;
            undoTimer.Tick -= OnUndoTimer;
            undoTimer.Dispose();
            undoTimer = null;
        }

        private void OnUndoTimer(object sender, EventArgs e)
        {
            FinishStartup();
        }

        private bool DeferEarlyQuery()
        {
            if (undoTimer != null) return true;
            var elapsed = unchecked(Environment.TickCount - createdAt);
            if (elapsed < 0 || elapsed >= UndoDeferralMs) return false;

            // Only pay for a WinForms timer if Office asks during startup. The tick
            // invalidates the control on Outlook's STA, never on a pool thread.
            try
            {
                undoTimer = new Timer { Interval = UndoDeferralMs - elapsed };
                undoTimer.Tick += OnUndoTimer;
                undoTimer.Start();
                return true;
            }
            catch (Exception ex)
            {
                CancelTimer();
                QuickMoveLog.Write("Failed to defer undo availability.", ex);
                return false;
            }
        }

        public bool OnGetUndoEnabled(Office.IRibbonControl control)
        {
            try
            {
                // An early getEnabled (including a QAT button) must not read roaming
                // AppData. Only refresh if Office actually requested the button.
                if (starting && DeferEarlyQuery())
                {
                    undoRequested = true;
                    return false;
                }

                starting = false;
                if (!undoEnabled.HasValue)
                {
                    bool available;
                    if (!UndoStore.TryHasAny(out available)) return false;
                    undoEnabled = available;
                }
                return undoEnabled.Value;
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("failed to evaluate undo availability.", ex);
                return false;
            }
        }

        public void OnUndo(Office.IRibbonControl control)
        {
            try
            {
                UndoService.Execute(Globals.ThisAddIn.Application, InvalidateUndoButton);
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("undo failed unexpectedly.", ex);
                MessageBox.Show("Undo failed unexpectedly. Check the Quick Move log for details.", "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        internal void InvalidateUndoButton()
        {
            // A move, undo or settings change takes precedence over the initial delay.
            CancelTimer();
            starting = false;
            undoRequested = false;
            undoEnabled = null;
            try
            {
                if (ribbonUi != null)
                {
                    ribbonUi.InvalidateControl(UndoButtonId);
                }
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("failed to refresh the undo button.", ex);
            }
        }

        private sealed class PictureDispConverter : AxHost
        {
            private PictureDispConverter()
                : base(null)
            {
            }

            public static stdole.IPictureDisp ToPictureDisp(Image image)
            {
                return (stdole.IPictureDisp)GetIPictureDispFromPicture(image);
            }
        }
    }
}
