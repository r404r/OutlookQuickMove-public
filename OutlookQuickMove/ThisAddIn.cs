using System;
using System.Diagnostics;
using Office = Microsoft.Office.Core;

namespace OutlookQuickMove
{
    public partial class ThisAddIn
    {
        private readonly Stopwatch startup = Stopwatch.StartNew();
        private readonly QuickMoveRibbon ribbon = new QuickMoveRibbon();

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            var initMs = startup.ElapsedMilliseconds;
            // Do not miss a StoreAdd during boot. This subscribes once without walking stores.
            StoreRootTracker.Start(Application);
            startup.Stop();
            // These intervals exclude CLR/VSTO activation before construction.
            QuickMoveLog.QueueStartup(initMs, startup.ElapsedMilliseconds - initMs);
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            // Note: Outlook no longer raises this event reliably. Best-effort: unsubscribe and
            //    release the one retained Stores reference if it does fire.
            ribbon.Stop();
            StoreRootTracker.Stop();
        }

        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return ribbon;
        }

        #region VSTO generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        
        #endregion
    }
}
