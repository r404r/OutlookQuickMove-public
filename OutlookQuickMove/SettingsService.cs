using System;
using System.Collections.Generic;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookQuickMove
{
    internal static class SettingsService
    {
        public static void Execute(Outlook.Application application, Action undoChanged)
        {
            HashSet<string> enabledStoreKeys;
            if (!StoreFilterSettings.TryLoadEnabledStoreKeys(out enabledStoreKeys))
            {
                MessageBox.Show("Could not read your data-file selection. Try again shortly or check the Quick Move log.",
                    "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            int frequentCap;
            int undoCap;
            List<FrequentTarget> targets;
            if (!FrequentTargetStore.TryGetMaxCount(out frequentCap) || !UndoStore.TryGetMaxCount(out undoCap)
                || !FrequentTargetStore.TryLoadHistory(out targets))
            {
                MessageBox.Show("Could not read the saved settings or frequent folders. Check the Quick Move log.",
                    "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            StoreEnumerationResult storeResult;
            using (BusyCursor.Show())
            {
                storeResult = OutlookFolderEnumerator.GetStores(application);
            }

            if (storeResult.Stores.Count == 0)
            {
                MessageBox.Show("No Outlook data files were found.", "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            bool saved;
            using (var form = new SettingsForm(
                storeResult.Stores,
                enabledStoreKeys,
                targets,
                frequentCap,
                undoCap))
            {
                if (form.ShowDialog() != DialogResult.OK)
                {
                    return;
                }

                var storeSaved = StoreFilterSettings.SaveSelection(storeResult, enabledStoreKeys, form.SelectedStoreKeys);

                // Persist root identities for ALL known stores (decoupled from the enable filter),
                // so even "all selected" gets the saved-root fast path. Only clean scans replace the
                // baseline and prune removed stores; partial scans merge successes and preserve roots
                // for stores that could not be read.
                var storeRootSaved = storeResult.Errors.Count == 0
                    ? StoreFilterSettings.SaveEnabledStoreEntries(storeResult.Stores)
                    : StoreFilterSettings.MergeStoreRoots(storeResult.Stores);
                var capSaved = FrequentTargetStore.SaveMaxCount(form.MaxFrequentCount);
                var frequentSaved = FrequentTargetStore.ReplaceAll(form.FrequentTargets);
                var undoCapSaved = UndoStore.SaveMaxCount(form.MaxUndoCount);
                var undoCleared = !form.ClearUndoHistoryRequested || UndoStore.Save(new List<UndoEntry>());
                saved = storeSaved && storeRootSaved && capSaved && frequentSaved && undoCapSaved && undoCleared;
            }

            // The undo cap or a clear may have changed whether anything is undoable.
            undoChanged();

            // The data-file selection may have changed, so drop the cached folder list and
            // re-enumerate on the next Quick Move / Go to Folder.
            OutlookFolderEnumerator.InvalidateCache();

            if (!saved)
            {
                MessageBox.Show("Your selection could not be saved. Check the Quick Move log for details.", "Quick Move", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (storeResult.Errors.Count > 0)
            {
                MessageBox.Show(
                    "Settings saved. Some Outlook data files could not be read; their existing entries were kept. "
                    + "If Outlook is busy, reopen Settings in a minute to finish syncing.",
                    "Quick Move",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
        }
    }
}
