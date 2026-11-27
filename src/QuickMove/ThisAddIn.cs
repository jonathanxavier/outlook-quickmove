using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using Outlook = Microsoft.Office.Interop.Outlook;
using Office = Microsoft.Office.Core;
using System.Windows.Forms;
using Microsoft.Office.Interop.Outlook;
using System.Diagnostics;

namespace QuickMove
{
    public partial class ThisAddIn
    {
        public static string version = "2.1.0";

        private CustomRibbon customRibbon;
        private KeyboardShortcutManager shortcutManager;

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            shortcutManager = new KeyboardShortcutManager(this.Application, quickMoveCalled, quickBrowseCalled);
            LoadConfiguredShortcuts();
            shortcutManager.Install();
        }

        private void LoadConfiguredShortcuts()
        {
            ShortcutBinding moveBinding = ShortcutBinding.ParseOrDefault(
                Properties.Settings.Default.QuickMoveShortcut,
                ShortcutBinding.DefaultQuickMove);

            ShortcutBinding browseBinding = ShortcutBinding.ParseOrDefault(
                Properties.Settings.Default.QuickBrowseShortcut,
                ShortcutBinding.DefaultQuickBrowse);

            if (!moveBinding.IsEmpty && moveBinding.Equals(browseBinding))
            {
                browseBinding = ShortcutBinding.Empty;
            }

            shortcutManager?.UpdateBindings(moveBinding, browseBinding);
        }

        public string GetQuickMoveShortcutDisplay()
        {
            return shortcutManager != null
                ? shortcutManager.QuickMoveBinding.ToDisplayString()
                : ShortcutBinding.DefaultQuickMove;
        }

        public string GetQuickBrowseShortcutDisplay()
        {
            return shortcutManager != null
                ? shortcutManager.QuickBrowseBinding.ToDisplayString()
                : ShortcutBinding.DefaultQuickBrowse;
        }

        public void shortcutSettingsCalled()
        {
            ShortcutBinding currentMove = shortcutManager != null
                ? shortcutManager.QuickMoveBinding
                : ShortcutBinding.ParseOrDefault(Properties.Settings.Default.QuickMoveShortcut, ShortcutBinding.DefaultQuickMove);

            ShortcutBinding currentBrowse = shortcutManager != null
                ? shortcutManager.QuickBrowseBinding
                : ShortcutBinding.ParseOrDefault(Properties.Settings.Default.QuickBrowseShortcut, ShortcutBinding.DefaultQuickBrowse);

            shortcutManager?.SetModalOpen(true);
            try
            {
                var settingsWindow = new ShortcutSettingsWindow(currentMove, currentBrowse);
                if (settingsWindow.ShowDialog() == true)
                {
                    Properties.Settings.Default.QuickMoveShortcut = settingsWindow.QuickMoveShortcut.IsEmpty
                        ? "None"
                        : settingsWindow.QuickMoveShortcut.ToString();
                    Properties.Settings.Default.QuickBrowseShortcut = settingsWindow.QuickBrowseShortcut.IsEmpty
                        ? "None"
                        : settingsWindow.QuickBrowseShortcut.ToString();

                    try
                    {
                        Properties.Settings.Default.Save();
                    }
                    catch (System.Exception ex)
                    {
                        MessageBox.Show("Unable to persist shortcut settings: " + ex.Message);
                    }

                    shortcutManager?.UpdateBindings(settingsWindow.QuickMoveShortcut, settingsWindow.QuickBrowseShortcut);
                    customRibbon?.InvalidateRibbon();
                }
            }
            finally
            {
                shortcutManager?.SetModalOpen(false);
            }
        }

        // call this to invoke the add-in
        public void quickMoveCalled()
        {
            Outlook.Explorer activeExplorer = this.Application.ActiveExplorer();
            Outlook.Folder current_folder = activeExplorer?.CurrentFolder as Outlook.Folder;
            if (current_folder == null)
            {
                return;
            }

            // if is table view
            if (current_folder.CurrentView.ViewType == Outlook.OlViewType.olTableView)
            {
                Outlook.TableView current_view = current_folder.CurrentView as Outlook.TableView;
                if (current_view.ShowConversationByDate == true)
                {
                    Outlook.Folder rootFolder = Application.Session.DefaultStore.GetRootFolder() as Outlook.Folder;

                    List<string> allfolders = ListAllFolders(rootFolder);

                    bool folderConfirmed;
                    string selectedFolder;
                    shortcutManager?.SetModalOpen(true);
                    try
                    {
                        var form = new FolderSelector(allfolders);
                        folderConfirmed = form.ShowDialog() == true;
                        selectedFolder = form.selectedFolder;
                    }
                    finally
                    {
                        shortcutManager?.SetModalOpen(false);
                    }

                    if (folderConfirmed)
                    {

                        Outlook.MAPIFolder foundFolder = findFolderByName(selectedFolder, rootFolder.Folders);

                        if (foundFolder != null)
                        {
                            Outlook.Selection selection = activeExplorer.Selection;
                            Outlook.Selection convHeaders = selection.GetSelection(Outlook.OlSelectionContents.olConversationHeaders) as Outlook.Selection;

                            if (convHeaders.Count >= 1)
                            {
                                foreach (Outlook.ConversationHeader convHeader in convHeaders)
                                {
                                    Outlook.SimpleItems items = convHeader.GetItems();
                                    for (int i = 1; i <= items.Count; i++)
                                    {
                                        if (items[i] is Outlook.MailItem)
                                        {
                                            Outlook.MailItem mail = items[i] as Outlook.MailItem;

                                            try
                                            {
                                                mail.Move(foundFolder);
                                            }
                                            catch (System.Exception ex)
                                            {
                                                MessageBox.Show(ex.Message);
                                            }
                                        }
                                    }
                                }
                            }
                            else
                            {
                                // Move items that are not conversation items
                                foreach (MailItem item in selection)
                                {
                                    try
                                    {
                                        item.Move(foundFolder);
                                    }
                                    catch (System.Exception ex)
                                    {
                                        MessageBox.Show(ex.Message);
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }

        // call this to invoke quickbrowse
        public void quickBrowseCalled()
        {
            Outlook.Explorer activeExplorer = this.Application.ActiveExplorer();
            Outlook.Folder current_folder = activeExplorer?.CurrentFolder as Outlook.Folder;
            if (current_folder == null)
            {
                return;
            }

            // if is table view
            if (current_folder.CurrentView.ViewType == Outlook.OlViewType.olTableView)
            {
                Outlook.TableView current_view = current_folder.CurrentView as Outlook.TableView;
                if (current_view.ShowConversationByDate == true)
                {
                    Outlook.Folder rootFolder = Application.Session.DefaultStore.GetRootFolder() as Outlook.Folder;

                    List<string> allfolders = ListAllFolders(rootFolder);

                    bool folderConfirmed;
                    string selectedFolder;
                    shortcutManager?.SetModalOpen(true);
                    try
                    {
                        var form = new FolderSelector(allfolders);
                        folderConfirmed = form.ShowDialog() == true;
                        selectedFolder = form.selectedFolder;
                    }
                    finally
                    {
                        shortcutManager?.SetModalOpen(false);
                    }

                    if (folderConfirmed)
                    {

                        Outlook.MAPIFolder foundFolder = findFolderByName(selectedFolder, rootFolder.Folders);

                        if (foundFolder != null)
                        {
                            activeExplorer.CurrentFolder = foundFolder;
                        }
                    }
                }
            }
        }

        // search folder by name
        private MAPIFolder findFolderByName(string folderPath, Folders folders)
        {
            string dir = folderPath.Substring(0, folderPath.Substring(4).IndexOf("\\") + 4);
            try
            {
                foreach (MAPIFolder mf in folders)
                {
                    if (!(mf.FullFolderPath.StartsWith(dir))) continue;
                    if (mf.FullFolderPath == folderPath) return mf;
                    else
                    {
                        MAPIFolder temp = findFolderByName(folderPath, mf.Folders);
                        if (temp != null)
                            return temp;
                    }
                }
                return null;
            }
            catch { return null; }
        }

        // Returns a list of strings of all folders in a mailbox folder
        public static List<string> ListAllFolders(Outlook.MAPIFolder rootFolder)
        {
            List<string> folderNames = new List<string>();

            // Call a recursive function to list all subfolders.
            ListSubfoldersNoIndent(rootFolder, folderNames);

            return folderNames;
        }

        private static void ListSubfoldersNoIndent(Outlook.MAPIFolder folder, List<string> folderNames)
        {
            // Add the name of the folder to the list.
            if (folder.DefaultItemType == OlItemType.olMailItem)
            {
                folderNames.Add(folder.FolderPath);
            }

            // Call this function recursively for each subfolder.
            foreach (Outlook.MAPIFolder subfolder in folder.Folders)
            {
                ListSubfoldersNoIndent(subfolder, folderNames);
            }
        }

        // creates the ribbon in the outlook ui
        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            customRibbon = new CustomRibbon();
            return customRibbon;
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            shortcutManager?.Dispose();
            shortcutManager = null;
        }

        #region Code généré par VSTO

        /// <summary>
        /// Méthode requise pour la prise en charge du concepteur - ne modifiez pas
        /// le contenu de cette méthode avec l'éditeur de code.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        
        #endregion
    }
}
