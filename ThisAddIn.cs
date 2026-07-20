
using Outlook = Microsoft.Office.Interop.Outlook;
using System.Windows.Forms;
using System.Collections.Generic;

namespace OutlookAddinTemplate
{
    public partial class ThisAddIn
    {
        private List<Outlook.Items> monitoredInboxes = new List<Outlook.Items>();

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            // Monitor primary inbox
            MonitorFolder(Application.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox) as Outlook.MAPIFolder);

            // Monitor shared mailboxes
            foreach (Outlook.Store store in Application.Session.Stores)
            {
                try
                {
                    // Check if the store is a delegate/shared mailbox
                    // This is a heuristic, a more robust check might involve MAPI properties
                    if (store.ExchangeStoreType == Outlook.OlExchangeStoreType.olExchangePublicFolder ||
                        store.ExchangeStoreType == Outlook.OlExchangeStoreType.olExchangeSharedMailbox)
                    {
                        Outlook.MAPIFolder sharedInbox = store.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox);
                        if (sharedInbox != null)
                        {
                            MonitorFolder(sharedInbox);
                        }
                    }
                    else if (store.DisplayName.ToLower().Contains("shared") || store.DisplayName.ToLower().Contains("delegate"))
                    {
                        // Heuristic for non-Exchange shared mailboxes or other delegate access
                        Outlook.MAPIFolder sharedInbox = store.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox);
                        if (sharedInbox != null)
                        {
                            MonitorFolder(sharedInbox);
                        }
                    }
                }
                catch (System.Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"Error monitoring store {store.DisplayName}: {ex.Message}");
                }
            }
        }

        private void MonitorFolder(Outlook.MAPIFolder folder)
        {
            if (folder != null)
            {
                Outlook.Items items = folder.Items;
                items.ItemAdd += new Outlook.ItemsEvents_ItemAddEventHandler(Items_ItemAdd);
                monitoredInboxes.Add(items); // Keep a reference to prevent garbage collection
                System.Diagnostics.Debug.WriteLine($"Monitoring inbox: {folder.FullFolderPath}");
            }
        }

        private void Items_ItemAdd(object Item)
        {
            Outlook.MailItem newMail = Item as Outlook.MailItem;

            if (newMail != null)
            {
                string senderEmailAddress = newMail.SenderEmailAddress;
                string targetSender = "xyz@company.org"; // Configure your target sender here

                if (senderEmailAddress.ToLower() == targetSender.ToLower())
                {
                    // --- START OF CUSTOM ACTION --- 
                    MessageBox.Show($"Email received from {senderEmailAddress} in {newMail.Parent.FolderPath}! Performing custom action.");
                    // Add your specific action here, e.g., logging, moving email, triggering another process
                    // For example:
                    // newMail.Move(Application.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderDeletedItems));
                    // --- END OF CUSTOM ACTION --- 
                }
            }
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            // Release event handlers and COM objects
            foreach (Outlook.Items items in monitoredInboxes)
            {
                items.ItemAdd -= new Outlook.ItemsEvents_ItemAddEventHandler(Items_ItemAdd);
                System.Runtime.InteropServices.Marshal.ReleaseComObject(items);
            }
            monitoredInboxes.Clear();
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
