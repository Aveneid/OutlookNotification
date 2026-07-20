using System;
using System.Collections.Generic;
using System.Media;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookNotificationAddIn
{
	public partial class ThisAddIn
	{
		private List<Outlook.Items> monitoredInboxes = new List<Outlook.Items>();
		NotificationForm nf = null;
		Outlook.MailItem clickMail = null;
		private SettingsData settings;
		private void ThisAddIn_Startup(object sender, System.EventArgs e)
		{
			// Load settings from disk (if any)
			settings = SettingsService.Load();

			// If user defined listeners, monitor their folders
			if (settings != null && settings.Listeners != null && settings.Listeners.Count > 0)
			{
				foreach (var listener in settings.Listeners)
				{
					if (listener.MonitoredFolders == null) continue;
					foreach (var path in listener.MonitoredFolders)
					{
						var f = FindFolderByFullPath(path);
						if (f != null)
							MonitorFolder(f);
					}
				}
			}
			else
			{
				// existing heuristic fallback
				foreach (Outlook.MAPIFolder mailbox in Application.Session.Folders)
				{
					if (mailbox.FullFolderPath.Contains("technolog"))
					{
						foreach (Outlook.MAPIFolder folder in mailbox.Folders)
						{
							if (folder.Name.ToLower().Contains("odbiorcza"))
							{
								MonitorFolder(folder);
							}
						}
					}
				}
			}
		}

		private void MonitorFolder(Outlook.MAPIFolder folder)
		{
			if (folder != null)
			{
				Outlook.Items items = folder.Items;
				items.ItemAdd += new Outlook.ItemsEvents_ItemAddEventHandler(Items_ItemAdd);
				monitoredInboxes.Add(items);
				System.Diagnostics.Debug.WriteLine($"Monitoring inbox: {folder.FullFolderPath}");
			}
		}
		void resetNF(object sender, EventArgs e)
		{
			nf = null;
		}

		void openMail(object sender, EventArgs e)
		{
			clickMail.Display(false);
			nf.Close();
		}

		private void Items_ItemAdd(object Item)
		{
			Outlook.MailItem newMail = Item as Outlook.MailItem;
			if (newMail == null || nf != null)
				return;

			// Evaluate listeners matching for the folder where mail arrived
			if (settings == null) settings = SettingsService.Load();
			bool shown = false;
			string folderPath = null;
			try { folderPath = (newMail.Parent as Outlook.MAPIFolder)?.FullFolderPath; } catch { }
			if (settings != null && settings.Listeners != null)
			{
				foreach (var listener in settings.Listeners)
				{
					if (shown) break;
					if (listener.MonitoredFolders == null) continue;
					if (string.IsNullOrWhiteSpace(folderPath) || !listener.MonitoredFolders.Contains(folderPath))
						continue; // this listener not for this folder

					bool match = false;
					// sender match
					if (!string.IsNullOrWhiteSpace(listener.Sender))
					{
						string configured = listener.Sender.Trim();
						if (configured.Contains("@"))
						{
							if (!string.IsNullOrWhiteSpace(newMail.SenderEmailAddress) && newMail.SenderEmailAddress.IndexOf(configured, System.StringComparison.OrdinalIgnoreCase) >= 0)
								match = true;
						}
						else
						{
							if (!string.IsNullOrWhiteSpace(newMail.SenderName) && newMail.SenderName.IndexOf(configured, System.StringComparison.OrdinalIgnoreCase) >= 0)
								match = true;
						}
					}

					// topic match
					if (!match && !string.IsNullOrWhiteSpace(listener.Topic))
					{
						if (!string.IsNullOrWhiteSpace(newMail.Subject) && newMail.Subject.IndexOf(listener.Topic, System.StringComparison.OrdinalIgnoreCase) >= 0)
							match = true;
					}

					if (match)
					{
						string displaySender = !string.IsNullOrWhiteSpace(newMail.SenderEmailAddress) ? newMail.SenderEmailAddress : newMail.SenderName;
						nf = new NotificationForm(displaySender ?? "", newMail.Subject ?? newMail.ConversationTopic ?? "", newMail.Body ?? "");
						SystemSounds.Question.Play();
						nf.Show();
						nf.TopMost = true;
						nf.FormClosed += resetNF;
						foreach (Control c in nf.Controls)
						{
							c.Click += openMail;
						}
						clickMail = newMail;
						shown = true;
					}
				}
			}
		}

		public void ShowSettingsWindow()
		{
			using (var dlg = new SettingsForm(settings, Application))
			{
				if (dlg.ShowDialog() == DialogResult.OK)
				{
					settings = dlg.Settings;
					SettingsService.Save(settings);
					// reconfigure monitored folders according to listeners
					foreach (Outlook.Items items in monitoredInboxes)
					{
						items.ItemAdd -= new Outlook.ItemsEvents_ItemAddEventHandler(Items_ItemAdd);
					}
					monitoredInboxes.Clear();
					if (settings != null && settings.Listeners != null)
					{
						foreach (var listener in settings.Listeners)
						{
							if (listener.MonitoredFolders == null) continue;
							foreach (var path in listener.MonitoredFolders)
							{
								var f = FindFolderByFullPath(path);
								if (f != null) MonitorFolder(f);
							}
						}
					}
				}
			}
		}

		private Outlook.MAPIFolder FindFolderByFullPath(string fullPath)
		{
			if (string.IsNullOrWhiteSpace(fullPath)) return null;
			try
			{
				foreach (Outlook.MAPIFolder root in Application.Session.Folders)
				{
					if (string.Equals(root.FullFolderPath, fullPath, System.StringComparison.OrdinalIgnoreCase))
						return root;
					var found = FindInChildren(root, fullPath);
					if (found != null) return found;
				}
			}
			catch { }
			return null;
		}

		private Outlook.MAPIFolder FindInChildren(Outlook.MAPIFolder folder, string fullPath)
		{
			try
			{
				foreach (Outlook.MAPIFolder child in folder.Folders)
				{
					if (string.Equals(child.FullFolderPath, fullPath, System.StringComparison.OrdinalIgnoreCase))
						return child;
					var deeper = FindInChildren(child, fullPath);
					if (deeper != null) return deeper;
				}
			}
			catch { }
			return null;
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
			Startup += new System.EventHandler(ThisAddIn_Startup);
			Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
		}

		#endregion
	}
}
