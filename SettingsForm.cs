using System;
using System.Collections.Generic;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookNotificationAddIn
{
	public partial class SettingsForm : Form
	{
		private Outlook.Application outlookApp;

		public SettingsData Settings { get; private set; }

		public SettingsForm(SettingsData initial, Outlook.Application application)
		{
			InitializeComponent();

			Text = "Shared Mailbox Notification - Add-in settings";
			outlookApp = application;

			// wire events
			btnAdd.Click += BtnAdd_Click;
			btnEdit.Click += BtnEdit_Click;
			btnRemove.Click += BtnRemove_Click;
			btnSave.Click += BtnSave_Click;

			Settings = initial ?? new SettingsData();
			if (Settings.Listeners == null)
				Settings.Listeners = new List<ListenerData>();

			RefreshList();
		}

		private void RefreshList()
		{
			lbListeners.Items.Clear();
			foreach (var l in Settings.Listeners)
			{
				string desc = $"Sender: {l.Sender}, Topic: {l.Topic}, Folders: {l.MonitoredFolders?.Count ?? 0}";
				lbListeners.Items.Add(new ListBoxItem { Text = desc, Data = l });
			}
		}

		private void BtnAdd_Click(object sender, EventArgs e)
		{
			var ld = new ListenerData();
			using (var dlg = new ListenerForm(ld, outlookApp))
			{
				if (dlg.ShowDialog() == DialogResult.OK)
				{
					Settings.Listeners.Add(dlg.Listener);
					RefreshList();
				}
			}
		}

		private void BtnEdit_Click(object sender, EventArgs e)
		{
			if (lbListeners.SelectedItem is ListBoxItem item && item.Data is ListenerData ld)
			{
				using (var dlg = new ListenerForm(ld, outlookApp))
				{
					if (dlg.ShowDialog() == DialogResult.OK)
					{
						RefreshList();
					}
				}
			}
		}

		private void BtnRemove_Click(object sender, EventArgs e)
		{
			if (lbListeners.SelectedItem is ListBoxItem item && item.Data is ListenerData ld)
			{
				Settings.Listeners.Remove(ld);
				RefreshList();
			}
		}

		private void BtnSave_Click(object sender, EventArgs e)
		{
			// keep settings.Listeners as edited
			DialogResult = DialogResult.OK;
			Close();
		}

		private class ListBoxItem
		{
			public string Text { get; set; }
			public object Data { get; set; }
			public override string ToString() { return Text; }
		}
	}
}
