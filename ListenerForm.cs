using System;
using System.Collections.Generic;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookNotificationAddIn
{
	public partial class ListenerForm : Form
	{
		private Outlook.Application outlookApp;

		public ListenerData Listener { get; private set; }

		public ListenerForm(ListenerData data, Outlook.Application application)
		{
			InitializeComponent();

			Text = "Listener";
			outlookApp = application;

			// wire events
			btnRefresh.Click += BtnRefresh_Click;
			btnOk.Click += BtnOk_Click;

			Listener = data ?? new ListenerData();

			// ensure list is not null
			if (Listener.MonitoredFolders == null)
				Listener.MonitoredFolders = new List<string>();

			// populate controls
			txtSender.Text = Listener.Sender;
			txtReceiver.Text = Listener.Receiver;
			txtTopic.Text = Listener.Topic;

			PopulateFolderTree();
		}

		private void BtnRefresh_Click(object sender, EventArgs e)
		{
			PopulateFolderTree();
		}

		private void PopulateFolderTree()
		{
			tvFolders.Nodes.Clear();
			if (outlookApp == null || outlookApp.Session == null)
				return;

			try
			{
				Outlook.Folders roots = outlookApp.Session.Folders;
				foreach (Outlook.MAPIFolder root in roots)
				{
					var node = new TreeNode(root.Name) { Tag = root.FullFolderPath };
					node.Checked = Listener.MonitoredFolders != null && Listener.MonitoredFolders.Contains(root.FullFolderPath);
					tvFolders.Nodes.Add(node);
					AddChildNodes(node, root);
				}
			}
			catch
			{
			}
			tvFolders.ExpandAll();
		}

		private void AddChildNodes(TreeNode parentNode, Outlook.MAPIFolder folder)
		{
			try
			{
				Outlook.Folders subs = folder.Folders;
				foreach (Outlook.MAPIFolder sub in subs)
				{
					var node = new TreeNode(sub.Name) { Tag = sub.FullFolderPath };
					node.Checked = Listener.MonitoredFolders != null && Listener.MonitoredFolders.Contains(sub.FullFolderPath);
					parentNode.Nodes.Add(node);
					AddChildNodes(node, sub);
				}
			}
			catch { }
		}

		private void BtnOk_Click(object sender, EventArgs e)
		{
			Listener.Sender = txtSender.Text.Trim();
			Listener.Receiver = txtReceiver.Text.Trim();
			Listener.Topic = txtTopic.Text.Trim();
			var selected = new List<string>();
			CollectChecked(tvFolders.Nodes, selected);
			Listener.MonitoredFolders = selected;
			DialogResult = DialogResult.OK;
			Close();
		}

		private void CollectChecked(TreeNodeCollection nodes, List<string> output)
		{
			foreach (TreeNode n in nodes)
			{
				if (n.Checked && n.Tag is string path)
					output.Add(path);
				if (n.Nodes != null && n.Nodes.Count > 0)
					CollectChecked(n.Nodes, output);
			}
		}
	}
}
