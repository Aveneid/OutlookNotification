using Microsoft.Office.Tools.Ribbon;
using System;

namespace OutlookNotificationAddIn
{
	public partial class SettingsRibbon : RibbonBase
	{
		private RibbonTab tabAddin;
		private RibbonGroup groupSettings;
		private RibbonButton btnSettings;

		public SettingsRibbon()
			: base(Globals.Factory.GetRibbonFactory())
		{
			InitializeComponent();
		}

		// Required ctor for VSTO runtime
		public SettingsRibbon(RibbonFactory factory)
			: base(factory)
		{
			InitializeComponent();
		}

		private void InitializeComponent()
		{
			tabAddin = Factory.CreateRibbonTab();
			groupSettings = Factory.CreateRibbonGroup();
			btnSettings = Factory.CreateRibbonButton();

			// tab
			tabAddin.Label = "Shared Mailbox Notification";
			tabAddin.Name = "tabAddin";

			// show this ribbon in Outlook Explorer windows (mail view)
			RibbonType = "Microsoft.Outlook.Explorer";

			// group
			groupSettings.Label = "Notifications";
			groupSettings.Name = "groupSettings";

			// button
			btnSettings.Label = "Settings";
			btnSettings.Name = "btnSettings";
			btnSettings.Click += new RibbonControlEventHandler(BtnSettings_Click);
			//this.btnSettings.Image =
			groupSettings.Items.Add(btnSettings);
			tabAddin.Groups.Add(groupSettings);
			Tabs.Add(tabAddin);
		}

		private void BtnSettings_Click(object sender, RibbonControlEventArgs e)
		{
			try
			{
				Globals.ThisAddIn.ShowSettingsWindow();
			}
			catch (Exception ex)
			{
				System.Windows.Forms.MessageBox.Show("Unable to open settings: " + ex.Message);
			}
		}
	}

	partial class ThisRibbonCollection
	{
		internal SettingsRibbon SettingsRibbon
		{
			get { return GetRibbon<SettingsRibbon>(); }
		}
	}
}
