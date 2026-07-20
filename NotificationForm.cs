using System;
using System.Drawing;
using System.Windows.Forms;

namespace OutlookNotificationAddIn
{
	public partial class NotificationForm : Form
	{
		public NotificationForm(string sender, string subject, string bodyPreview)
		{
			InitializeComponent();
			labelSender.Text = $"Od: {sender}";
			labelSubject.Text = subject;

			// Position the form in the bottom right corner
			StartPosition = FormStartPosition.Manual;
			int screenWidth = Screen.PrimaryScreen.WorkingArea.Width;
			int screenHeight = Screen.PrimaryScreen.WorkingArea.Height;
			Location = new Point(screenWidth - Width - 10, screenHeight - Height - 10);
			transparentPanel1.Size = Size;

		}

		private void NotificationForm_Load(object sender, EventArgs e)
		{

		}
	}
}
