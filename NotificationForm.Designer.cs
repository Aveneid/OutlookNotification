namespace OutlookNotificationAddIn
{
	partial class NotificationForm
	{
		/// <summary>
		/// Required designer variable.
		/// </summary>
		private System.ComponentModel.IContainer components = null;

		/// <summary>
		/// Clean up any resources being used.
		/// </summary>
		/// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
		protected override void Dispose(bool disposing)
		{
			if (disposing && (components != null))
			{
				components.Dispose();
			}
			base.Dispose(disposing);
		}

		#region Windows Form Designer generated code

		/// <summary>
		/// Required method for Designer support - do not modify
		/// the contents of this method with the code editor.
		/// </summary>
		private void InitializeComponent()
		{
			this.labelSender = new System.Windows.Forms.Label();
			this.labelSubject = new System.Windows.Forms.TextBox();
			this.transparentPanel1 = new OutlookNotificationAddIn.TransparentPanel();
			this.SuspendLayout();
			// 
			// labelSender
			// 
			this.labelSender.AutoSize = true;
			this.labelSender.Font = new System.Drawing.Font("Segoe UI", 12F, System.Drawing.FontStyle.Bold);
			this.labelSender.Location = new System.Drawing.Point(12, 9);
			this.labelSender.Name = "labelSender";
			this.labelSender.Size = new System.Drawing.Size(36, 21);
			this.labelSender.TabIndex = 0;
			this.labelSender.Text = "Od:";
			// 
			// labelSubject
			// 
			this.labelSubject.BackColor = System.Drawing.Color.RosyBrown;
			this.labelSubject.BorderStyle = System.Windows.Forms.BorderStyle.None;
			this.labelSubject.Enabled = false;
			this.labelSubject.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold);
			this.labelSubject.Location = new System.Drawing.Point(16, 33);
			this.labelSubject.Multiline = true;
			this.labelSubject.Name = "labelSubject";
			this.labelSubject.ReadOnly = true;
			this.labelSubject.Size = new System.Drawing.Size(306, 104);
			this.labelSubject.TabIndex = 1;
			// 
			// transparentPanel1
			// 
			this.transparentPanel1.Location = new System.Drawing.Point(-1, -3);
			this.transparentPanel1.Name = "transparentPanel1";
			this.transparentPanel1.Size = new System.Drawing.Size(339, 155);
			this.transparentPanel1.TabIndex = 2;
			// 
			// NotificationForm
			// 
			this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
			this.BackColor = System.Drawing.Color.IndianRed;
			this.ClientSize = new System.Drawing.Size(334, 149);
			this.Controls.Add(this.transparentPanel1);
			this.Controls.Add(this.labelSubject);
			this.Controls.Add(this.labelSender);
			this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedToolWindow;
			this.Name = "NotificationForm";
			this.ShowInTaskbar = false;
			this.Text = "Nowe powiadomienie - zgłoszenie błędu";
			this.TopMost = true;
			this.Load += new System.EventHandler(this.NotificationForm_Load);
			this.ResumeLayout(false);
			this.PerformLayout();

		}

		#endregion

		private System.Windows.Forms.Label labelSender;
		private System.Windows.Forms.TextBox labelSubject;
		private OutlookNotificationAddIn.TransparentPanel transparentPanel1;
	}
}