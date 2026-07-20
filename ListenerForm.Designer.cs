using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace OutlookNotificationAddIn
{
    partial class ListenerForm
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        private System.Windows.Forms.TextBox txtSender;
        private System.Windows.Forms.TextBox txtReceiver;
        private System.Windows.Forms.TextBox txtTopic;
        private System.Windows.Forms.TreeView tvFolders;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button btnOk;
        private System.Windows.Forms.Button btnCancel;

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
			this.txtSender = new System.Windows.Forms.TextBox();
			this.txtReceiver = new System.Windows.Forms.TextBox();
			this.txtTopic = new System.Windows.Forms.TextBox();
			this.tvFolders = new System.Windows.Forms.TreeView();
			this.btnRefresh = new System.Windows.Forms.Button();
			this.btnOk = new System.Windows.Forms.Button();
			this.btnCancel = new System.Windows.Forms.Button();
			this.label1 = new System.Windows.Forms.Label();
			this.label2 = new System.Windows.Forms.Label();
			this.label3 = new System.Windows.Forms.Label();
			this.label4 = new System.Windows.Forms.Label();
			this.SuspendLayout();
			// 
			// txtSender
			// 
			this.txtSender.Location = new System.Drawing.Point(12, 35);
			this.txtSender.Name = "txtSender";
			this.txtSender.Size = new System.Drawing.Size(600, 20);
			this.txtSender.TabIndex = 0;
			// 
			// txtReceiver
			// 
			this.txtReceiver.Location = new System.Drawing.Point(12, 85);
			this.txtReceiver.Name = "txtReceiver";
			this.txtReceiver.Size = new System.Drawing.Size(600, 20);
			this.txtReceiver.TabIndex = 1;
			// 
			// txtTopic
			// 
			this.txtTopic.Location = new System.Drawing.Point(12, 135);
			this.txtTopic.Name = "txtTopic";
			this.txtTopic.Size = new System.Drawing.Size(600, 20);
			this.txtTopic.TabIndex = 2;
			// 
			// tvFolders
			// 
			this.tvFolders.CheckBoxes = true;
			this.tvFolders.Location = new System.Drawing.Point(12, 185);
			this.tvFolders.Name = "tvFolders";
			this.tvFolders.Size = new System.Drawing.Size(600, 260);
			this.tvFolders.TabIndex = 3;
			// 
			// btnRefresh
			// 
			this.btnRefresh.Location = new System.Drawing.Point(12, 450);
			this.btnRefresh.Name = "btnRefresh";
			this.btnRefresh.Size = new System.Drawing.Size(120, 23);
			this.btnRefresh.TabIndex = 4;
			this.btnRefresh.Text = "Refresh folders";
			// 
			// btnOk
			// 
			this.btnOk.DialogResult = System.Windows.Forms.DialogResult.OK;
			this.btnOk.Location = new System.Drawing.Point(432, 450);
			this.btnOk.Name = "btnOk";
			this.btnOk.Size = new System.Drawing.Size(90, 23);
			this.btnOk.TabIndex = 5;
			this.btnOk.Text = "OK";
			// 
			// btnCancel
			// 
			this.btnCancel.DialogResult = System.Windows.Forms.DialogResult.Cancel;
			this.btnCancel.Location = new System.Drawing.Point(532, 450);
			this.btnCancel.Name = "btnCancel";
			this.btnCancel.Size = new System.Drawing.Size(90, 23);
			this.btnCancel.TabIndex = 6;
			this.btnCancel.Text = "Cancel";
			// 
			// label1
			// 
			this.label1.AutoSize = true;
			this.label1.Location = new System.Drawing.Point(12, 19);
			this.label1.Name = "label1";
			this.label1.Size = new System.Drawing.Size(41, 13);
			this.label1.TabIndex = 7;
			this.label1.Text = "Sender";
			// 
			// label2
			// 
			this.label2.AutoSize = true;
			this.label2.Location = new System.Drawing.Point(12, 69);
			this.label2.Name = "label2";
			this.label2.Size = new System.Drawing.Size(50, 13);
			this.label2.TabIndex = 8;
			this.label2.Text = "Receiver";
			// 
			// label3
			// 
			this.label3.AutoSize = true;
			this.label3.Location = new System.Drawing.Point(12, 119);
			this.label3.Name = "label3";
			this.label3.Size = new System.Drawing.Size(34, 13);
			this.label3.TabIndex = 9;
			this.label3.Text = "Topic";
			// 
			// label4
			// 
			this.label4.AutoSize = true;
			this.label4.Location = new System.Drawing.Point(12, 169);
			this.label4.Name = "label4";
			this.label4.Size = new System.Drawing.Size(90, 13);
			this.label4.TabIndex = 10;
			this.label4.Text = "Folders to monitor";
			// 
			// ListenerForm
			// 
			this.ClientSize = new System.Drawing.Size(640, 490);
			this.Controls.Add(this.label4);
			this.Controls.Add(this.label3);
			this.Controls.Add(this.label2);
			this.Controls.Add(this.label1);
			this.Controls.Add(this.txtSender);
			this.Controls.Add(this.txtReceiver);
			this.Controls.Add(this.txtTopic);
			this.Controls.Add(this.tvFolders);
			this.Controls.Add(this.btnRefresh);
			this.Controls.Add(this.btnOk);
			this.Controls.Add(this.btnCancel);
			this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
			this.Name = "ListenerForm";
			this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
			this.ResumeLayout(false);
			this.PerformLayout();

        }

		#endregion

		private Label label1;
		private Label label2;
		private Label label3;
		private Label label4;
	}
}
