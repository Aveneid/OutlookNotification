namespace OutlookNotificationAddIn
{
    partial class SettingsForm
    {
        private System.ComponentModel.IContainer components = null;
        private System.Windows.Forms.ListBox lbListeners;
        private System.Windows.Forms.Button btnAdd;
        private System.Windows.Forms.Button btnEdit;
        private System.Windows.Forms.Button btnRemove;
        private System.Windows.Forms.Button btnSave;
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

        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            this.lbListeners = new System.Windows.Forms.ListBox();
            this.btnAdd = new System.Windows.Forms.Button();
            this.btnEdit = new System.Windows.Forms.Button();
            this.btnRemove = new System.Windows.Forms.Button();
            this.btnSave = new System.Windows.Forms.Button();
            this.btnCancel = new System.Windows.Forms.Button();
            this.SuspendLayout();
            // 
            // lbListeners
            // 
            this.lbListeners.Location = new System.Drawing.Point(12, 12);
            this.lbListeners.Size = new System.Drawing.Size(380, 300);
            // 
            // btnAdd
            // 
            this.btnAdd.Location = new System.Drawing.Point(404, 12);
            this.btnAdd.Size = new System.Drawing.Size(90, 23);
            this.btnAdd.Text = "Add";
            // 
            // btnEdit
            // 
            this.btnEdit.Location = new System.Drawing.Point(404, 52);
            this.btnEdit.Size = new System.Drawing.Size(90, 23);
            this.btnEdit.Text = "Edit";
            // 
            // btnRemove
            // 
            this.btnRemove.Location = new System.Drawing.Point(404, 92);
            this.btnRemove.Size = new System.Drawing.Size(90, 23);
            this.btnRemove.Text = "Remove";
            // 
            // btnSave
            // 
            this.btnSave.Location = new System.Drawing.Point(324, 324);
            this.btnSave.Size = new System.Drawing.Size(80, 23);
            this.btnSave.Text = "Save";
            this.btnSave.DialogResult = System.Windows.Forms.DialogResult.OK;
            // 
            // btnCancel
            // 
            this.btnCancel.Location = new System.Drawing.Point(412, 324);
            this.btnCancel.Size = new System.Drawing.Size(80, 23);
            this.btnCancel.Text = "Cancel";
            this.btnCancel.DialogResult = System.Windows.Forms.DialogResult.Cancel;

            // 
            // SettingsForm
            // 
            this.ClientSize = new System.Drawing.Size(520, 360);
            this.Controls.Add(this.lbListeners);
            this.Controls.Add(this.btnAdd);
            this.Controls.Add(this.btnEdit);
            this.Controls.Add(this.btnRemove);
            this.Controls.Add(this.btnSave);
            this.Controls.Add(this.btnCancel);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.ResumeLayout(false);
            this.PerformLayout();
        }

        #endregion
    }
}
