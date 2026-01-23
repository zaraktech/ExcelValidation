namespace DataCleanup
{
    partial class Form1
    {
        /// <summary>
        ///  Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        ///  Clean up any resources being used.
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
        ///  Required method for Designer support - do not modify
        ///  the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            btnBrowse = new Button();
            btnExecute = new Button();
            txtFileName = new TextBox();
            openFileDialog1 = new OpenFileDialog();
            dtpExpiry = new DateTimePicker();
            SuspendLayout();
            // 
            // btnBrowse
            // 
            btnBrowse.Location = new Point(377, 22);
            btnBrowse.Name = "btnBrowse";
            btnBrowse.Size = new Size(143, 34);
            btnBrowse.TabIndex = 0;
            btnBrowse.Text = "Browse";
            btnBrowse.UseVisualStyleBackColor = true;
            btnBrowse.Click += btnBrowse_Click;
            // 
            // btnExecute
            // 
            btnExecute.Location = new Point(754, 25);
            btnExecute.Name = "btnExecute";
            btnExecute.Size = new Size(143, 34);
            btnExecute.TabIndex = 1;
            btnExecute.Text = "Generate";
            btnExecute.UseVisualStyleBackColor = true;
            btnExecute.Click += btnExecute_Click;
            // 
            // txtFileName
            // 
            txtFileName.Location = new Point(39, 22);
            txtFileName.Name = "txtFileName";
            txtFileName.Size = new Size(332, 31);
            txtFileName.TabIndex = 2;
            // 
            // openFileDialog1
            // 
            openFileDialog1.FileName = "openFileDialog1";
            // 
            // dtpExpiry
            // 
            dtpExpiry.Location = new Point(526, 25);
            dtpExpiry.Name = "dtpExpiry";
            dtpExpiry.Size = new Size(213, 31);
            dtpExpiry.TabIndex = 3;
            // 
            // Form1
            // 
            AutoScaleDimensions = new SizeF(10F, 25F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(907, 88);
            Controls.Add(dtpExpiry);
            Controls.Add(txtFileName);
            Controls.Add(btnExecute);
            Controls.Add(btnBrowse);
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            Name = "Form1";
            StartPosition = FormStartPosition.CenterScreen;
            Text = "GTMS Generate Cleanup Data";
            ResumeLayout(false);
            PerformLayout();
        }

        #endregion

        private Button btnBrowse;
        private Button btnExecute;
        private TextBox txtFileName;
        private OpenFileDialog openFileDialog1;
        private DateTimePicker dtpExpiry;
    }
}
