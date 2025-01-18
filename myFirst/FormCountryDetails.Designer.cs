namespace myFirst
{
    partial class FrmCountryDetails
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
            label2 = new Label();
            TxtName = new TextBox();
            label4 = new Label();
            TxtAllocated = new TextBox();
            BtnSave = new Button();
            BtnCancel = new Button();
            TxtRank = new TextBox();
            label1 = new Label();
            TxtSName = new TextBox();
            label3 = new Label();
            label5 = new Label();
            TxtDrawn = new TextBox();
            BtnCLookup = new Button();
            SuspendLayout();
            // 
            // label2
            // 
            label2.AutoSize = true;
            label2.Location = new Point(117, 7);
            label2.Name = "label2";
            label2.Size = new Size(107, 20);
            label2.TabIndex = 3;
            label2.Text = "Country Name:";
            // 
            // TxtName
            // 
            TxtName.Location = new Point(117, 27);
            TxtName.Name = "TxtName";
            TxtName.Size = new Size(253, 27);
            TxtName.TabIndex = 2;
            // 
            // label4
            // 
            label4.AutoSize = true;
            label4.Location = new Point(20, 64);
            label4.Name = "label4";
            label4.Size = new Size(147, 20);
            label4.TabIndex = 7;
            label4.Text = "Allocated Team Size:";
            // 
            // TxtAllocated
            // 
            TxtAllocated.Location = new Point(20, 87);
            TxtAllocated.Name = "TxtAllocated";
            TxtAllocated.Size = new Size(147, 27);
            TxtAllocated.TabIndex = 6;
            TxtAllocated.KeyPress += TxtAllocated_KeyPress;
            // 
            // BtnSave
            // 
            BtnSave.Location = new Point(415, 157);
            BtnSave.Name = "BtnSave";
            BtnSave.Size = new Size(94, 29);
            BtnSave.TabIndex = 10;
            BtnSave.Text = "Save";
            BtnSave.UseVisualStyleBackColor = true;
            BtnSave.Click += BtnSave_Click_1;
            // 
            // BtnCancel
            // 
            BtnCancel.Location = new Point(315, 157);
            BtnCancel.Name = "BtnCancel";
            BtnCancel.Size = new Size(94, 29);
            BtnCancel.TabIndex = 11;
            BtnCancel.Text = "Cancel";
            BtnCancel.UseVisualStyleBackColor = true;
            BtnCancel.Click += BtnCancel_Click_1;
            // 
            // TxtRank
            // 
            TxtRank.Location = new Point(20, 27);
            TxtRank.Name = "TxtRank";
            TxtRank.Size = new Size(82, 27);
            TxtRank.TabIndex = 12;
            // 
            // label1
            // 
            label1.AutoSize = true;
            label1.Location = new Point(20, 8);
            label1.Name = "label1";
            label1.Size = new Size(41, 20);
            label1.TabIndex = 13;
            label1.Text = "Rank";
            // 
            // TxtSName
            // 
            TxtSName.Location = new Point(385, 27);
            TxtSName.Name = "TxtSName";
            TxtSName.Size = new Size(83, 27);
            TxtSName.TabIndex = 14;
            // 
            // label3
            // 
            label3.AutoSize = true;
            label3.Location = new Point(385, 7);
            label3.Name = "label3";
            label3.Size = new Size(88, 20);
            label3.TabIndex = 15;
            label3.Text = "Short Name";
            // 
            // label5
            // 
            label5.AutoSize = true;
            label5.Location = new Point(182, 67);
            label5.Name = "label5";
            label5.Size = new Size(52, 20);
            label5.TabIndex = 17;
            label5.Text = "Drawn";
            // 
            // TxtDrawn
            // 
            TxtDrawn.Location = new Point(182, 87);
            TxtDrawn.Name = "TxtDrawn";
            TxtDrawn.Size = new Size(83, 27);
            TxtDrawn.TabIndex = 16;
            TxtDrawn.KeyPress += TxtDrawn_KeyPress_1;
            // 
            // BtnCLookup
            // 
            BtnCLookup.Location = new Point(215, 157);
            BtnCLookup.Name = "BtnCLookup";
            BtnCLookup.Size = new Size(94, 29);
            BtnCLookup.TabIndex = 18;
            BtnCLookup.Text = "Lookup";
            BtnCLookup.UseVisualStyleBackColor = true;
            BtnCLookup.Click += BtnCLookup_Click;
            // 
            // FrmCountryDetails
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(521, 198);
            ControlBox = false;
            Controls.Add(BtnCLookup);
            Controls.Add(label5);
            Controls.Add(TxtDrawn);
            Controls.Add(label3);
            Controls.Add(TxtSName);
            Controls.Add(TxtRank);
            Controls.Add(label1);
            Controls.Add(BtnCancel);
            Controls.Add(BtnSave);
            Controls.Add(label4);
            Controls.Add(TxtAllocated);
            Controls.Add(label2);
            Controls.Add(TxtName);
            Name = "FrmCountryDetails";
            StartPosition = FormStartPosition.CenterParent;
            Text = "Country Details";
            Load += FrmCountryDetails_Load;
            ResumeLayout(false);
            PerformLayout();
        }

        #endregion
        private Label label2;
        private Label label4;
        private Button BtnSave;
        private Button BtnCancel;
        public TextBox TxtName;
        public TextBox TxtAllocated;
        public TextBox TxtRank;
        private Label label1;
        public TextBox TxtSName;
        private Label label3;
        private Label label5;
        public TextBox TxtDrawn;
        private Button BtnCLookup;
    }
}