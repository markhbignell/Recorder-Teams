namespace RecorderTeams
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCountryDetails));
            label2 = new Label();
            TxtName = new TextBox();
            label4 = new Label();
            BtnSave = new Button();
            BtnCancel = new Button();
            TxtSName = new TextBox();
            label3 = new Label();
            label5 = new Label();
            SpnTeamSize = new NumericUpDown();
            SpnDrawn = new NumericUpDown();
            ((System.ComponentModel.ISupportInitialize)SpnTeamSize).BeginInit();
            ((System.ComponentModel.ISupportInitialize)SpnDrawn).BeginInit();
            SuspendLayout();
            // 
            // label2
            // 
            label2.AutoSize = true;
            label2.Location = new Point(20, 7);
            label2.Name = "label2";
            label2.Size = new Size(92, 20);
            label2.TabIndex = 3;
            label2.Text = "Team Name:";
            // 
            // TxtName
            // 
            TxtName.Location = new Point(20, 27);
            TxtName.Name = "TxtName";
            TxtName.Size = new Size(253, 27);
            TxtName.TabIndex = 2;
            // 
            // label4
            // 
            label4.AutoSize = true;
            label4.Location = new Point(14, 64);
            label4.Name = "label4";
            label4.Size = new Size(79, 20);
            label4.TabIndex = 7;
            label4.Text = "Team Size:";
            // 
            // BtnSave
            // 
            BtnSave.Location = new Point(268, 134);
            BtnSave.Name = "BtnSave";
            BtnSave.Size = new Size(94, 29);
            BtnSave.TabIndex = 10;
            BtnSave.Text = "Save";
            BtnSave.UseVisualStyleBackColor = true;
            BtnSave.Click += BtnSave_Click_1;
            // 
            // BtnCancel
            // 
            BtnCancel.Location = new Point(168, 134);
            BtnCancel.Name = "BtnCancel";
            BtnCancel.Size = new Size(94, 29);
            BtnCancel.TabIndex = 11;
            BtnCancel.Text = "Cancel";
            BtnCancel.UseVisualStyleBackColor = true;
            BtnCancel.Click += BtnCancel_Click_1;
            // 
            // TxtSName
            // 
            TxtSName.Location = new Point(279, 27);
            TxtSName.Name = "TxtSName";
            TxtSName.Size = new Size(83, 27);
            TxtSName.TabIndex = 14;
            // 
            // label3
            // 
            label3.AutoSize = true;
            label3.Location = new Point(279, 7);
            label3.Name = "label3";
            label3.Size = new Size(57, 20);
            label3.TabIndex = 15;
            label3.Text = "Nation:";
            // 
            // label5
            // 
            label5.AutoSize = true;
            label5.Location = new Point(105, 67);
            label5.Name = "label5";
            label5.Size = new Size(52, 20);
            label5.TabIndex = 17;
            label5.Text = "Drawn";
            // 
            // SpnTeamSize
            // 
            SpnTeamSize.Location = new Point(20, 87);
            SpnTeamSize.Maximum = new decimal(new int[] { 7, 0, 0, 0 });
            SpnTeamSize.Minimum = new decimal(new int[] { 1, 0, 0, 0 });
            SpnTeamSize.Name = "SpnTeamSize";
            SpnTeamSize.Size = new Size(55, 27);
            SpnTeamSize.TabIndex = 18;
            SpnTeamSize.Value = new decimal(new int[] { 1, 0, 0, 0 });
            // 
            // SpnDrawn
            // 
            SpnDrawn.Location = new Point(105, 87);
            SpnDrawn.Maximum = new decimal(new int[] { 200, 0, 0, 0 });
            SpnDrawn.Minimum = new decimal(new int[] { 1, 0, 0, int.MinValue });
            SpnDrawn.Name = "SpnDrawn";
            SpnDrawn.Size = new Size(63, 27);
            SpnDrawn.TabIndex = 19;
            // 
            // FrmCountryDetails
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(384, 198);
            ControlBox = false;
            Controls.Add(SpnDrawn);
            Controls.Add(SpnTeamSize);
            Controls.Add(label5);
            Controls.Add(label3);
            Controls.Add(TxtSName);
            Controls.Add(BtnCancel);
            Controls.Add(BtnSave);
            Controls.Add(label4);
            Controls.Add(label2);
            Controls.Add(TxtName);
            Icon = (Icon)resources.GetObject("$this.Icon");
            Name = "FrmCountryDetails";
            StartPosition = FormStartPosition.CenterParent;
            Text = "Country Details";
            Load += FrmCountryDetails_Load;
            ((System.ComponentModel.ISupportInitialize)SpnTeamSize).EndInit();
            ((System.ComponentModel.ISupportInitialize)SpnDrawn).EndInit();
            ResumeLayout(false);
            PerformLayout();
        }

        #endregion
        private Label label2;
        private Label label4;
        private Button BtnSave;
        private Button BtnCancel;
        public TextBox TxtName;
        public TextBox TxtSName;
        private Label label3;
        private Label label5;
        public NumericUpDown SpnTeamSize;
        public NumericUpDown SpnDrawn;
    }
}