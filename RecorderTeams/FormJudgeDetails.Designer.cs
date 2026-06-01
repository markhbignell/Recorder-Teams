namespace RecorderTeams
{
    partial class FrmJudgeDetails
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
            this.TxtJudgeName = new System.Windows.Forms.TextBox();
            this.ComboRole = new System.Windows.Forms.ComboBox();
            this.TxtCIVL = new System.Windows.Forms.TextBox();
            this.BtnSave = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.SuspendLayout();
            // 
            // TxtJudgeName
            // 
            this.TxtJudgeName.Location = new System.Drawing.Point(26, 31);
            this.TxtJudgeName.Name = "TxtJudgeName";
            this.TxtJudgeName.Size = new System.Drawing.Size(242, 27);
            this.TxtJudgeName.TabIndex = 0;
            // 
            // ComboRole
            // 
            this.ComboRole.FormattingEnabled = true;
            this.ComboRole.Location = new System.Drawing.Point(292, 30);
            this.ComboRole.Name = "ComboRole";
            this.ComboRole.Size = new System.Drawing.Size(151, 28);
            this.ComboRole.TabIndex = 1;
            // 
            // TxtCIVL
            // 
            this.TxtCIVL.Location = new System.Drawing.Point(462, 31);
            this.TxtCIVL.Name = "TxtCIVL";
            this.TxtCIVL.Size = new System.Drawing.Size(125, 27);
            this.TxtCIVL.TabIndex = 2;
            this.TxtCIVL.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCIVL_KeyPress);
            // 
            // BtnSave
            // 
            this.BtnSave.Location = new System.Drawing.Point(493, 91);
            this.BtnSave.Name = "BtnSave";
            this.BtnSave.Size = new System.Drawing.Size(94, 29);
            this.BtnSave.TabIndex = 3;
            this.BtnSave.Text = "Save";
            this.BtnSave.UseVisualStyleBackColor = true;
            this.BtnSave.Click += new System.EventHandler(this.btnSave_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.Location = new System.Drawing.Point(393, 91);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(94, 29);
            this.BtnCancel.TabIndex = 4;
            this.BtnCancel.Text = "Cancel";
            this.BtnCancel.UseVisualStyleBackColor = true;
            this.BtnCancel.Click += new System.EventHandler(this.btnCancel_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(26, 10);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(95, 20);
            this.label1.TabIndex = 5;
            this.label1.Text = "Judge Name:";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(292, 7);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(39, 20);
            this.label2.TabIndex = 6;
            this.label2.Text = "Role";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(462, 10);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(57, 20);
            this.label3.TabIndex = 7;
            this.label3.Text = "CIVL ID";
            // 
            // FrmJudgeDetails
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 20F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(613, 136);
            this.ControlBox = false;
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnSave);
            this.Controls.Add(this.TxtCIVL);
            this.Controls.Add(this.ComboRole);
            this.Controls.Add(this.TxtJudgeName);
            this.Name = "FrmJudgeDetails";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Judge Details";
            this.Load += new System.EventHandler(this.FrmJudgeDetails_Load);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        public TextBox TxtJudgeName;
        public ComboBox ComboRole;
        public TextBox TxtCIVL;
        private Button BtnSave;
        private Button BtnCancel;
        private Label label1;
        private Label label2;
        private Label label3;
    }
}