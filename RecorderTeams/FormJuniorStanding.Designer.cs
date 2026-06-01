namespace RecorderTeams
{
    partial class FormJuniorStanding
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FormJuniorStanding));
            dgJStanding = new DataGridView();
            rank = new DataGridViewTextBoxColumn();
            PilotNum = new DataGridViewTextBoxColumn();
            PilotName = new DataGridViewTextBoxColumn();
            Country = new DataGridViewTextBoxColumn();
            Score = new DataGridViewTextBoxColumn();
            R1 = new DataGridViewTextBoxColumn();
            R2 = new DataGridViewTextBoxColumn();
            R3 = new DataGridViewTextBoxColumn();
            R4 = new DataGridViewTextBoxColumn();
            R5 = new DataGridViewTextBoxColumn();
            R6 = new DataGridViewTextBoxColumn();
            R7 = new DataGridViewTextBoxColumn();
            R8 = new DataGridViewTextBoxColumn();
            R9 = new DataGridViewTextBoxColumn();
            R10 = new DataGridViewTextBoxColumn();
            R11 = new DataGridViewTextBoxColumn();
            R12 = new DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)dgJStanding).BeginInit();
            SuspendLayout();
            // 
            // dgJStanding
            // 
            dgJStanding.AllowUserToAddRows = false;
            dgJStanding.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            dgJStanding.Columns.AddRange(new DataGridViewColumn[] { rank, PilotNum, PilotName, Country, Score, R1, R2, R3, R4, R5, R6, R7, R8, R9, R10, R11, R12 });
            dgJStanding.Location = new Point(12, 12);
            dgJStanding.Name = "dgJStanding";
            dgJStanding.RowHeadersVisible = false;
            dgJStanding.RowHeadersWidth = 51;
            dgJStanding.Size = new Size(1214, 397);
            dgJStanding.TabIndex = 3;
            // 
            // rank
            // 
            rank.HeaderText = "Rank";
            rank.MinimumWidth = 6;
            rank.Name = "rank";
            rank.Width = 50;
            // 
            // PilotNum
            // 
            PilotNum.HeaderText = "Pilot Number";
            PilotNum.MinimumWidth = 6;
            PilotNum.Name = "PilotNum";
            PilotNum.Width = 70;
            // 
            // PilotName
            // 
            PilotName.HeaderText = "Name";
            PilotName.MinimumWidth = 6;
            PilotName.Name = "PilotName";
            PilotName.Width = 200;
            // 
            // Country
            // 
            Country.HeaderText = "Team";
            Country.MinimumWidth = 6;
            Country.Name = "Country";
            Country.Width = 200;
            // 
            // Score
            // 
            Score.HeaderText = "Score";
            Score.MinimumWidth = 6;
            Score.Name = "Score";
            Score.Width = 70;
            // 
            // R1
            // 
            R1.HeaderText = "R1";
            R1.MinimumWidth = 6;
            R1.Name = "R1";
            R1.Width = 50;
            // 
            // R2
            // 
            R2.HeaderText = "R2";
            R2.MinimumWidth = 6;
            R2.Name = "R2";
            R2.Width = 50;
            // 
            // R3
            // 
            R3.HeaderText = "R3";
            R3.MinimumWidth = 6;
            R3.Name = "R3";
            R3.Width = 50;
            // 
            // R4
            // 
            R4.HeaderText = "R4";
            R4.MinimumWidth = 6;
            R4.Name = "R4";
            R4.Width = 50;
            // 
            // R5
            // 
            R5.HeaderText = "R5";
            R5.MinimumWidth = 6;
            R5.Name = "R5";
            R5.Width = 50;
            // 
            // R6
            // 
            R6.HeaderText = "R6";
            R6.MinimumWidth = 6;
            R6.Name = "R6";
            R6.Width = 50;
            // 
            // R7
            // 
            R7.HeaderText = "R7";
            R7.MinimumWidth = 6;
            R7.Name = "R7";
            R7.Width = 50;
            // 
            // R8
            // 
            R8.HeaderText = "R8";
            R8.MinimumWidth = 6;
            R8.Name = "R8";
            R8.Width = 50;
            // 
            // R9
            // 
            R9.HeaderText = "R9";
            R9.MinimumWidth = 6;
            R9.Name = "R9";
            R9.Width = 50;
            // 
            // R10
            // 
            R10.HeaderText = "R10";
            R10.MinimumWidth = 6;
            R10.Name = "R10";
            R10.Width = 50;
            // 
            // R11
            // 
            R11.HeaderText = "R11";
            R11.MinimumWidth = 6;
            R11.Name = "R11";
            R11.Width = 50;
            // 
            // R12
            // 
            R12.HeaderText = "R12";
            R12.MinimumWidth = 6;
            R12.Name = "R12";
            R12.Width = 50;
            // 
            // FormJuniorStanding
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(1239, 420);
            Controls.Add(dgJStanding);
            Icon = (Icon)resources.GetObject("$this.Icon");
            Name = "FormJuniorStanding";
            StartPosition = FormStartPosition.Manual;
            Text = "FormJuniorStanding";
            Load += FormJuniorStanding_Load;
            ((System.ComponentModel.ISupportInitialize)dgJStanding).EndInit();
            ResumeLayout(false);
        }

        #endregion

        public DataGridView dgJStanding;
        private DataGridViewTextBoxColumn rank;
        private DataGridViewTextBoxColumn PilotNum;
        private DataGridViewTextBoxColumn PilotName;
        private DataGridViewTextBoxColumn Country;
        private DataGridViewTextBoxColumn Score;
        private DataGridViewTextBoxColumn R1;
        private DataGridViewTextBoxColumn R2;
        private DataGridViewTextBoxColumn R3;
        private DataGridViewTextBoxColumn R4;
        private DataGridViewTextBoxColumn R5;
        private DataGridViewTextBoxColumn R6;
        private DataGridViewTextBoxColumn R7;
        private DataGridViewTextBoxColumn R8;
        private DataGridViewTextBoxColumn R9;
        private DataGridViewTextBoxColumn R10;
        private DataGridViewTextBoxColumn R11;
        private DataGridViewTextBoxColumn R12;
    }
}