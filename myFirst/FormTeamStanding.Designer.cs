namespace myFirst
{
    partial class FormTeamStanding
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
            this.dgTeamStanding = new System.Windows.Forms.DataGridView();
            this.rank = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Country = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Score = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.R1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.R2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.R3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.R4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.R5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.R6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.R7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.R8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.R9 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.R10 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.R11 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.R12 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.dgTeamStanding)).BeginInit();
            this.SuspendLayout();
            // 
            // dgTeamStanding
            // 
            this.dgTeamStanding.AllowUserToAddRows = false;
            this.dgTeamStanding.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgTeamStanding.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.rank,
            this.Country,
            this.Score,
            this.R1,
            this.R2,
            this.R3,
            this.R4,
            this.R5,
            this.R6,
            this.R7,
            this.R8,
            this.R9,
            this.R10,
            this.R11,
            this.R12});
            this.dgTeamStanding.Location = new System.Drawing.Point(12, 12);
            this.dgTeamStanding.Name = "dgTeamStanding";
            this.dgTeamStanding.RowHeadersVisible = false;
            this.dgTeamStanding.RowHeadersWidth = 51;
            this.dgTeamStanding.RowTemplate.Height = 29;
            this.dgTeamStanding.Size = new System.Drawing.Size(944, 426);
            this.dgTeamStanding.TabIndex = 1;
            // 
            // rank
            // 
            this.rank.HeaderText = "Rank";
            this.rank.MinimumWidth = 6;
            this.rank.Name = "rank";
            this.rank.Width = 50;
            // 
            // Country
            // 
            this.Country.HeaderText = "Country";
            this.Country.MinimumWidth = 6;
            this.Country.Name = "Country";
            this.Country.Width = 200;
            // 
            // Score
            // 
            this.Score.HeaderText = "Score";
            this.Score.MinimumWidth = 6;
            this.Score.Name = "Score";
            this.Score.Width = 70;
            // 
            // R1
            // 
            this.R1.HeaderText = "R1";
            this.R1.MinimumWidth = 6;
            this.R1.Name = "R1";
            this.R1.Width = 50;
            // 
            // R2
            // 
            this.R2.HeaderText = "R2";
            this.R2.MinimumWidth = 6;
            this.R2.Name = "R2";
            this.R2.Width = 50;
            // 
            // R3
            // 
            this.R3.HeaderText = "R3";
            this.R3.MinimumWidth = 6;
            this.R3.Name = "R3";
            this.R3.Width = 50;
            // 
            // R4
            // 
            this.R4.HeaderText = "R4";
            this.R4.MinimumWidth = 6;
            this.R4.Name = "R4";
            this.R4.Width = 50;
            // 
            // R5
            // 
            this.R5.HeaderText = "R5";
            this.R5.MinimumWidth = 6;
            this.R5.Name = "R5";
            this.R5.Width = 50;
            // 
            // R6
            // 
            this.R6.HeaderText = "R6";
            this.R6.MinimumWidth = 6;
            this.R6.Name = "R6";
            this.R6.Width = 50;
            // 
            // R7
            // 
            this.R7.HeaderText = "R7";
            this.R7.MinimumWidth = 6;
            this.R7.Name = "R7";
            this.R7.Width = 50;
            // 
            // R8
            // 
            this.R8.HeaderText = "R8";
            this.R8.MinimumWidth = 6;
            this.R8.Name = "R8";
            this.R8.Width = 50;
            // 
            // R9
            // 
            this.R9.HeaderText = "R9";
            this.R9.MinimumWidth = 6;
            this.R9.Name = "R9";
            this.R9.Width = 50;
            // 
            // R10
            // 
            this.R10.HeaderText = "R10";
            this.R10.MinimumWidth = 6;
            this.R10.Name = "R10";
            this.R10.Width = 50;
            // 
            // R11
            // 
            this.R11.HeaderText = "R11";
            this.R11.MinimumWidth = 6;
            this.R11.Name = "R11";
            this.R11.Width = 50;
            // 
            // R12
            // 
            this.R12.HeaderText = "R12";
            this.R12.MinimumWidth = 6;
            this.R12.Name = "R12";
            this.R12.Width = 50;
            // 
            // FormTeamStanding
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 20F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(978, 450);
            this.ControlBox = false;
            this.Controls.Add(this.dgTeamStanding);
            this.Name = "FormTeamStanding";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Team Standing";
            this.Load += new System.EventHandler(this.FormTeamStanding_Load);
            ((System.ComponentModel.ISupportInitialize)(this.dgTeamStanding)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion
        private DataGridViewTextBoxColumn rank;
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
        public DataGridView dgTeamStanding;
    }
}