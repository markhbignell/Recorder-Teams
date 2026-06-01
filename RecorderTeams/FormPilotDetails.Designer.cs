namespace RecorderTeams
{
    partial class FrmPilotDetails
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
            BtnSave = new Button();
            TxtFName = new TextBox();
            label1 = new Label();
            label2 = new Label();
            TxtLName = new TextBox();
            label3 = new Label();
            TxtCIVL = new TextBox();
            label4 = new Label();
            TxtFAI = new TextBox();
            label5 = new Label();
            TxtNatID = new TextBox();
            label6 = new Label();
            TxtRank = new TextBox();
            DOB = new DateTimePicker();
            ChkFemale = new CheckBox();
            label7 = new Label();
            CmboCountry = new ComboBox();
            label8 = new Label();
            SpnTeamPos = new NumericUpDown();
            label9 = new Label();
            label10 = new Label();
            TxtParaManu = new TextBox();
            label11 = new Label();
            TxtParaModel = new TextBox();
            label12 = new Label();
            ChkJunior = new CheckBox();
            label13 = new Label();
            TxtSponsor = new TextBox();
            statusStrip1 = new StatusStrip();
            BtnCancel = new Button();
            label14 = new Label();
            label15 = new Label();
            label16 = new Label();
            label17 = new Label();
            TxtParaCert = new TextBox();
            PbFlag = new PictureBox();
            BtnLookup = new Button();
            label18 = new Label();
            CmboTeam = new ComboBox();
            ChkMaster = new CheckBox();
            ((System.ComponentModel.ISupportInitialize)SpnTeamPos).BeginInit();
            ((System.ComponentModel.ISupportInitialize)PbFlag).BeginInit();
            SuspendLayout();
            // 
            // BtnSave
            // 
            BtnSave.Location = new Point(769, 305);
            BtnSave.Margin = new Padding(3, 4, 3, 4);
            BtnSave.Name = "BtnSave";
            BtnSave.Size = new Size(86, 31);
            BtnSave.TabIndex = 0;
            BtnSave.Text = "Save";
            BtnSave.UseVisualStyleBackColor = true;
            BtnSave.Click += BtnSave_Click;
            // 
            // TxtFName
            // 
            TxtFName.Location = new Point(40, 44);
            TxtFName.Name = "TxtFName";
            TxtFName.Size = new Size(242, 27);
            TxtFName.TabIndex = 1;
            // 
            // label1
            // 
            label1.Location = new Point(0, 0);
            label1.Name = "label1";
            label1.Size = new Size(101, 23);
            label1.TabIndex = 35;
            // 
            // label2
            // 
            label2.Location = new Point(0, 0);
            label2.Name = "label2";
            label2.Size = new Size(101, 23);
            label2.TabIndex = 34;
            // 
            // TxtLName
            // 
            TxtLName.Location = new Point(294, 44);
            TxtLName.Name = "TxtLName";
            TxtLName.Size = new Size(199, 27);
            TxtLName.TabIndex = 3;
            // 
            // label3
            // 
            label3.AutoSize = true;
            label3.Location = new Point(586, 85);
            label3.Name = "label3";
            label3.Size = new Size(60, 20);
            label3.TabIndex = 6;
            label3.Text = "CIVL ID:";
            // 
            // TxtCIVL
            // 
            TxtCIVL.Location = new Point(586, 107);
            TxtCIVL.Name = "TxtCIVL";
            TxtCIVL.Size = new Size(89, 27);
            TxtCIVL.TabIndex = 5;
            // 
            // label4
            // 
            label4.AutoSize = true;
            label4.Location = new Point(71, 154);
            label4.Name = "label4";
            label4.Size = new Size(51, 20);
            label4.TabIndex = 8;
            label4.Text = "FAI ID:";
            // 
            // TxtFAI
            // 
            TxtFAI.Location = new Point(71, 176);
            TxtFAI.Name = "TxtFAI";
            TxtFAI.Size = new Size(87, 27);
            TxtFAI.TabIndex = 7;
            // 
            // label5
            // 
            label5.AutoSize = true;
            label5.Location = new Point(163, 154);
            label5.Name = "label5";
            label5.Size = new Size(88, 20);
            label5.TabIndex = 10;
            label5.Text = "National ID:";
            // 
            // TxtNatID
            // 
            TxtNatID.Location = new Point(163, 176);
            TxtNatID.Name = "TxtNatID";
            TxtNatID.Size = new Size(88, 27);
            TxtNatID.TabIndex = 9;
            // 
            // label6
            // 
            label6.AutoSize = true;
            label6.Location = new Point(257, 154);
            label6.Name = "label6";
            label6.Size = new Size(87, 20);
            label6.TabIndex = 12;
            label6.Text = "WPRS Rank:";
            // 
            // TxtRank
            // 
            TxtRank.Location = new Point(257, 176);
            TxtRank.Name = "TxtRank";
            TxtRank.Size = new Size(87, 27);
            TxtRank.TabIndex = 11;
            // 
            // DOB
            // 
            DOB.CustomFormat = "dd/MM/yyyy";
            DOB.Location = new Point(499, 43);
            DOB.Name = "DOB";
            DOB.Size = new Size(176, 27);
            DOB.TabIndex = 13;
            DOB.Value = new DateTime(2022, 7, 6, 12, 10, 54, 0);
            DOB.ValueChanged += DOB_ValueChanged;
            // 
            // ChkFemale
            // 
            ChkFemale.AutoSize = true;
            ChkFemale.Location = new Point(699, 43);
            ChkFemale.Name = "ChkFemale";
            ChkFemale.Size = new Size(79, 24);
            ChkFemale.TabIndex = 14;
            ChkFemale.Text = "Female";
            ChkFemale.UseVisualStyleBackColor = true;
            // 
            // label7
            // 
            label7.AutoSize = true;
            label7.Location = new Point(499, 19);
            label7.Name = "label7";
            label7.Size = new Size(97, 20);
            label7.TabIndex = 15;
            label7.Text = "Date of Birth:";
            // 
            // CmboCountry
            // 
            CmboCountry.FormattingEnabled = true;
            CmboCountry.Location = new Point(163, 106);
            CmboCountry.Name = "CmboCountry";
            CmboCountry.Size = new Size(83, 28);
            CmboCountry.TabIndex = 16;
            CmboCountry.SelectedIndexChanged += CmboCountry_SelectedIndexChanged;
            // 
            // label8
            // 
            label8.AutoSize = true;
            label8.Location = new Point(163, 84);
            label8.Name = "label8";
            label8.Size = new Size(57, 20);
            label8.TabIndex = 17;
            label8.Text = "Nation:";
            // 
            // SpnTeamPos
            // 
            SpnTeamPos.Location = new Point(514, 106);
            SpnTeamPos.Maximum = new decimal(new int[] { 7, 0, 0, 0 });
            SpnTeamPos.Minimum = new decimal(new int[] { 1, 0, 0, 0 });
            SpnTeamPos.Name = "SpnTeamPos";
            SpnTeamPos.Size = new Size(66, 27);
            SpnTeamPos.TabIndex = 18;
            SpnTeamPos.Value = new decimal(new int[] { 1, 0, 0, 0 });
            // 
            // label9
            // 
            label9.AutoSize = true;
            label9.Location = new Point(514, 84);
            label9.Name = "label9";
            label9.Size = new Size(64, 20);
            label9.TabIndex = 19;
            label9.Text = "Position:";
            // 
            // label10
            // 
            label10.AutoSize = true;
            label10.Location = new Point(350, 153);
            label10.Name = "label10";
            label10.Size = new Size(171, 20);
            label10.TabIndex = 21;
            label10.Text = "Paraglider Manufacturer:";
            // 
            // TxtParaManu
            // 
            TxtParaManu.Location = new Point(350, 176);
            TxtParaManu.Name = "TxtParaManu";
            TxtParaManu.Size = new Size(171, 27);
            TxtParaManu.TabIndex = 20;
            // 
            // label11
            // 
            label11.AutoSize = true;
            label11.Location = new Point(527, 153);
            label11.Name = "label11";
            label11.Size = new Size(126, 20);
            label11.TabIndex = 23;
            label11.Text = "Paraglider Model:";
            // 
            // TxtParaModel
            // 
            TxtParaModel.Location = new Point(527, 176);
            TxtParaModel.Name = "TxtParaModel";
            TxtParaModel.Size = new Size(169, 27);
            TxtParaModel.TabIndex = 22;
            // 
            // label12
            // 
            label12.Location = new Point(0, 0);
            label12.Name = "label12";
            label12.Size = new Size(101, 23);
            label12.TabIndex = 33;
            // 
            // ChkJunior
            // 
            ChkJunior.AutoSize = true;
            ChkJunior.Location = new Point(785, 43);
            ChkJunior.Name = "ChkJunior";
            ChkJunior.Size = new Size(70, 24);
            ChkJunior.TabIndex = 26;
            ChkJunior.Text = "Junior";
            ChkJunior.UseVisualStyleBackColor = true;
            // 
            // label13
            // 
            label13.Location = new Point(0, 0);
            label13.Name = "label13";
            label13.Size = new Size(101, 23);
            label13.TabIndex = 31;
            // 
            // TxtSponsor
            // 
            TxtSponsor.Location = new Point(40, 237);
            TxtSponsor.Name = "TxtSponsor";
            TxtSponsor.Size = new Size(614, 27);
            TxtSponsor.TabIndex = 32;
            // 
            // statusStrip1
            // 
            statusStrip1.ImageScalingSize = new Size(20, 20);
            statusStrip1.Location = new Point(0, 351);
            statusStrip1.Name = "statusStrip1";
            statusStrip1.Size = new Size(882, 22);
            statusStrip1.TabIndex = 29;
            statusStrip1.Text = "statusStrip1";
            // 
            // BtnCancel
            // 
            BtnCancel.Location = new Point(677, 305);
            BtnCancel.Margin = new Padding(3, 4, 3, 4);
            BtnCancel.Name = "BtnCancel";
            BtnCancel.Size = new Size(86, 31);
            BtnCancel.TabIndex = 30;
            BtnCancel.Text = "Cancel";
            BtnCancel.UseVisualStyleBackColor = true;
            BtnCancel.Click += BtnCancel_Click;
            // 
            // label14
            // 
            label14.AutoSize = true;
            label14.Location = new Point(40, 23);
            label14.Name = "label14";
            label14.Size = new Size(83, 20);
            label14.TabIndex = 36;
            label14.Text = "First Name:";
            // 
            // label15
            // 
            label15.AutoSize = true;
            label15.Location = new Point(294, 19);
            label15.Name = "label15";
            label15.Size = new Size(82, 20);
            label15.TabIndex = 37;
            label15.Text = "Last Name:";
            // 
            // label16
            // 
            label16.AutoSize = true;
            label16.Location = new Point(41, 214);
            label16.Name = "label16";
            label16.Size = new Size(66, 20);
            label16.TabIndex = 38;
            label16.Text = "Sponsor:";
            // 
            // label17
            // 
            label17.AutoSize = true;
            label17.Location = new Point(699, 152);
            label17.Name = "label17";
            label17.Size = new Size(93, 20);
            label17.TabIndex = 39;
            label17.Text = "Certification:";
            // 
            // TxtParaCert
            // 
            TxtParaCert.Location = new Point(702, 176);
            TxtParaCert.Name = "TxtParaCert";
            TxtParaCert.Size = new Size(108, 27);
            TxtParaCert.TabIndex = 40;
            // 
            // PbFlag
            // 
            PbFlag.Location = new Point(47, 86);
            PbFlag.Name = "PbFlag";
            PbFlag.Size = new Size(110, 60);
            PbFlag.TabIndex = 41;
            PbFlag.TabStop = false;
            // 
            // BtnLookup
            // 
            BtnLookup.Location = new Point(577, 305);
            BtnLookup.Name = "BtnLookup";
            BtnLookup.Size = new Size(94, 29);
            BtnLookup.TabIndex = 42;
            BtnLookup.Text = "Lookup";
            BtnLookup.UseVisualStyleBackColor = true;
            BtnLookup.Click += BtnLookup_Click;
            // 
            // label18
            // 
            label18.AutoSize = true;
            label18.Location = new Point(252, 83);
            label18.Name = "label18";
            label18.Size = new Size(48, 20);
            label18.TabIndex = 44;
            label18.Text = "Team:";
            // 
            // CmboTeam
            // 
            CmboTeam.FormattingEnabled = true;
            CmboTeam.Location = new Point(252, 105);
            CmboTeam.Name = "CmboTeam";
            CmboTeam.Size = new Size(256, 28);
            CmboTeam.TabIndex = 43;
            // 
            // ChkMaster
            // 
            ChkMaster.AutoSize = true;
            ChkMaster.Location = new Point(699, 73);
            ChkMaster.Name = "ChkMaster";
            ChkMaster.Size = new Size(76, 24);
            ChkMaster.TabIndex = 45;
            ChkMaster.Text = "Master";
            ChkMaster.UseVisualStyleBackColor = true;
            // 
            // FrmPilotDetails
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(882, 373);
            ControlBox = false;
            Controls.Add(ChkMaster);
            Controls.Add(label18);
            Controls.Add(CmboTeam);
            Controls.Add(BtnLookup);
            Controls.Add(PbFlag);
            Controls.Add(TxtParaCert);
            Controls.Add(label17);
            Controls.Add(label16);
            Controls.Add(label15);
            Controls.Add(label14);
            Controls.Add(BtnCancel);
            Controls.Add(statusStrip1);
            Controls.Add(label13);
            Controls.Add(TxtSponsor);
            Controls.Add(ChkJunior);
            Controls.Add(label12);
            Controls.Add(label11);
            Controls.Add(TxtParaModel);
            Controls.Add(label10);
            Controls.Add(TxtParaManu);
            Controls.Add(label9);
            Controls.Add(SpnTeamPos);
            Controls.Add(label8);
            Controls.Add(CmboCountry);
            Controls.Add(label7);
            Controls.Add(ChkFemale);
            Controls.Add(DOB);
            Controls.Add(label6);
            Controls.Add(TxtRank);
            Controls.Add(label5);
            Controls.Add(TxtNatID);
            Controls.Add(label4);
            Controls.Add(TxtFAI);
            Controls.Add(label3);
            Controls.Add(TxtCIVL);
            Controls.Add(label2);
            Controls.Add(TxtLName);
            Controls.Add(label1);
            Controls.Add(TxtFName);
            Controls.Add(BtnSave);
            Margin = new Padding(3, 4, 3, 4);
            Name = "FrmPilotDetails";
            StartPosition = FormStartPosition.CenterParent;
            Text = "Pilot Details";
            Load += FrmPilotDetails_Load;
            ((System.ComponentModel.ISupportInitialize)SpnTeamPos).EndInit();
            ((System.ComponentModel.ISupportInitialize)PbFlag).EndInit();
            ResumeLayout(false);
            PerformLayout();
        }

        #endregion

        private Button BtnSave;
        private Label label1;
        private Label label2;
        private Label label3;
        private Label label4;
        private Label label5;
        private Label label6;
        private Label label7;
        private Label label8;
        private Label label9;
        private Label label10;
        private Label label11;
        private Label label12;
        private Label label13;
        private StatusStrip statusStrip1;
        private Button BtnCancel;
        private Label label14;
        private Label label15;
        private Label label16;
        private Label label17;
        public TextBox TxtFName;
        public TextBox TxtLName;
        public TextBox TxtCIVL;
        public TextBox TxtFAI;
        public TextBox TxtNatID;
        public TextBox TxtRank;
        public DateTimePicker DOB;
        public CheckBox ChkFemale;
        public ComboBox CmboCountry;
        public NumericUpDown SpnTeamPos;
        public TextBox TxtParaManu;
        public TextBox TxtParaModel;
        public CheckBox ChkJunior;
        public TextBox TxtSponsor;
        public TextBox TxtParaCert;
        private PictureBox PbFlag;
        private Button BtnLookup;
        private Label label18;
        public ComboBox CmboTeam;
        private CheckBox ChkMaster;
    }
}