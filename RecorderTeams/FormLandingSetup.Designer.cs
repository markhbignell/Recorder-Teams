namespace RecorderTeams
{
    partial class FormLandingSetup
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FormLandingSetup));
            ComboBackColors = new ComboBox();
            label1 = new Label();
            BtnApplyToBackground = new Button();
            ComboForeColour = new ComboBox();
            label2 = new Label();
            ComboPadShading = new ComboBox();
            ComboPadDC = new ComboBox();
            label3 = new Label();
            label4 = new Label();
            SuspendLayout();
            // 
            // ComboBackColors
            // 
            ComboBackColors.FormattingEnabled = true;
            ComboBackColors.Location = new Point(37, 56);
            ComboBackColors.Name = "ComboBackColors";
            ComboBackColors.Size = new Size(151, 28);
            ComboBackColors.TabIndex = 1;
            ComboBackColors.SelectedIndexChanged += ComboBackColors_SelectedIndexChanged;
            // 
            // label1
            // 
            label1.AutoSize = true;
            label1.Location = new Point(36, 37);
            label1.Name = "label1";
            label1.Size = new Size(91, 20);
            label1.TabIndex = 2;
            label1.Text = "Back Colour:";
            // 
            // BtnApplyToBackground
            // 
            BtnApplyToBackground.Location = new Point(165, 152);
            BtnApplyToBackground.Name = "BtnApplyToBackground";
            BtnApplyToBackground.Size = new Size(90, 29);
            BtnApplyToBackground.TabIndex = 3;
            BtnApplyToBackground.Text = "Apply";
            BtnApplyToBackground.UseVisualStyleBackColor = true;
            BtnApplyToBackground.Click += BtnApplyToBackground_Click;
            // 
            // ComboForeColour
            // 
            ComboForeColour.FormattingEnabled = true;
            ComboForeColour.Location = new Point(217, 56);
            ComboForeColour.Name = "ComboForeColour";
            ComboForeColour.Size = new Size(151, 28);
            ComboForeColour.TabIndex = 4;
            ComboForeColour.SelectedIndexChanged += ComboForeColour_SelectedIndexChanged;
            // 
            // label2
            // 
            label2.AutoSize = true;
            label2.Location = new Point(216, 37);
            label2.Name = "label2";
            label2.Size = new Size(89, 20);
            label2.TabIndex = 5;
            label2.Text = "Fore Colour:";
            // 
            // ComboPadShading
            // 
            ComboPadShading.FormattingEnabled = true;
            ComboPadShading.Location = new Point(37, 107);
            ComboPadShading.Name = "ComboPadShading";
            ComboPadShading.Size = new Size(151, 28);
            ComboPadShading.TabIndex = 6;
            ComboPadShading.SelectedIndexChanged += ComboPadShading_SelectedIndexChanged;
            // 
            // ComboPadDC
            // 
            ComboPadDC.FormattingEnabled = true;
            ComboPadDC.Location = new Point(217, 107);
            ComboPadDC.Name = "ComboPadDC";
            ComboPadDC.Size = new Size(151, 28);
            ComboPadDC.TabIndex = 7;
            ComboPadDC.SelectedIndexChanged += ComboPadDC_SelectedIndexChanged;
            // 
            // label3
            // 
            label3.AutoSize = true;
            label3.Location = new Point(37, 89);
            label3.Name = "label3";
            label3.Size = new Size(94, 20);
            label3.TabIndex = 8;
            label3.Text = "Pad Shading:";
            // 
            // label4
            // 
            label4.AutoSize = true;
            label4.Location = new Point(217, 89);
            label4.Name = "label4";
            label4.Size = new Size(60, 20);
            label4.TabIndex = 9;
            label4.Text = "Pad DC:";
            // 
            // FormLandingSetup
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(458, 233);
            Controls.Add(ComboPadDC);
            Controls.Add(ComboPadShading);
            Controls.Add(ComboForeColour);
            Controls.Add(BtnApplyToBackground);
            Controls.Add(ComboBackColors);
            Controls.Add(label1);
            Controls.Add(label2);
            Controls.Add(label4);
            Controls.Add(label3);
            Icon = (Icon)resources.GetObject("$this.Icon");
            Name = "FormLandingSetup";
            StartPosition = FormStartPosition.CenterParent;
            Text = "FormLandingSetup";
            ResumeLayout(false);
            PerformLayout();
        }

        #endregion
        private ComboBox ComboBackColors;
        private Label label1;
        private Button BtnApplyToBackground;
        private ComboBox ComboForeColour;
        private Label label2;
        private ComboBox ComboPadShading;
        private ComboBox ComboPadDC;
        private Label label3;
        private Label label4;
    }
}