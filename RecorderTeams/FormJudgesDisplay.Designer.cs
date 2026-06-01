namespace RecorderTeams
{
    partial class FormJudgesDisplay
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FormJudgesDisplay));
            TxtJScore = new TextBox();
            CtrlJudgePad = new PatPadCntrl();
            label1 = new Label();
            PanelJGraph = new Panel();
            SuspendLayout();
            // 
            // TxtJScore
            // 
            TxtJScore.BorderStyle = BorderStyle.FixedSingle;
            TxtJScore.Font = new Font("Segoe UI", 300F, FontStyle.Bold, GraphicsUnit.Point, 0);
            TxtJScore.Location = new Point(12, 12);
            TxtJScore.Name = "TxtJScore";
            TxtJScore.ReadOnly = true;
            TxtJScore.Size = new Size(614, 673);
            TxtJScore.TabIndex = 1;
            TxtJScore.Text = "15";
            TxtJScore.TextAlign = HorizontalAlignment.Center;
            // 
            // CtrlJudgePad
            // 
            CtrlJudgePad.CenterShadingColor = Color.Red;
            CtrlJudgePad.Location = new Point(740, 12);
            CtrlJudgePad.Name = "CtrlJudgePad";
            CtrlJudgePad.Size = new Size(488, 351);
            CtrlJudgePad.TabIndex = 1;
            // 
            // label1
            // 
            label1.AutoSize = true;
            label1.Font = new Font("Segoe UI", 19.8000011F, FontStyle.Bold, GraphicsUnit.Point, 0);
            label1.Location = new Point(234, 21);
            label1.Name = "label1";
            label1.Size = new Size(176, 46);
            label1.TabIndex = 2;
            label1.Text = "Pad Score";
            // 
            // PanelJGraph
            // 
            PanelJGraph.Location = new Point(657, 369);
            PanelJGraph.Name = "PanelJGraph";
            PanelJGraph.Size = new Size(652, 319);
            PanelJGraph.TabIndex = 3;
            // 
            // FormJudgesDisplay
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(1331, 717);
            Controls.Add(PanelJGraph);
            Controls.Add(label1);
            Controls.Add(CtrlJudgePad);
            Controls.Add(TxtJScore);
            Icon = (Icon)resources.GetObject("$this.Icon");
            Name = "FormJudgesDisplay";
            StartPosition = FormStartPosition.Manual;
            Text = "Judges Display";
            Load += FormJudgesDisplay_Load;
            ResumeLayout(false);
            PerformLayout();
        }

        #endregion

        public TextBox TxtJScore;
        public PatPadCntrl CtrlJudgePad;
        private Label label1;
        private Panel PanelJGraph;
    }
}