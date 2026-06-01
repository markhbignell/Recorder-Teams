namespace RecorderTeams
{
    partial class ManageFlagsForm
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(ManageFlagsForm));
            listView1 = new ListView();
            BtnAddFlag = new Button();
            SuspendLayout();
            // 
            // listView1
            // 
            listView1.Location = new Point(12, 22);
            listView1.Name = "listView1";
            listView1.Size = new Size(776, 297);
            listView1.TabIndex = 0;
            listView1.UseCompatibleStateImageBehavior = false;
            // 
            // BtnAddFlag
            // 
            BtnAddFlag.Location = new Point(356, 409);
            BtnAddFlag.Name = "BtnAddFlag";
            BtnAddFlag.Size = new Size(94, 29);
            BtnAddFlag.TabIndex = 1;
            BtnAddFlag.Text = "Add";
            BtnAddFlag.UseVisualStyleBackColor = true;
            BtnAddFlag.Click += BtnAddFlag_Click;
            // 
            // ManageFlagsForm
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(800, 450);
            Controls.Add(BtnAddFlag);
            Controls.Add(listView1);
            Icon = (Icon)resources.GetObject("$this.Icon");
            Name = "ManageFlagsForm";
            StartPosition = FormStartPosition.CenterParent;
            Text = "Manage Flags";
            Load += ManageFlagsForm_Load;
            ResumeLayout(false);
        }

        #endregion

        private ListView listView1;
        private Button BtnAddFlag;
    }
}