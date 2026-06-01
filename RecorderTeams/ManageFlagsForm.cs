using Microsoft.VisualBasic;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace RecorderTeams
{
    public partial class ManageFlagsForm : Form
    {
        private readonly ImageList flagImageList = new();

        public ManageFlagsForm()
        {
            InitializeComponent();
            flagImageList.ImageSize = new Size(100, 64); // Set flag size
            listView1.LargeImageList = flagImageList;
        }

        private void ManageFlagsForm_Load(object sender, EventArgs e)
        {
            LoadFlags();
        }
        void LoadFlags()
        {
            string appDirectory = AppDomain.CurrentDomain.BaseDirectory;
            string flagsDirectory = Path.Combine(appDirectory, "Flags");
            if (!Directory.Exists(flagsDirectory)) return;

            flagImageList.Images.Clear();
            listView1.Items.Clear();

            foreach (var filePath in Directory.GetFiles(flagsDirectory, "*.png"))
            {
                string countryName = Path.GetFileNameWithoutExtension(filePath);

                // Load the flag image
                Image flagImage = Image.FromFile(filePath);
                flagImageList.Images.Add(countryName, flagImage);

                // Add an item to the ListView
                ListViewItem item = new()
                {
                    Text = countryName,
                    ImageKey = countryName // Link to the image in the ImageList
                };

                listView1.Items.Add(item);
            }
        }

        private void BtnAddFlag_Click(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog = new()
            {
                Filter = "PNG Images|*.png",
                Title = "Select a Flag Image"
            };
            string sName = Interaction.InputBox("Enter the country short code:", "What is the Country short string?", "USA");
            string appDirectory = AppDomain.CurrentDomain.BaseDirectory;
            string flagsDirectory = Path.Combine(appDirectory, "Flags");
            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                string selectedFilePath = openFileDialog.FileName;
                string destinationPath = Path.Combine(flagsDirectory, sName+".png");
                File.Copy(selectedFilePath, destinationPath, overwrite: true);
                LoadFlags();
            }
        }
    }
}
