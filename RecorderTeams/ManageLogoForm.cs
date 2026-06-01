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
using static System.Net.Mime.MediaTypeNames;
using Image = System.Drawing.Image;

namespace RecorderTeams
{
    public partial class ManageLogoForm : Form
    {
        private readonly ImageList LogoImageList = new();
        private readonly string logoFolder;
        public ManageLogoForm()
        {
            InitializeComponent();
            LogoImageList.ImageSize = new Size(100, 64); // Set flag size
            listView1.LargeImageList = LogoImageList;
            string appDirectory = AppDomain.CurrentDomain.BaseDirectory;
            logoFolder = Path.Combine(appDirectory, "Logo");
            if (!Directory.Exists(logoFolder))
            {
                Directory.CreateDirectory(logoFolder);
            }
        }

        private void ManageSposorForm_Load(object sender, EventArgs e)
        {
            SpnCLSW.Value = Properties.Settings.Default.LCSW;
            SpnCLSH.Value = Properties.Settings.Default.LCSH;
            SpnL1SW.Value = Properties.Settings.Default.PLogo1_Width;
            SpnL1SH.Value = Properties.Settings.Default.PLogo1_Height;
            SpnL2SW.Value = Properties.Settings.Default.PLogo2_Width;
            SpnL2SH.Value = Properties.Settings.Default.PLogo2_Height;
            SpnL3SW.Value = Properties.Settings.Default.PLogo3_Width;
            SpnL3SH.Value = Properties.Settings.Default.PLogo3_Height;
            SpnL4SW.Value = Properties.Settings.Default.PLogo4_Width;
            SpnL4SH.Value = Properties.Settings.Default.PLogo4_Height;
            SpnL5SW.Value = Properties.Settings.Default.PLogo5_Width;
            SpnL5SH.Value = Properties.Settings.Default.PLogo5_Height;
            SpnL6SW.Value = Properties.Settings.Default.PLogo6_Width;
            SpnL6SH.Value = Properties.Settings.Default.PLogo6_Height;
            SpnL7SW.Value = Properties.Settings.Default.PLogo7_Width;
            SpnL7SH.Value = Properties.Settings.Default.PLogo7_Height;
            SpnL8SW.Value = Properties.Settings.Default.PLogo8_Width;
            SpnL8SH.Value = Properties.Settings.Default.PLogo8_Height;
            LoadLogo();
            LoadProperties();
            LoadLogos(CL, (int)SpnCLSW.Value, (int)SpnCLSH.Value, Properties.Settings.Default.CLImage);
            LoadLogos(PL1, (int)SpnL1SW.Value, (int)SpnL1SH.Value, Properties.Settings.Default.L1Image);
            LoadLogos(PL2, (int)SpnL2SW.Value, (int)SpnL2SH.Value, Properties.Settings.Default.L2Image);
            LoadLogos(PL3, (int)SpnL3SW.Value, (int)SpnL3SH.Value, Properties.Settings.Default.L3Image);
            LoadLogos(PL4, (int)SpnL4SW.Value, (int)SpnL4SH.Value, Properties.Settings.Default.L4Image);
            LoadLogos(PL5, (int)SpnL5SW.Value, (int)SpnL5SH.Value, Properties.Settings.Default.L5Image);
            LoadLogos(PL6, (int)SpnL6SW.Value, (int)SpnL6SH.Value, Properties.Settings.Default.L6Image);
            LoadLogos(PL7, (int)SpnL7SW.Value, (int)SpnL7SH.Value, Properties.Settings.Default.L7Image);
            LoadLogos(PL8, (int)SpnL8SW.Value, (int)SpnL8SH.Value, Properties.Settings.Default.L8Image);
        }
        private static void LoadProperties()
        {

        }
        void LoadLogo()
        {
            LogoImageList.Images.Clear();
            listView1.Items.Clear();

            foreach (var filePath in Directory.GetFiles(logoFolder, "*.png"))
            {
                string logoName = Path.GetFileNameWithoutExtension(filePath);

                // Load the flag image
                Image logoImage = Image.FromFile(filePath);
                LogoImageList.Images.Add(logoName, logoImage);

                // Add an item to the ListView
                ListViewItem item = new()
                {
                    Text = logoName,
                    ImageKey = logoName // Link to the image in the ImageList
                };

                listView1.Items.Add(item);
            }
        }

        private void BtnAddLogo_Click(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog = new()
            {
                Filter = "PNG Images|*.png",
                Title = "Select a Logo Image"
            };
            string sName = Interaction.InputBox("Enter the Logo Name:", "What is the Logo Name?", "");
            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                string selectedFilePath = openFileDialog.FileName;
                string destinationPath = Path.Combine(logoFolder, sName + ".png");

                File.Copy(selectedFilePath, destinationPath, overwrite: true);
                LoadLogo();

            }
        }
        public static void LoadLogos(PictureBox pBox, int width, int height, string imagePath)
        {

            if (!string.IsNullOrEmpty(imagePath))
            {
                if (imagePath != null)
                {
                    try
                    {
                        // Load and resize the image
                        Image image = Image.FromFile(imagePath);
                        Image resizedImage = ResizeImage(image, width, height);

                        // Update the target PictureBox
                        pBox.Image?.Dispose(); // Dispose old image
                        pBox.Image = resizedImage;

                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Error loading image: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }
        private void ListView1_DoubleClick(object sender, EventArgs e)
        {
            if (listView1.SelectedItems.Count > 0)
            {
                var selectedItem = listView1.SelectedItems[0];
                string? selectedImagePath = selectedItem.Text as string;
                selectedImagePath = Path.Combine(logoFolder, selectedImagePath + ".png");

                if (!string.IsNullOrEmpty(selectedImagePath))
                {
                    // Get the selected tab
                    TabPage? selectedTab = tabControl1.SelectedTab;

                    // Determine the associated controls dynamically based on the tab
                    PictureBox? targetPictureBox = null;
                    NumericUpDown? targetWidthSpinner = null;
                    NumericUpDown? targetHeightSpinner = null;

                    if (selectedTab == tabControl1.TabPages[0]) // Tab 1
                    {
                        targetPictureBox = CL;
                        targetWidthSpinner = SpnCLSW;
                        targetHeightSpinner = SpnCLSH;
                    }
                    else if (selectedTab == tabControl1.TabPages[1]) // Tab 2
                    {
                        targetPictureBox = PL1;
                        targetWidthSpinner = SpnL1SW;
                        targetHeightSpinner = SpnL1SH;
                    }
                    else if (selectedTab == tabControl1.TabPages[2]) // Tab 3
                    {
                        targetPictureBox = PL2;
                        targetWidthSpinner = SpnL2SW;
                        targetHeightSpinner = SpnL2SH;
                    }
                    else if (selectedTab == tabControl1.TabPages[3]) // Tab 4
                    {
                        targetPictureBox = PL3;
                        targetWidthSpinner = SpnL3SW;
                        targetHeightSpinner = SpnL3SH;
                    }
                    else if (selectedTab == tabControl1.TabPages[4]) // Tab 4
                    {
                        targetPictureBox = PL4;
                        targetWidthSpinner = SpnL4SW;
                        targetHeightSpinner = SpnL4SH;
                    }
                    else if (selectedTab == tabControl1.TabPages[5]) // Tab 4
                    {
                        targetPictureBox = PL5;
                        targetWidthSpinner = SpnL5SW;
                        targetHeightSpinner = SpnL5SH;
                    }
                    else if (selectedTab == tabControl1.TabPages[6]) // Tab 4
                    {
                        targetPictureBox = PL6;
                        targetWidthSpinner = SpnL6SW;
                        targetHeightSpinner = SpnL6SH;
                    }
                    else if (selectedTab == tabControl1.TabPages[7]) // Tab 4
                    {
                        targetPictureBox = PL7;
                        targetWidthSpinner = SpnL7SW;
                        targetHeightSpinner = SpnL7SH;
                    }
                    else if (selectedTab == tabControl1.TabPages[8]) // Tab 4
                    {
                        targetPictureBox = PL8;
                        targetWidthSpinner = SpnL8SW;
                        targetHeightSpinner = SpnL8SH;
                    }

                    if (targetPictureBox != null && targetWidthSpinner != null && targetHeightSpinner != null)
                    {
                        // Get the size values from the NumericUpDown controls
                        int width = (int)targetWidthSpinner.Value;
                        int height = (int)targetHeightSpinner.Value;

                        try
                        {
                            // Load and resize the image
                            Image image = Image.FromFile(selectedImagePath);
                            Image resizedImage = ResizeImage(image, width, height);

                            // Update the target PictureBox
                            targetPictureBox.Image?.Dispose(); // Dispose old image
                            targetPictureBox.Image = resizedImage;
                            if (targetPictureBox == PL1)
                            {
                                Properties.Settings.Default.L1Image = selectedImagePath;
                                Properties.Settings.Default.Save();
                            }
                            else if (targetPictureBox == PL2)
                            {
                                Properties.Settings.Default.L2Image = selectedImagePath;
                                Properties.Settings.Default.Save();
                            }
                            else if (targetPictureBox == PL3)
                            {
                                Properties.Settings.Default.L3Image = selectedImagePath;
                                Properties.Settings.Default.Save();
                            }
                            else if (targetPictureBox == PL4)
                            {
                                Properties.Settings.Default.L4Image = selectedImagePath;
                                Properties.Settings.Default.Save();
                            }
                            else if (targetPictureBox == PL5)
                            {
                                Properties.Settings.Default.L5Image = selectedImagePath;
                                Properties.Settings.Default.Save();
                            }
                            else if (targetPictureBox == PL6)
                            {
                                Properties.Settings.Default.L6Image = selectedImagePath;
                                Properties.Settings.Default.Save();
                            }
                            else if (targetPictureBox == PL7)
                            {
                                Properties.Settings.Default.L7Image = selectedImagePath;
                                Properties.Settings.Default.Save();
                            }
                            else if (targetPictureBox == PL8)
                            {
                                Properties.Settings.Default.L8Image = selectedImagePath;
                                Properties.Settings.Default.Save();
                            }
                            else if (targetPictureBox == CL)
                            {
                                Properties.Settings.Default.CLImage = selectedImagePath;
                                Properties.Settings.Default.Save();
                            }
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show($"Error loading image: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                }
                else
                {
                    MessageBox.Show("The selected item does not have a valid image path.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            else
            {
                MessageBox.Show("No item selected. Please select an image.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        private static Image ResizeImage(Image originalImage, int width, int height)
        {
            Bitmap resizedImage = new(width, height);
            using (Graphics graphics = Graphics.FromImage(resizedImage))
            {
                graphics.DrawImage(originalImage, 0, 0, width, height);
            }
            return resizedImage;
        }
        private static void RefreshPictureBoxImage(PictureBox bmap)
        {
            if (bmap.Image == null)
            {
                return; // Nothing to resize
            }

            try
            {
                // Create a new resized image
                using var originalImage = (Image)bmap.Image.Clone(); // Clone the original image to avoid directly disposing it
                Bitmap resizedImage = new Bitmap(originalImage, bmap.Size);

                // Dispose the current image safely
                bmap.Image.Dispose();

                // Assign the resized image to the PictureBox
                bmap.Image = resizedImage;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred while resizing the image: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void SpnL1SX_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo1_Width = (int)SpnL1SW.Value;
            Properties.Settings.Default.Save();
            PL1.Size = new Size((int)SpnL1SW.Value, (int)SpnL1SH.Value);
            RefreshPictureBoxImage(PL1);
        }

        private void SpnL1SY_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo1_Height = Convert.ToInt32(SpnL1SH.Value);
            Properties.Settings.Default.Save();
            PL1.Size = new Size((int)SpnL1SW.Value, (int)SpnL1SH.Value);
            RefreshPictureBoxImage(PL1);
        }

        private void SpnL2SX_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo2_Width = (int)SpnL2SW.Value;
            Properties.Settings.Default.Save();
            PL2.Size = new Size((int)SpnL2SW.Value, (int)SpnL2SH.Value);
            RefreshPictureBoxImage(PL2);
        }

        private void SpnL2SY_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo2_Height = (int)SpnL2SH.Value;
            Properties.Settings.Default.Save();
            PL2.Size = new Size((int)SpnL2SW.Value, (int)SpnL2SH.Value);
            RefreshPictureBoxImage(PL2);
        }

        private void SpnL3SX_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo3_Width = (int)SpnL3SW.Value;
            Properties.Settings.Default.Save();
            PL3.Size = new Size((int)SpnL3SW.Value, (int)SpnL3SH.Value);
            RefreshPictureBoxImage(PL3);
        }

        private void SpnL3SY_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo3_Height = (int)SpnL3SH.Value;
            Properties.Settings.Default.Save();
            PL3.Size = new Size((int)SpnL3SW.Value, (int)SpnL3SH.Value);
            RefreshPictureBoxImage(PL3);
        }

        private void SpnL4SX_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo4_Width = (int)SpnL4SW.Value;
            Properties.Settings.Default.Save();
            PL4.Size = new Size((int)SpnL4SW.Value, (int)SpnL4SH.Value);
            RefreshPictureBoxImage(PL4);
        }

        private void SpnL4SY_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo4_Height = (int)SpnL4SH.Value;
            Properties.Settings.Default.Save();
            PL4.Size = new Size((int)SpnL4SW.Value, (int)SpnL4SH.Value);
            RefreshPictureBoxImage(PL4);
        }
        private void SpnCLSW_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.LCSW = SpnCLSW.Value;
            Properties.Settings.Default.Save();
            CL.Size = new Size((int)SpnCLSW.Value, (int)SpnCLSH.Value);
            RefreshPictureBoxImage(CL);
        }

        private void SpnCLSH_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.LCSH = SpnCLSH.Value;
            Properties.Settings.Default.Save();
            CL.Size = new Size((int)SpnCLSW.Value, (int)SpnCLSH.Value);
            RefreshPictureBoxImage(CL);
        }

        private void SpnL5SW_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo5_Width = (int)SpnL5SW.Value;
            Properties.Settings.Default.Save();
            PL5.Size = new Size((int)SpnL5SW.Value, (int)SpnL5SH.Value);
            RefreshPictureBoxImage(PL5);
        }

        private void SpnL5SH_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo5_Height = (int)SpnL5SH.Value;
            Properties.Settings.Default.Save();
            PL5.Size = new Size((int)SpnL5SW.Value, (int)SpnL5SH.Value);
            RefreshPictureBoxImage(PL5);
        }

        private void SpnL6SW_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo6_Width = (int)SpnL6SW.Value;
            Properties.Settings.Default.Save();
            PL6.Size = new Size((int)SpnL6SW.Value, (int)SpnL6SH.Value);
            RefreshPictureBoxImage(PL6);
        }

        private void SpnL6SH_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo6_Height = (int)SpnL6SH.Value;
            Properties.Settings.Default.Save();
            PL6.Size = new Size((int)SpnL6SW.Value, (int)SpnL6SH.Value);
            RefreshPictureBoxImage(PL6);
        }

        private void SpnL7SW_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo7_Width = (int)SpnL7SW.Value;
            Properties.Settings.Default.Save();
            PL7.Size = new Size((int)SpnL7SW.Value, (int)SpnL7SH.Value);
            RefreshPictureBoxImage(PL7);
        }

        private void SpnL7SH_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo7_Height = (int)SpnL7SH.Value;
            Properties.Settings.Default.Save();
            PL7.Size = new Size((int)SpnL7SW.Value, (int)SpnL7SH.Value);
            RefreshPictureBoxImage(PL7);
        }

        private void SpnL8SW_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo8_Width = (int)SpnL8SW.Value;
            Properties.Settings.Default.Save();
            PL8.Size = new Size((int)SpnL8SW.Value, (int)SpnL8SH.Value);
            RefreshPictureBoxImage(PL8);
        }

        private void SpnL8SH_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PLogo8_Height = (int)SpnL8SH.Value;
            Properties.Settings.Default.Save();
            PL8.Size = new Size((int)SpnL8SW.Value, (int)SpnL8SH.Value);
            RefreshPictureBoxImage(PL8);
        }

        private void BtnRemLogo8_Click(object sender, EventArgs e)
        {
            TabPage? selectedTab = tabControl1.SelectedTab;
            if (selectedTab == tabControl1.TabPages[1])
            {
                Properties.Settings.Default.L1Image = null;
                Properties.Settings.Default.Save();
                PL1.Image = null;
            }
            else if (selectedTab == tabControl1.TabPages[2])
            {
                Properties.Settings.Default.L2Image = null;
                Properties.Settings.Default.Save();
                PL2.Image = null;
            }
            else if (selectedTab == tabControl1.TabPages[3])
            {
                Properties.Settings.Default.L3Image = null;
                Properties.Settings.Default.Save();
                PL3.Image = null;
            }
            else if (selectedTab == tabControl1.TabPages[4])
            {
                Properties.Settings.Default.L4Image = null;
                Properties.Settings.Default.Save();
                PL4.Image = null;
            }
            else if (selectedTab == tabControl1.TabPages[5])
            {
                Properties.Settings.Default.L5Image = null;
                Properties.Settings.Default.Save();
                PL5.Image = null;
            }
            else if (selectedTab == tabControl1.TabPages[6])
            {
                Properties.Settings.Default.L6Image = null;
                Properties.Settings.Default.Save();
                PL6.Image = null;
            }
            else if (selectedTab == tabControl1.TabPages[7])
            {
                Properties.Settings.Default.L7Image = null;
                Properties.Settings.Default.Save();
                PL7.Image = null;
            }
            else if (selectedTab == tabControl1.TabPages[8])
            {
                Properties.Settings.Default.L8Image = null;
                Properties.Settings.Default.Save();
                PL8.Image = null;
            }
            else if (selectedTab == tabControl1.TabPages[0])
            {
                Properties.Settings.Default.CLImage = null;
                Properties.Settings.Default.Save();
                CL.Image = null;
            }
        }
    }
}

