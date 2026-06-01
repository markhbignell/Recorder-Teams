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
    public partial class FormLandingSetup : Form
    {
        private readonly FormLanding landingForm;

        public FormLandingSetup(FormLanding formLanding)
        {
            InitializeComponent();
            landingForm = formLanding;
            PopulateColorComboBox();
        }


        private void PopulateColorComboBox()
        {
            foreach (KnownColor knownColor in Enum.GetValues(typeof(KnownColor)))
            {
                ComboBackColors.Items.Add(knownColor.ToString());
                ComboForeColour.Items.Add(knownColor.ToString());
                ComboPadShading.Items.Add(knownColor.ToString());
                ComboPadDC.Items.Add(knownColor.ToString());
            }

            // Optionally set a default selection
            ComboBackColors.Text = Properties.Settings.Default.LandingBackColour;
            ComboForeColour.Text = Properties.Settings.Default.LandingForeColour;
            ComboPadShading.Text = Properties.Settings.Default.PadShading;
            ComboPadDC.Text = Properties.Settings.Default.PadDC;
        }

        private void BtnApplyToBackground_Click(object sender, EventArgs e)
        {
            // Check if a color is selected
            if (ComboBackColors.SelectedItem != null)
            {
                // Get the selected color name
                string? selectedColorName = ComboBackColors.SelectedItem.ToString();
                // Apply the color to FormLanding
                if (selectedColorName != null)
                {
                    landingForm.BackColor = Color.FromName(selectedColorName);
                    landingForm.TxtLSPilot.BackColor = Color.FromName(selectedColorName);
                    landingForm.TxtLSScore.BackColor = Color.FromName(selectedColorName);
                    landingForm.TxtLSTitle.BackColor = Color.FromName(selectedColorName);
                    landingForm.TxtLSNation.BackColor = Color.FromName(selectedColorName);
                    landingForm.Label1.BackColor = Color.FromName(selectedColorName);
                    landingForm.Label2.BackColor = Color.FromName(selectedColorName);
                    landingForm.Label3.BackColor = Color.FromName(selectedColorName);
                }
            }
            else
            {
                // Handle the case where no color is selected (optional)
                MessageBox.Show("Please select a color from the list.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            if (ComboForeColour.SelectedItem != null)
            {
                string? selectedFColorName = ComboForeColour.SelectedItem.ToString();
                if (selectedFColorName != null)
                {
                    landingForm.TxtLSPilot.ForeColor = Color.FromName(selectedFColorName);
                    landingForm.TxtLSScore.ForeColor = Color.FromName(selectedFColorName);
                    landingForm.TxtLSTitle.ForeColor = Color.FromName(selectedFColorName);
                    landingForm.TxtLSNation.ForeColor = Color.FromName(selectedFColorName);
                    landingForm.Label1.ForeColor = Color.FromName(selectedFColorName);
                    landingForm.Label2.ForeColor = Color.FromName(selectedFColorName);
                    landingForm.Label3.ForeColor = Color.FromName(selectedFColorName);
                    landingForm.PadLS.DrawingColor = Color.FromName(selectedFColorName);
                }
            }
            else
            {
                // Handle the case where no color is selected (optional)
                MessageBox.Show("Please select a color from the list.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            if (ComboPadShading.SelectedItem != null)
            {
                string? selectedFColorName = ComboPadShading.SelectedItem.ToString();
                if (selectedFColorName != null)
                {
                    landingForm.PadLS.ShadingColor = Color.FromName(selectedFColorName);
                }
            }
            else
            {
                // Handle the case where no color is selected (optional)
                MessageBox.Show("Please select a color from the list.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            if (ComboPadShading.SelectedItem != null)
            {
                string? selectedFColorName = ComboPadShading.SelectedItem.ToString();
                if (selectedFColorName != null)
                {
                    landingForm.PadLS.ShadingColor = Color.FromName(selectedFColorName);
                }
            }
            else
            {
                // Handle the case where no color is selected (optional)
                MessageBox.Show("Please select a color from the list.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ComboBackColors_SelectedIndexChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.LandingBackColour = ComboBackColors.Text;
            Properties.Settings.Default.Save();
        }

        private void ComboForeColour_SelectedIndexChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.LandingForeColour = ComboForeColour.Text;
            Properties.Settings.Default.Save();
        }

        private void ComboPadShading_SelectedIndexChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PadShading = ComboPadShading.Text;
            Properties.Settings.Default.Save();
        }

        private void ComboPadDC_SelectedIndexChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PadDC = ComboPadDC.Text;
            Properties.Settings.Default.Save();
        }
    }
}
