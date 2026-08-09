using System.Windows;
using System.Windows.Controls;
using ExcelDna.Integration;
using MSOIXL = Microsoft.Office.Interop.Excel;

namespace FXLUIs.fxlWPF
{
    public partial class fxlPVVC : Window
    {
        dynamic FXL = ExcelDnaUtil.Application;
        MSOIXL.Range R2WU;

        public fxlPVVC()
        {
            InitializeComponent();
            try
            {
                R2WU = FXL.Selection;
                this.txtWorkingRange.Text = R2WU.Address;
            }
            catch { }
        }

        private void btnOK_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var selectedRange = FXL.Range(FXL.Selection.Address);
                MessageBox.Show(selectedRange.Address);
                selectedRange = FXL.Selection.SpecialCells(MSOIXL.XlCellType.xlCellTypeVisible);
                MessageBox.Show(selectedRange.Address);
            }
            catch { }
        }

        private void btnCancel_Click(object sender, RoutedEventArgs e)
        {
            this.Close();
        }

        private void RangeSelection(object sender, RoutedEventArgs e)
        {
            try
            {

                this.Hide();
                bool IsValidInput = false;
                while (!IsValidInput)
                {
                    var fxlRng = FXL.InputBox("Select a range", "Range Selection", Type: 8);
                    if (fxlRng == null) return;
                    txtWorkingRange.Text = fxlRng.Address;
                    IsValidInput = true;
                }
            }
            catch { } // Handle exceptions silently, you may want to log or display the error in a real application
            finally
            {
                this.ShowDialog();
                this.Activate();
            }
        }

        private void txtWorkingRange_TextChanged(object sender, TextChangedEventArgs e)
        {
            try
            {
                txtStatus.Foreground = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Colors.Green);
                R2WU = FXL.Range(txtWorkingRange.Text);
                txtStatus.Text = "Range to work with contains:\n- Total Areas: " + R2WU.Areas.Count + "\n- Total Cells: " + R2WU.Cells.Count + "\n- Total Visible Cells: " + R2WU.SpecialCells(MSOIXL.XlCellType.xlCellTypeVisible).Count;
                if (R2WU == null) { this.btnOK.IsEnabled = false; } else { this.btnOK.IsEnabled = true; }
            }
            catch
            {
                this.btnOK.IsEnabled = false;
                txtStatus.Foreground = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Colors.Red);
                txtStatus.Text = "Invalid range.\nPlease ensure providing a valid range address.";
            }
        }
    }
}
