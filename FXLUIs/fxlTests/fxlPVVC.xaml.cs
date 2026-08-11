using ExcelDna.Integration;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using Excel = Microsoft.Office.Interop.Excel;

namespace FXLUIs.fxlWPF
{
    public partial class fxlPVVC : Window
    {
        Excel.Application app = (Excel.Application)ExcelDnaUtil.Application;
        dynamic FXL = ExcelDnaUtil.Application;
        Excel.Range R2WU;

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
                selectedRange = FXL.Selection.SpecialCells(Excel.XlCellType.xlCellTypeVisible);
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
                R2WU = FXL.Range(txtWorkingRange.Text);
                if (R2WU == null)
                { this.btnOK.IsEnabled = false; }
                else { this.btnOK.IsEnabled = true; }
            }
            //txtStatus.Foreground = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Colors.Green);
            //R2WU = FXL.Range(txtWorkingRange.Text);
            //HashSet<string> uniqueCells = new HashSet<string>();
            //foreach (Excel.Range area in R2WU.Areas)
            //{
            //    foreach (Excel.Range cell in area.Cells)
            //    {
            //        uniqueCells.Add(cell.Address[false, false]);
            //    }
            //}
            //int uniqueCount = uniqueCells.Count;
            //txtStatus.Text = "Range to work with contains:\n" + "- Total Areas: " + R2WU.Areas.Count + "\n- Total Unique Cells: " + uniqueCount + "\n- Total Visible Cells: " + R2WU.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Count;
            //Excel.Range R2WU2 = null;
            //foreach (Excel.Range area in R2WU.Areas)
            //{
            //    if (R2WU2 == null)
            //        R2WU2 = area;
            //    else
            //        R2WU2 = app.Union(R2WU2, area);
            //}
            //txtStatus.Text = "Range to work with contains:\n- Total Areas: " + R2WU.Areas.Count + "\n- Total Cells: " + R2WU2.Cells.Count + "\n- Total Visible Cells: " + R2WU2.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Count;
            //if (R2WU == null) { this.btnOK.IsEnabled = false; } else { this.btnOK.IsEnabled = true; }
            catch
            {
                this.btnOK.IsEnabled = false;
                txtStatus.Foreground = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Colors.Red);
                txtStatus.Text = "Invalid range.\nPlease ensure providing a valid range address.";
            }
        }
    }
}
