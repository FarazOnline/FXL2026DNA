
using System;
using System.Windows;
using System.Windows.Input;
using ExcelDna.Integration;
using System.Windows.Controls;
using FXL = Microsoft.Office.Interop.Excel;

namespace FXLUIs.fxlWpfF2V
{
    public partial class fxlWpfF2V : Window
    {
        FXL.Application XL = (FXL.Application)ExcelDnaUtil.Application;
        FXL.Range R2WU;
        private bool _isSelectingRange = false;
        private bool _isClosing = false;

        public fxlWpfF2V()
        {
            InitializeComponent();
            Loaded += fxlWpfF2V_Loaded;
            Activated += fxlWpfF2V_Activated;
            txtR2WU.Text = XL.Selection.Address;

            // Handle the closing event
            Closing += fxlWpfF2V_Closing;
        }

        private void fxlWpfF2V_Closing(object sender, System.ComponentModel.CancelEventArgs e)
        {
            _isClosing = true;
        }

        private void fxlWpfF2V_Loaded(object sender, RoutedEventArgs e)
        {
            txtR2WU.Focus();
            Keyboard.Focus(txtR2WU);
        }

        private void fxlWpfF2V_Activated(object? sender, EventArgs e)
        {
            // Don't steal focus if we're in the middle of range selection
            if (!_isSelectingRange && !_isClosing)
            {
                Dispatcher.BeginInvoke(
                   new Action(() =>
                   {
                       txtR2WU.Focus();
                       Keyboard.Focus(txtR2WU);
                   }));
            }
        }

        private void RngSlxn(object sender, RoutedEventArgs e)
        {
            _isSelectingRange = true;

            try
            {
                // Store the current text before hiding
                string currentAddress = txtR2WU.Text;

                // Hide the WPF dialog
                Hide();

                // Show Excel InputBox
                object result = null;
                try
                {
                    result = XL.InputBox(
                        "Select the required range:",
                        "Select Range",
                        currentAddress,
                        Type.Missing,
                        Type.Missing,
                        Type.Missing,
                        Type.Missing,
                        8);
                }
                catch (Exception ex)
                {
                    // Handle any InputBox errors
                    System.Diagnostics.Debug.WriteLine($"InputBox error: {ex.Message}");
                    result = null;
                }

                // Check if the dialog is still open
                if (!_isClosing)
                {
                    // Process the result if it's a range
                    if (result is FXL.Range range && range != null)
                    {
                        try
                        {
                            txtR2WU.Text = range.Address;
                            R2WU = range;
                            btnOK.IsEnabled = true;
                        }
                        catch (Exception ex)
                        {
                            System.Diagnostics.Debug.WriteLine($"Range processing error: {ex.Message}");
                        }
                    }
                    else
                    {
                        // User cancelled - restore previous text
                        txtR2WU.Text = currentAddress;
                    }
                }
            }
            finally
            {
                _isSelectingRange = false;

                // Only show the dialog if we're not closing
                if (!_isClosing)
                {
                    try
                    {
                        Show();
                        Activate();
                        // Give focus back to the textbox
                        Dispatcher.BeginInvoke(new Action(() =>
                        {
                            txtR2WU.Focus();
                            Keyboard.Focus(txtR2WU);
                        }));
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine($"Show dialog error: {ex.Message}");
                    }
                }
            }
        }        

        private void btnCancelOperation(object sender, RoutedEventArgs e)
        {
            _isClosing = true;

            // Clean up any COM objects before closing
            if (R2WU != null)
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(R2WU);
                R2WU = null;
            }

            Close();
        }

        private void R2WUChanged(object sender, TextChangedEventArgs e)
        {
            // Skip validation if we're in the middle of range selection or closing
            if (_isSelectingRange || _isClosing)
                return;

            try
            {
                if (!string.IsNullOrEmpty(txtR2WU.Text))
                {
                    // Try to get the range to validate
                    FXL.Range testRange = XL.Range[txtR2WU.Text];
                    if (testRange != null)
                    {
                        btnOK.IsEnabled = true;
                        R2WU = testRange;
                    }
                    else
                    {
                        btnOK.IsEnabled = false;
                    }
                }
                else
                {
                    btnOK.IsEnabled = false;
                }
            }
            catch
            {
                btnOK.IsEnabled = false;
            }
        }

        // Clean up COM objects when the window closes
        protected override void OnClosed(EventArgs e)
        {
            base.OnClosed(e);

            if (R2WU != null)
            {
                try
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(R2WU);
                }
                catch { }
                R2WU = null;
            }

            // Force garbage collection to clean up COM references
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
    }
}

//using System;
//using System.Windows;
//using System.Windows.Input;
//using ExcelDna.Integration;
//using System.Windows.Controls;
//using FXL = Microsoft.Office.Interop.Excel;
//using System.Windows.Media;

//namespace FXLUIs.fxlWPF
//{
//    public partial class fxlWpfF2V : Window
//    {
//        FXL.Application XL = (FXL.Application)ExcelDnaUtil.Application;
//        FXL.Range R2WU;
//        public fxlWpfF2V()
//        {
//            InitializeComponent();
//            Loaded += fxlWpfF2V_Loaded;
//            Activated += fxlWpfF2V_Activated;
//            txtR2WU.Text = XL.Selection.Address;
//        }

//        private void fxlWpfF2V_Loaded(object sender, RoutedEventArgs e)
//        {
//            txtR2WU.Focus();
//            Keyboard.Focus(txtR2WU);
//        }

//        private void fxlWpfF2V_Activated(object? sender, EventArgs e)
//        {
//            Dispatcher.BeginInvoke(
//               new Action(() =>
//               {
//                   txtR2WU.Focus();
//                   Keyboard.Focus(txtR2WU);
//               }));
//        }

//        private void RngSlxn(object sender, RoutedEventArgs e)
//        {
//            Hide();
//            try
//            {
//                object result = XL.InputBox(
//                    "Select the required range:",
//                    "Select Range",
//                    XL.Selection.Address,
//                    Type.Missing,
//                    Type.Missing,
//                    Type.Missing,
//                    Type.Missing,
//                    8);
//                if (result is FXL.Range range)
//                {
//                    txtR2WU.Text = range.Address;
//                }
//            }
//            finally
//            {
//                Show();
//                Activate();
//            }
//        }

//        private void btnCancelOperation(object sender, RoutedEventArgs e)
//        {
//            Close();
//        }

//        private void btnOKOperation(object sender, RoutedEventArgs e)
//        {
//            MessageBox.Show("Test");
//        }

//        private void R2WUChanged(object sender, TextChangedEventArgs e)
//        {
//            try
//            {
//                //if (XL.Range[txtR2WU.Text] is FXL.Range)
//                //{
//                //    R2WU = XL.Range[txtR2WU.Text];
//                //    btnOK.IsEnabled = true;
//                //    txtStatus.Foreground = new SolidColorBrush(Colors.Green);
//                //    txtStatus.Text = "Selected range(s) contain(s):\n- "
//                //        + R2WU.Cells.Count + " cells, " + R2WU.Cells.SpecialCells(FXL.XlCellType.xlCellTypeFormulas).Count + " with formula(s).\n- " + R2WU.Cells.SpecialCells(FXL.XlCellType.xlCellTypeVisible).Count + " are visible, " + R2WU.Cells.SpecialCells(FXL.XlCellType.xlCellTypeVisible).SpecialCells(FXL.XlCellType.xlCellTypeFormulas).Count + " with formula(s).";
//                //}
//                //else
//                //{
//                //    btnOK.IsEnabled = false;
//                //}
//            }
//            catch
//            {
//                //btnOK.IsEnabled = false;
//                //txtStatus.Foreground = new SolidColorBrush(Colors.Red);
//                //txtStatus.Text = "Invalid range address.\nPlease enter a valid range.";
//            }
//        }

//        private void R2WUFocus(object sender, KeyboardFocusChangedEventArgs e)
//        {
//            txtR2WU.SelectAll();
//        }
//    }
//}