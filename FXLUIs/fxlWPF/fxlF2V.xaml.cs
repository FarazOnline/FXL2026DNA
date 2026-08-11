using System;
using System.Windows;
using System.Windows.Input;
using ExcelDna.Integration;
using System.Windows.Controls;
using FXL = Microsoft.Office.Interop.Excel;

namespace FXLUIs.fxlWPF
{
    public partial class fxlWpfF2V : Window
    {
        FXL.Application XL = (FXL.Application)ExcelDnaUtil.Application;
        FXL.Range R2WU;
        public fxlWpfF2V()
        {
            InitializeComponent();
            Loaded += fxlWpfF2V_Loaded;
            Activated += fxlWpfF2V_Activated;
            txtR2WU.Text = XL.Selection.Address;
        }

        private void fxlWpfF2V_Loaded(object sender, RoutedEventArgs e)
        {
            txtR2WU.Focus();
            Keyboard.Focus(txtR2WU);
        }

        private void fxlWpfF2V_Activated(object? sender, EventArgs e)
        {
            Dispatcher.BeginInvoke(
               new Action(() =>
               {
                   txtR2WU.Focus();
                   Keyboard.Focus(txtR2WU);
               }));
        }

        private void RngSlxn(object sender, RoutedEventArgs e)
        {
            Hide();
            try
            {
                object result = XL.InputBox(
                    "Select the required range:",
                    "Select Range",
                    XL.Selection.Address,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    8);
                if (result is FXL.Range range)
                {
                    txtR2WU.Text = range.Address;
                }
            }
            finally
            {
                Show();
                Activate();
            }
        }

        private void btnCancelOperation(object sender, RoutedEventArgs e)
        {
            Close();
        }

        private void R2WUChanged(object sender, TextChangedEventArgs e)
        {
            try
            {
                if (XL.Range[txtR2WU.Text] is FXL.Range)
                {
                    R2WU = XL.Range[txtR2WU.Text];
                    btnOK.IsEnabled = true;
                }
                else { btnOK.IsEnabled = false; }
            }
            catch { btnOK.IsEnabled = false; }
        }
    }
}