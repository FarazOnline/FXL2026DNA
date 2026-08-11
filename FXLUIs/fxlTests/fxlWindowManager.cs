using System;
using System.Windows;
using ExcelDna.Integration;
using System.Windows.Interop;

namespace FXLUIs.fxlWPF
{
    public static class fxlWindowManager
    {
        private static fxlPVVC _fxlPVVCWindow;
        public static void ShowPVVCWindow()
        {
            if (_fxlPVVCWindow != null)
            {
                if (_fxlPVVCWindow.WindowState == WindowState.Minimized)
                {
                    _fxlPVVCWindow.WindowState = WindowState.Normal; // Restore the window if it is minimized
                }
                _fxlPVVCWindow.Activate(); // Bring the existing window to the front
                return;
            }
            _fxlPVVCWindow = new fxlPVVC();
            var helper = new WindowInteropHelper(_fxlPVVCWindow); // Create a WindowInteropHelper for the new window
            helper.Owner = (IntPtr)ExcelDnaUtil.WindowHandle; // Set the owner to the main window
            _fxlPVVCWindow.Closed += (s, e) => { _fxlPVVCWindow = null; }; // Reset the reference when the window is closed
            _fxlPVVCWindow.WindowStartupLocation = WindowStartupLocation.CenterOwner; // Center the window over the owner
            _fxlPVVCWindow.ShowDialog();
        }
    }
}
