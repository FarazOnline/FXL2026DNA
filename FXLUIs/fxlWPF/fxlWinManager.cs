using System;
using System.Windows;
using System.Windows.Interop;
using FXL = Microsoft.Office.Interop.Excel;
using ExcelDna.Integration;

namespace FXLUIs.fxlWPF
{
    public static class fxlWinManager
    {
        private static fxlWpfF2V? _window;
        private static bool _dialogRunning;

        public static void Show()
        {
            // Already have the one and only instance.
            if (_window != null)
            {
                // If the modal dialog is currently hidden because
                // FXL InputBox is active, bring it back.
                if (!_window.IsVisible)
                {
                    _window.Show();
                }

                _window.Activate();
                return;
            }

            // Create the one and only instance.
            _window = new fxlWpfF2V();

            _window.Closed += Window_Closed;

            // Make FXL the owner of the WPF window.
            FXL.Application excel =
                (FXL.Application)ExcelDnaUtil.Application;

            var helper = new WindowInteropHelper(_window)
            {
                Owner = new IntPtr(excel.Hwnd)
            };

            _dialogRunning = true;

            try
            {
                // THIS IS THE IMPORTANT PART.
                //
                // The WPF is genuinely modal with respect to FXL,
                // so keyboard focus belongs to the WPF controls.
                _window.ShowDialog();
            }
            finally
            {
                _dialogRunning = false;
            }
        }

        private static void Window_Closed(
            object? sender,
            EventArgs e)
        {
            if (_window != null)
            {
                _window.Closed -= Window_Closed;
            }

            _window = null;
            _dialogRunning = false;
        }

        public static fxlWpfF2V? Window => _window;

        public static bool IsOpen =>
            _window != null;

        public static bool IsDialogRunning =>
            _dialogRunning;
    }
}