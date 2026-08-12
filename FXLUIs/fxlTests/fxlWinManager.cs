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
        private static bool _isDisposed = false;

        public static fxlWpfF2V? ShowDialog()
        {
            // Clean up any existing window
            CleanupWindow();

            try
            {
                // Create new window
                _window = new fxlWpfF2V();
                _window.Closed += Window_Closed;

                // Get Excel window handle
                FXL.Application excel = (FXL.Application)ExcelDnaUtil.Application;

                // Set the owner to Excel
                var helper = new WindowInteropHelper(_window)
                {
                    Owner = new IntPtr(excel.Hwnd)
                };

                // Show the dialog modally
                bool? result = _window.ShowDialog();

                // Return the window if result is true, otherwise null
                if (result == true)
                {
                    return _window;
                }

                return null;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"ShowDialog error: {ex.Message}");
                CleanupWindow();
                return null;
            }
        }

        private static void Window_Closed(object? sender, EventArgs e)
        {
            CleanupWindow();
        }

        private static void CleanupWindow()
        {
            try
            {
                if (_window != null)
                {
                    _window.Closed -= Window_Closed;

                    // Close the window if it's still open
                    if (_window.IsVisible)
                    {
                        try
                        {
                            _window.Close();
                        }
                        catch { }
                    }
                }
            }
            finally
            {
                _window = null;
                _isDisposed = false;

                // Force garbage collection
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        public static bool IsOpen => _window != null && !_isDisposed;
    }
}