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
        private FXL.Application _xlApp;
        private FXL.Range _selectedRange;
        private bool _isClosing = false;
        private bool _isSelectingRange = false;

        public fxlWpfF2V()
        {
            InitializeComponent();

            // Get Excel application once and store it
            _xlApp = (FXL.Application)ExcelDnaUtil.Application;

            // Set up event handlers
            Loaded += OnLoaded;
            Activated += OnActivated;
            Closing += OnClosing;
            KeyDown += OnKeyDown; // Handle key events at window level

            // Set initial text
            try
            {
                txtR2WU.Text = _xlApp.Selection?.Address ?? "";
            }
            catch
            {
                txtR2WU.Text = "";
            }
        }

        private void OnLoaded(object sender, RoutedEventArgs e)
        {
            // Set focus to textbox after window is loaded
            Dispatcher.BeginInvoke(new Action(() =>
            {
                txtR2WU.Focus();
                Keyboard.Focus(txtR2WU);
                txtR2WU.SelectAll();
            }));
        }

        private void OnActivated(object? sender, EventArgs e)
        {
            // Don't steal focus during range selection or closing
            if (_isSelectingRange || _isClosing)
                return;

            Dispatcher.BeginInvoke(new Action(() =>
            {
                if (!_isClosing && !_isSelectingRange)
                {
                    txtR2WU.Focus();
                    Keyboard.Focus(txtR2WU);
                }
            }));
        }

        private void OnClosing(object? sender, System.ComponentModel.CancelEventArgs e)
        {
            _isClosing = true;

            // Clean up COM objects
            CleanupCOMObjects();
        }

        private void OnKeyDown(object sender, KeyEventArgs e)
        {
            // Handle Esc key explicitly
            if (e.Key == Key.Escape)
            {
                e.Handled = true;

                // If we're selecting a range, cancel that first
                if (_isSelectingRange)
                {
                    _isSelectingRange = false;
                    // Don't close the dialog, just cancel the range selection
                    return;
                }

                // Close the dialog
                CloseDialog();
            }
            else if (e.Key == Key.Enter && btnOK.IsEnabled)
            {
                e.Handled = true;
                ConfirmRange();
            }
        }

        private void RngSlxn(object sender, RoutedEventArgs e)
        {
            if (_isClosing)
                return;

            _isSelectingRange = true;

            // Store current text
            string currentAddress = txtR2WU.Text;

            try
            {
                // Hide the WPF dialog
                Hide();

                // Show Excel InputBox with proper error handling
                object result = null;
                try
                {
                    result = _xlApp.InputBox(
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
                    System.Diagnostics.Debug.WriteLine($"InputBox error: {ex.Message}");
                    result = null;
                }

                // Process the result if we're not closing
                if (!_isClosing && result is FXL.Range range && range != null)
                {
                    try
                    {
                        string newAddress = range.Address;
                        txtR2WU.Text = newAddress;
                        _selectedRange = range;
                        btnOK.IsEnabled = true;
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine($"Range processing error: {ex.Message}");
                        txtR2WU.Text = currentAddress;
                    }
                }
                else if (!_isClosing)
                {
                    // User cancelled or invalid selection
                    txtR2WU.Text = currentAddress;
                }
            }
            finally
            {
                _isSelectingRange = false;

                // Show the dialog again if not closing
                if (!_isClosing)
                {
                    try
                    {
                        Show();
                        Activate();

                        // Restore focus to textbox
                        Dispatcher.BeginInvoke(new Action(() =>
                        {
                            txtR2WU.Focus();
                            Keyboard.Focus(txtR2WU);
                            txtR2WU.SelectAll();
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
            CloseDialog();
        }

        private void btnOK_Click(object sender, RoutedEventArgs e)
        {
            ConfirmRange();
        }

        private void ConfirmRange()
        {
            if (!btnOK.IsEnabled || _isClosing)
                return;

            try
            {
                // Validate the range one more time
                if (_selectedRange != null || !string.IsNullOrEmpty(txtR2WU.Text))
                {
                    // Dialog will be closed, and the range will be available via the property
                    DialogResult = true;
                    CloseDialog();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Confirm range error: {ex.Message}");
                btnOK.IsEnabled = false;
            }
        }

        private void CloseDialog()
        {
            if (_isClosing)
                return;

            _isClosing = true;

            try
            {
                DialogResult = false;
                Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Close dialog error: {ex.Message}");
            }
        }

        private void R2WUChanged(object sender, TextChangedEventArgs e)
        {
            // Skip validation during range selection or closing
            if (_isSelectingRange || _isClosing)
                return;

            try
            {
                string text = txtR2WU.Text?.Trim() ?? "";

                if (!string.IsNullOrEmpty(text))
                {
                    try
                    {
                        // Try to get the range to validate
                        FXL.Range testRange = _xlApp.Range[text];
                        if (testRange != null)
                        {
                            _selectedRange = testRange;
                            btnOK.IsEnabled = true;
                            return;
                        }
                    }
                    catch
                    {
                        // Invalid range
                    }
                }

                btnOK.IsEnabled = false;
                _selectedRange = null;
            }
            catch
            {
                btnOK.IsEnabled = false;
                _selectedRange = null;
            }
        }

        private void CleanupCOMObjects()
        {
            try
            {
                if (_selectedRange != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(_selectedRange);
                    _selectedRange = null;
                }

                // Don't release _xlApp here as it's shared
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Cleanup error: {ex.Message}");
            }
        }

        protected override void OnClosed(EventArgs e)
        {
            base.OnClosed(e);

            // Force cleanup
            CleanupCOMObjects();

            // Force garbage collection to clean up COM references
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        // Public property to get the selected range
        public FXL.Range SelectedRange => _selectedRange;
    }
}