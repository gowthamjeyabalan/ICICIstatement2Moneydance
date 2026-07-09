using System;
using System.IO;
using System.Windows;
using Microsoft.Win32;

namespace ICICIStatementConverter
{
    public partial class MainWindow : Window
    {
        private string? _inputPath;

        public MainWindow()
        {
            InitializeComponent();
        }

        // ---- file selection ---------------------------------------------------

        private void BrowseButton_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog
            {
                Title = "Select a bank statement",
                Filter = "Excel files (*.xls;*.xlsx)|*.xls;*.xlsx|All files (*.*)|*.*"
            };
            if (dlg.ShowDialog() == true)
                SetInputFile(dlg.FileName);
        }

        private void Window_DragOver(object sender, DragEventArgs e)
        {
            e.Effects = DragDropEffects.None;
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                if (e.Data.GetData(DataFormats.FileDrop) is string[] files &&
                    files.Length > 0 && IsExcel(files[0]))
                {
                    e.Effects = DragDropEffects.Copy;
                }
            }
            e.Handled = true;
        }

        private void Window_Drop(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop) &&
                e.Data.GetData(DataFormats.FileDrop) is string[] files && files.Length > 0)
            {
                if (IsExcel(files[0]))
                    SetInputFile(files[0]);
                else
                    Log("That file isn't an .xls or .xlsx. Please drop an Excel statement.");
            }
        }

        private static bool IsExcel(string path)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            return ext == ".xls" || ext == ".xlsx";
        }

        private void SetInputFile(string path)
        {
            _inputPath = path;
            SelectedFileText.Text = path;
            ConvertButton.IsEnabled = true;
            Log($"Loaded: {Path.GetFileName(path)}");
        }

        // ---- conversion -------------------------------------------------------

        private void ConvertButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrEmpty(_inputPath)) return;

            OutputFormat format = TabRadio.IsChecked == true
                ? OutputFormat.TabDelimited
                : OutputFormat.Csv;
            bool includeHeader = HeaderCheck.IsChecked == true;
            string ext = format == OutputFormat.TabDelimited ? ".txt" : ".csv";

            try
            {
                ConversionResult result = StatementConverter.Convert(_inputPath);

                Log($"Detected: {result.BankName} statement.");

                if (result.TransactionCount == 0)
                {
                    Log("No transactions were found in that file. Nothing to save.");
                    foreach (var w in result.Warnings) Log("  • " + w);
                    return;
                }

                string suggested = Path.GetFileNameWithoutExtension(_inputPath) + "_moneydance" + ext;
                var save = new SaveFileDialog
                {
                    Title = "Save converted statement",
                    FileName = suggested,
                    InitialDirectory = Path.GetDirectoryName(_inputPath) ?? "",
                    Filter = format == OutputFormat.TabDelimited
                        ? "Tab-delimited text (*.txt)|*.txt"
                        : "CSV file (*.csv)|*.csv"
                };
                if (save.ShowDialog() != true)
                {
                    Log("Save cancelled.");
                    return;
                }

                StatementConverter.Write(result, save.FileName, format, includeHeader);

                Log("");
                Log($"✔ Done — {result.TransactionCount} transactions written.");
                if (!string.IsNullOrWhiteSpace(result.AccountInfo))
                    Log($"  Account: {result.AccountInfo}");
                Log($"  Saved to: {save.FileName}");
                foreach (var w in result.Warnings) Log("  ⚠ " + w);
                Log("");
                Log("Import into Moneydance with these settings:");
                Log($"  • Field Delimiter: {(format == OutputFormat.TabDelimited ? "[tab]" : "Comma")}");
                Log("  • Date Format: Day Month Year");
                Log("  • Decimal Point: .");
                Log("  • Column mapping: Ignore, Date, Ignore, Ignore,");
                Log("    Description, Debit Amount, Credit Amount, Balance");
                Log("  Tip: import into a Test account first to check the result.");
            }
            catch (EncryptedFileException ex)
            {
                Log("");
                Log("🔒 " + ex.Message);
                MessageBox.Show(ex.Message, "Password-protected file",
                    MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                Log("");
                Log("✖ Conversion failed: " + ex.Message);
                MessageBox.Show(ex.Message, "Conversion failed",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        // ---- logging ----------------------------------------------------------

        private void Log(string message)
        {
            if (LogText.Text == "Ready. Drop or browse for a statement to begin.")
                LogText.Text = "";
            LogText.Text += (LogText.Text.Length > 0 ? "\n" : "") + message;
        }
    }
}
