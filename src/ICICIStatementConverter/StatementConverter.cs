using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using ExcelDataReader;

namespace ICICIStatementConverter
{
    /// <summary>
    /// Output format for the converted statement.
    /// </summary>
    public enum OutputFormat
    {
        Csv,          // comma-delimited, RFC 4180 quoting
        TabDelimited  // tab-delimited .txt
    }

    /// <summary>Which bank a statement was recognised as.</summary>
    public enum BankType
    {
        Unknown,
        Icici,
        Sbi,
        Hdfc
    }

    /// <summary>
    /// Result of a conversion run.
    /// </summary>
    public class ConversionResult
    {
        public List<string[]> Rows { get; } = new();
        public int TransactionCount => Rows.Count;
        public BankType Bank { get; set; } = BankType.Unknown;
        public string BankName => Bank switch
        {
            BankType.Icici => "ICICI",
            BankType.Sbi   => "SBI",
            BankType.Hdfc  => "HDFC",
            _              => "Unknown"
        };
        public string? AccountInfo { get; set; }
        public List<string> Warnings { get; } = new();
    }

    /// <summary>
    /// Raised when the input file cannot be read because it is password
    /// protected / encrypted. The UI turns this into a friendly "please remove
    /// the password first" message.
    /// </summary>
    public class EncryptedFileException : Exception
    {
        public EncryptedFileException(string message) : base(message) { }
    }

    /// <summary>
    /// Describes how to read one bank's "detailed statement" layout: how to
    /// recognise its header row, and where each output field lives within that
    /// header. Adding a new bank is just a matter of adding one profile below.
    /// </summary>
    internal sealed class BankProfile
    {
        public BankType Bank = BankType.Unknown;

        /// <summary>True if this row is the transaction-table header for this bank.
        /// Receives the header cells already trimmed + lower-cased.</summary>
        public Func<string[], bool> IsHeaderRow = _ => false;

        // Column locators. Each receives the trimmed+lowercased header cells and
        // returns the matching column index, or -1 if this bank has no such column.
        public Func<string[], int> SNoCol      = _ => -1;
        public Func<string[], int> DateCol     = _ => -1; // -> Moneydance "Date"
        public Func<string[], int> TxnDateCol  = _ => -1; // secondary date (ignored by Moneydance)
        public Func<string[], int> ChequeCol   = _ => -1;
        public Func<string[], int> RemarksCol  = _ => -1; // -> Moneydance "Description"
        public Func<string[], int> DebitCol    = _ => -1; // withdrawal -> Moneydance "Debit"
        public Func<string[], int> CreditCol   = _ => -1; // deposit    -> Moneydance "Credit"
        public Func<string[], int> BalanceCol  = _ => -1;
    }

    /// <summary>
    /// Converts a raw bank "Detailed Statement" .xls/.xlsx export (ICICI, SBI or
    /// HDFC) into a clean file that Moneydance's Text File Importer can read.
    ///
    /// Every bank's raw export has a block of metadata above the transaction
    /// table and a summary/legend block below it. This class recognises the
    /// bank by its header row, locates each needed column by header text, keeps
    /// only the transaction rows, normalises the dates to dd/MM/yyyy, strips
    /// thousand-separator commas from amounts, and collapses any line breaks in
    /// the description.
    ///
    /// The output columns are the same for every bank, so a single Moneydance
    /// column mapping works across all of them:
    ///   S No. | Value Date | Transaction Date | Cheque Number |
    ///   Transaction Remarks | Withdrawal | Deposit | Balance
    /// which maps to: Ignore, Date, Ignore, Ignore, Description, Debit, Credit, Balance
    /// Banks that don't have a given column (e.g. SBI has no S No.) simply leave
    /// that output cell blank.
    /// </summary>
    public static class StatementConverter
    {
        // Output header, only written when the caller asks for it.
        public static readonly string[] OutputHeader =
        {
            "S No.", "Value Date", "Transaction Date", "Cheque Number",
            "Transaction Remarks", "Withdrawal Amount(INR)",
            "Deposit Amount(INR)", "Balance(INR)"
        };

        // Matches a date like 05,06,2026 / 05/06/2026 / 5-6-26 (2- or 4-digit year).
        private static readonly Regex DateRegex =
            new(@"^\s*(\d{1,2})[,/\-](\d{1,2})[,/\-](\d{2,4})\s*$", RegexOptions.Compiled);

        private static readonly Regex WhitespaceRegex =
            new(@"\s+", RegexOptions.Compiled);

        private static readonly Regex AccountRegex =
            new(@"account\s*(?:number|no\.?)\s*[:\-]?\s*([0-9Xx]{4,})",
                RegexOptions.Compiled | RegexOptions.IgnoreCase);

        // ---- bank profiles ----------------------------------------------------

        private static readonly BankProfile[] Profiles =
        {
            // ICICI: "Value Date" + "Transaction Remarks", eight columns, comma dates.
            new BankProfile
            {
                Bank        = BankType.Icici,
                IsHeaderRow = h => h.Any(c => c == "value date") && h.Any(c => c.Contains("remark")),
                SNoCol      = h => FindIndex(h, c => c.StartsWith("s no")),
                DateCol     = h => FindIndex(h, c => c == "value date"),
                TxnDateCol  = h => FindIndex(h, c => c == "transaction date"),
                ChequeCol   = h => FindIndex(h, c => c.Contains("cheque")),
                RemarksCol  = h => FindIndex(h, c => c.Contains("remark")),
                DebitCol    = h => FindIndex(h, c => c.Contains("withdrawal")),
                CreditCol   = h => FindIndex(h, c => c.Contains("deposit")),
                BalanceCol  = h => FindIndex(h, c => c.Contains("balance")),
            },

            // SBI: "Details" + "Ref No/Cheque No", Debit/Credit pair, dd/MM/yyyy dates.
            new BankProfile
            {
                Bank        = BankType.Sbi,
                IsHeaderRow = h => h.Any(c => c == "details") && h.Any(c => c.Contains("ref no")),
                DateCol     = h => FindIndex(h, c => c == "date"),
                ChequeCol   = h => FindIndex(h, c => c.Contains("ref no") || c.Contains("cheque")),
                RemarksCol  = h => FindIndex(h, c => c == "details"),
                DebitCol    = h => FindIndex(h, c => c == "debit"),
                CreditCol   = h => FindIndex(h, c => c == "credit"),
                BalanceCol  = h => FindIndex(h, c => c == "balance"),
            },

            // HDFC: "Narration" + "Closing Balance", Withdrawal/Deposit, dd/MM/yy dates,
            // with a row of asterisks between the header and the first transaction.
            new BankProfile
            {
                Bank        = BankType.Hdfc,
                IsHeaderRow = h => h.Any(c => c == "narration") && h.Any(c => c.Contains("closing balance")),
                DateCol     = h => FindIndex(h, c => c == "date"),
                TxnDateCol  = h => FindIndex(h, c => c == "value dt"),
                ChequeCol   = h => FindIndex(h, c => c.Contains("chq") || c.Contains("ref")),
                RemarksCol  = h => FindIndex(h, c => c == "narration"),
                DebitCol    = h => FindIndex(h, c => c.Contains("withdrawal")),
                CreditCol   = h => FindIndex(h, c => c.Contains("deposit")),
                BalanceCol  = h => FindIndex(h, c => c.Contains("closing balance") || c.Contains("balance")),
            },
        };

        static StatementConverter()
        {
            // ExcelDataReader needs this to read legacy (BIFF) .xls encodings.
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        }

        /// <summary>
        /// Reads and cleans the given Excel file. Throws with a clear message if
        /// the file cannot be read, is encrypted, or contains no known statement.
        /// </summary>
        public static ConversionResult Convert(string inputPath)
        {
            if (!File.Exists(inputPath))
                throw new FileNotFoundException("The selected file does not exist.", inputPath);

            List<string[]> raw = ReadAllRows(inputPath);
            if (raw.Count == 0)
                throw new InvalidDataException("The spreadsheet appears to be empty.");

            var result = new ConversionResult();

            // 1. Detect the bank AND locate its header row in one pass.
            int headerRow = -1;
            BankProfile? profile = null;
            for (int r = 0; r < raw.Count && profile == null; r++)
            {
                string[] lower = raw[r].Select(c => c.Trim().ToLowerInvariant()).ToArray();
                foreach (var p in Profiles)
                {
                    if (p.IsHeaderRow(lower)) { profile = p; headerRow = r; break; }
                }
            }

            if (profile == null)
                throw new InvalidDataException(
                    "Could not recognise this file as an ICICI, SBI or HDFC statement. " +
                    "No known transaction-table header was found. If this is a supported " +
                    "bank, please export the full \"Detailed Statement\" rather than a " +
                    "summary or a PDF.");

            result.Bank = profile.Bank;
            result.AccountInfo = FindAccountInfo(raw);

            // 2. Map each output field to a column index using the bank's profile.
            string[] lowerHeader = raw[headerRow].Select(c => c.Trim().ToLowerInvariant()).ToArray();
            int cSno   = profile.SNoCol(lowerHeader);
            int cDate  = profile.DateCol(lowerHeader);
            int cTDate = profile.TxnDateCol(lowerHeader);
            int cChq   = profile.ChequeCol(lowerHeader);
            int cRem   = profile.RemarksCol(lowerHeader);
            int cWd    = profile.DebitCol(lowerHeader);
            int cDep   = profile.CreditCol(lowerHeader);
            int cBal   = profile.BalanceCol(lowerHeader);

            if (cDate < 0 || cRem < 0 || cWd < 0 || cDep < 0 || cBal < 0)
                throw new InvalidDataException(
                    $"This looks like a {result.BankName} statement, but one or more required " +
                    "columns (Date, Description, Debit, Credit, Balance) could not be located. " +
                    "The layout may have changed.");

            // 3. Collect data rows. Skip any separator/blank rows that sit between
            //    the header and the first transaction (HDFC has a row of asterisks
            //    there); once real transactions start, the first non-date row marks
            //    the end of the table (the summary/legend block).
            bool started = false;
            for (int r = headerRow + 1; r < raw.Count; r++)
            {
                string[] row = raw[r];
                string vDate = Cell(row, cDate);

                if (!DateRegex.IsMatch(vDate))
                {
                    if (started) break; // reached the footer / end of table
                    continue;           // still in the pre-table separator zone
                }

                started = true;
                result.Rows.Add(new[]
                {
                    Cell(row, cSno),
                    FixDate(Cell(row, cDate)),
                    FixDate(Cell(row, cTDate)),
                    Cell(row, cChq),
                    CleanText(Cell(row, cRem)),
                    FixAmount(Cell(row, cWd)),
                    FixAmount(Cell(row, cDep)),
                    FixAmount(Cell(row, cBal)),
                });
            }

            if (result.TransactionCount == 0)
                result.Warnings.Add("The table was found but contained no transaction rows.");

            return result;
        }

        /// <summary>Writes the converted rows to disk in the chosen format.</summary>
        public static void Write(ConversionResult result, string outputPath,
                                 OutputFormat format, bool includeHeader)
        {
            var sb = new StringBuilder();
            char sep = format == OutputFormat.TabDelimited ? '\t' : ',';

            IEnumerable<string[]> rows = result.Rows;
            if (includeHeader)
                rows = new[] { OutputHeader }.Concat(rows);

            foreach (var row in rows)
            {
                string line = string.Join(sep, row.Select(f => Encode(f, format)));
                sb.Append(line).Append("\r\n");
            }

            // UTF-8 without BOM keeps things simple for Moneydance's importer.
            File.WriteAllText(outputPath, sb.ToString(), new UTF8Encoding(false));
        }

        // ---- helpers ----------------------------------------------------------

        private static int FindIndex(string[] header, Func<string, bool> pred) =>
            Array.FindIndex(header, pred);

        private static string Cell(string[] row, int idx) =>
            (idx >= 0 && idx < row.Length) ? row[idx].Trim() : string.Empty;

        /// <summary>Normalises any recognised date to dd/MM/yyyy, expanding a
        /// 2-digit year to 20xx. Non-dates are returned trimmed, unchanged.</summary>
        private static string FixDate(string s)
        {
            Match m = DateRegex.Match(s);
            if (!m.Success) return s.Trim();

            int d  = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
            int mo = int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
            int y  = int.Parse(m.Groups[3].Value, CultureInfo.InvariantCulture);
            if (y < 100) y += 2000;
            return $"{d:00}/{mo:00}/{y:0000}";
        }

        // Indian formatting can use commas as thousand separators (1,51,302.40).
        // Those would break a CSV and aren't needed, so strip them.
        private static string FixAmount(string s) => s.Trim().Replace(",", "");

        // Collapse any embedded line breaks / tabs / runs of spaces into a single
        // space. SBI's "Details" column in particular wraps across multiple lines.
        private static string CleanText(string s) =>
            WhitespaceRegex.Replace(s.Trim(), " ");

        private static string Encode(string field, OutputFormat format)
        {
            if (format == OutputFormat.TabDelimited)
                return field.Replace('\t', ' ').Replace("\r", " ").Replace("\n", " ");

            // CSV / RFC 4180: quote only when needed.
            bool needsQuote = field.Contains(',') || field.Contains('"') ||
                              field.Contains('\n') || field.Contains('\r');
            if (!needsQuote) return field;
            return "\"" + field.Replace("\"", "\"\"") + "\"";
        }

        /// <summary>Best-effort account number extraction, for the log line only.
        /// Handles both the "label cell + value cell" form (ICICI) and the
        /// "Account Number : 12345" embedded form (SBI, HDFC).</summary>
        private static string? FindAccountInfo(List<string[]> raw)
        {
            // Form 1: a cell that is exactly "Account Number", value in a later cell.
            foreach (var row in raw)
            {
                int idx = Array.FindIndex(row, c => c.Trim()
                    .Equals("Account Number", StringComparison.OrdinalIgnoreCase));
                if (idx >= 0)
                {
                    string? val = row.Skip(idx + 1).FirstOrDefault(c => !string.IsNullOrWhiteSpace(c));
                    if (!string.IsNullOrWhiteSpace(val)) return val.Trim();
                }
            }

            // Form 2: "Account Number : 12345" / "Account No :12345" inside one cell.
            foreach (var row in raw)
                foreach (var cell in row)
                {
                    Match m = AccountRegex.Match(cell ?? string.Empty);
                    if (m.Success) return m.Groups[1].Value;
                }

            return null;
        }

        /// <summary>
        /// Reads every row of the first worksheet into string[] rows, using no
        /// header. Numeric cells are formatted culture-invariantly. Password
        /// protected / encrypted files raise <see cref="EncryptedFileException"/>.
        /// </summary>
        private static List<string[]> ReadAllRows(string path)
        {
            var rows = new List<string[]>();

            FileStream stream;
            try
            {
                stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            }
            catch (Exception ex)
            {
                throw new IOException("The file could not be opened: " + ex.Message, ex);
            }

            try
            {
                using IExcelDataReader reader = ExcelReaderFactory.CreateReader(stream);

                // First worksheet only.
                while (reader.Read())
                {
                    var row = new string[reader.FieldCount];
                    for (int c = 0; c < reader.FieldCount; c++)
                        row[c] = CellToString(reader.GetValue(c));
                    rows.Add(row);
                }
            }
            catch (Exception ex) when (LooksEncrypted(ex))
            {
                throw new EncryptedFileException(
                    "This file looks password protected, so it can't be read directly.\n\n" +
                    "SBI (and sometimes other banks) protect statement downloads with a " +
                    "password. To convert it:\n" +
                    "  1. Open the file in Excel and enter its password.\n" +
                    "  2. Save a copy without a password " +
                    "(File \u2192 Save As \u2192 Tools \u2192 General Options \u2192 clear the password).\n" +
                    "  3. Run that unprotected copy through this app.");
            }
            finally
            {
                stream.Dispose();
            }

            return rows;
        }

        // ExcelDataReader doesn't have a single "encrypted" exception type, so we
        // sniff the message. Encrypted OOXML/BIFF files surface as these.
        private static bool LooksEncrypted(Exception ex)
        {
            string m = ex.Message.ToLowerInvariant();
            return m.Contains("encrypt") || m.Contains("password") ||
                   m.Contains("workbook in ole2") || m.Contains("not supported file format");
        }

        private static string CellToString(object? value)
        {
            switch (value)
            {
                case null:
                    return string.Empty;
                case string s:
                    return s;
                case double d:
                    // "1" for 1.0, "51302.4" for 51302.40, "2.99" for 2.99.
                    return d.ToString("0.############", CultureInfo.InvariantCulture);
                case DateTime dt:
                    return dt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
                case bool b:
                    return b ? "TRUE" : "FALSE";
                default:
                    return System.Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
            }
        }
    }
}
