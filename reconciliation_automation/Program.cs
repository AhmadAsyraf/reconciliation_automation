using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OleDb;
using System.IO;
using ExcelDataReader;

namespace reconciliation_automation
{
    // Model for storing reconciliation results
    public class ReconResult
    {
        public string Reference { get; set; }
        public string Counterparty { get; set; }
        public double BankAmount { get; set; }
        public double ExpectedAmount { get; set; }
        public string Status { get; set; }
    }

    class Program
    {
        // Update this path if your Access database is elsewhere
        static string accessConnection =
        @"Provider=Microsoft.ACE.OLEDB.12.0;
        Data Source=ReconciliationDB.accdb;";

        static void Main(string[] args)
        {
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);

            Console.WriteLine("Starting Reconciliation...");

            // Read Excel files
            DataTable bankTable = ReadExcel("bank_statement.xlsx");
            DataTable internalTable = ReadExcel("internal_transactions.xlsx");

            // List to store results before batch insert
            List<ReconResult> results = new List<ReconResult>();

            foreach (DataRow bankRow in bankTable.Rows)
            {
                string reference = bankRow["Reference"].ToString();
                string counterparty = bankRow["Counterparty"].ToString();
                double bankAmount = Convert.ToDouble(bankRow["Amount"]);

                bool matched = false;

                foreach (DataRow internalRow in internalTable.Rows)
                {
                    string invoice = internalRow["InvoiceID"].ToString();
                    double expectedAmount = Convert.ToDouble(internalRow["ExpectedAmount"]);
                    string paymentType = internalRow["PaymentType"].ToString();
                    double fee = Convert.ToDouble(internalRow["Fee"]);

                    // Exact Gross Match
                    if (reference == invoice && bankAmount == expectedAmount)
                    {
                        Console.WriteLine($"{reference} Matched (Gross)");
                        results.Add(new ReconResult
                        {
                            Reference = reference,
                            Counterparty = counterparty,
                            BankAmount = bankAmount,
                            ExpectedAmount = expectedAmount,
                            Status = "Matched (Gross)"
                        });
                        matched = true;
                        break;
                    }

                    // Net Match (Bank paid net)
                    if (reference == invoice && paymentType == "Net" && bankAmount == expectedAmount - fee)
                    {
                        Console.WriteLine($"{reference} Matched (Net)");
                        results.Add(new ReconResult
                        {
                            Reference = reference,
                            Counterparty = counterparty,
                            BankAmount = bankAmount,
                            ExpectedAmount = expectedAmount,
                            Status = "Matched (Net)"
                        });
                        matched = true;
                        break;
                    }
                }

                // Unmatched transactions
                if (!matched)
                {
                    Console.WriteLine($"{reference} Unmatched");
                    results.Add(new ReconResult
                    {
                        Reference = reference,
                        Counterparty = counterparty,
                        BankAmount = bankAmount,
                        ExpectedAmount = 0,
                        Status = "Unmatched"
                    });
                }
            }

            // Persist results to Access table ReconciliationResult
            SaveResultsToAccess(results);

            Console.WriteLine("Reconciliation Completed.");
            Console.ReadLine();
        }

        // Function to read Excel file with headers
        static DataTable ReadExcel(string path)
        {
            using (var stream = File.Open(path, FileMode.Open, FileAccess.Read))
            {
                using (var reader = ExcelReaderFactory.CreateReader(stream))
                {
                    var result = reader.AsDataSet(new ExcelDataSetConfiguration()
                    {
                        ConfigureDataTable = (_) => new ExcelDataTableConfiguration()
                        {
                            UseHeaderRow = true
                        }
                    });

                    return result.Tables[0];
                }
            }
        }

        // Inserts reconciliation results into Access table named ReconciliationResult
        // Make sure the Access DB has a table ReconciliationResult with columns:
        // [Reference] TEXT, [Counterparty] TEXT, [BankAmount] DOUBLE, [ExpectedAmount] DOUBLE, [Status] TEXT
        static void SaveResultsToAccess(List<ReconResult> results)
        {
            if (results == null || results.Count == 0)
                return;

            using (var conn = new OleDbConnection(accessConnection))
            {
                conn.Open();

                using (var trans = conn.BeginTransaction())
                using (var cmd = conn.CreateCommand())
                {
                    cmd.Transaction = trans;
                    cmd.CommandText = "INSERT INTO ReconciliationResult ([Reference],[Counterparty],[BankAmount],[ExpectedAmount],[Status]) VALUES (?,?,?,?,?)";

                    cmd.Parameters.Add(new OleDbParameter("Reference", OleDbType.VarWChar));
                    cmd.Parameters.Add(new OleDbParameter("Counterparty", OleDbType.VarWChar));
                    cmd.Parameters.Add(new OleDbParameter("BankAmount", OleDbType.Double));
                    cmd.Parameters.Add(new OleDbParameter("ExpectedAmount", OleDbType.Double));
                    cmd.Parameters.Add(new OleDbParameter("Status", OleDbType.VarWChar));

                    try
                    {
                        foreach (var r in results)
                        {
                            cmd.Parameters[0].Value = r.Reference ?? string.Empty;
                            cmd.Parameters[1].Value = r.Counterparty ?? string.Empty;
                            cmd.Parameters[2].Value = r.BankAmount;
                            cmd.Parameters[3].Value = r.ExpectedAmount;
                            cmd.Parameters[4].Value = r.Status ?? string.Empty;

                            cmd.ExecuteNonQuery();
                        }

                        trans.Commit();
                        Console.WriteLine($"Saved {results.Count} rows to Access table 'ReconciliationResult'.");
                    }
                    catch (Exception ex)
                    {
                        trans.Rollback();
                        Console.WriteLine($"Error saving results to Access: {ex.Message}");
                    }
                }
            }
        }

       //
    }
}