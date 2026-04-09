
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Net;
using System.Net.Mail;
using ExcelDataReader;




namespace DepositeExcelLoading
{
    class Program
    {
        static void Main(string[] args)
        {
            // Required for ExcelDataReader on .NET Framework / .NET Core when reading legacy encodings
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);

            string folderPath = ConfigurationManager.AppSettings["FolderPath"] ?? Directory.GetCurrentDirectory();
            string connectionString = ConfigurationManager.ConnectionStrings["MainDB"]?.ConnectionString;
            bool sendEmail = string.Equals(ConfigurationManager.AppSettings["SendEmailOnCompletion"], "true", StringComparison.OrdinalIgnoreCase);
            string logFilePath = ConfigurationManager.AppSettings["LogFilePath"] ?? @"C:\ExcelReadingLogs.txt";
            string archiveFolderName = ConfigurationManager.AppSettings["ArchiveFolderName"] ?? "Archive";

            if (string.IsNullOrWhiteSpace(connectionString))
            {
                Console.WriteLine("Missing connection string 'MainDB'.");
                return;
            }

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine("Folder not found: " + folderPath);
                return;
            }

            // Determine BatchID: use configured BatchId if provided, otherwise create a new one (MAX+1)
            long batchId = 0;
            long.TryParse(ConfigurationManager.AppSettings["BatchId"], out batchId);
            if (batchId <= 0)
            {
                batchId = GetNextBatchId(connectionString);
            }

            // Ensure main Archive folder exists (under the source folder)
            string rootArchive = Path.Combine(folderPath, archiveFolderName);
            try { Directory.CreateDirectory(rootArchive); } catch { }

            Logger.Log(logFilePath, batchId, $"Job started. FolderPath={folderPath}");

            // Build archive root full path (with trailing separator) to filter out any files under Archive
            string archiveRoot = Path.GetFullPath(Path.Combine(folderPath, archiveFolderName)) + Path.DirectorySeparatorChar;

            var excelFiles = GetNonArchivedExcelFiles(folderPath, archiveFolderName);

            foreach (var path in excelFiles)
            {
                Console.WriteLine("Processing: " + path);
                Logger.Log(logFilePath, batchId, $"Reading file: {path}");

                try
                {
                    using (var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        do
                        {
                            string sheetName = reader.Name;

                            // === REQUIRED: mapping lookup via stored procedure ===
                            // Calls dbo.usp_GetExcelTabMapping @ExcelTabName = <sheet>
                            // SP returns ExcelTabName, SqlTableName (formatted as 'schema.table')
                            // Only proceed if mapping is FOUND AND schema.table == dbo.Deposit
                            var mapping = GetMappedTableForSheet(connectionString, sheetName);
                            if (!mapping.Found)
                            {
                                Logger.Log(logFilePath, batchId, $"Skipping sheet '{sheetName}' - no mapping returned by dbo.usp_GetExcelTabMapping.");
                                continue; // go to next sheet
                            }
                            // Enforce: only process Deposit table
                            if (!(string.Equals(mapping.Schema, "dbo", StringComparison.OrdinalIgnoreCase) &&
                                  string.Equals(mapping.Table, "Deposit", StringComparison.OrdinalIgnoreCase)))
                            {
                                Logger.Log(logFilePath, batchId, $"Skipping sheet '{sheetName}' - mapped table is {mapping.FullName}, only dbo.Deposit is allowed.");
                                continue;
                            }

                            var table = ReadSheet(reader);
                            if (table.Rows.Count == 0)
                            {
                                Logger.Log(logFilePath, batchId, $"Skipping EMPTY sheet '{sheetName}'.");
                                continue;
                            }

                            // Reorder to match DB table (ordinal bulk copy safety)
                            ReorderColumnsToMatchDbTable(connectionString, mapping.FullName, table);

                            var result = ReplaceAll(connectionString, mapping.FullName, table);
                            Console.WriteLine($"[{mapping.FullName}] Deleted={result.deleted}, Inserted={result.inserted}");
                            Logger.Log(logFilePath, batchId, $"Sheet '{sheetName}' -> Table {mapping.FullName}: Deleted={result.deleted}, Inserted={result.inserted}");

                            // Insert tracker row per sheet
                            InsertJobTrackerLog(
                                connectionString,
                                fileName: Path.GetFileName(path),
                                fullPath: path,
                                lastModified: File.GetLastWriteTime(path),
                                sheetName: sheetName,
                                inserted: result.inserted,
                                deleted: result.deleted,
                                error: null,
                                batchId: batchId
                            );
                        }
                        while (reader.NextResult());
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error: " + ex.Message);
                    Logger.Log(logFilePath, batchId, $"ERROR processing file '{path}': {ex}");

                    // Log the error once against the file (sheetName null)
                    InsertJobTrackerLog(
                        connectionString,
                        fileName: Path.GetFileName(path),
                        fullPath: path,
                        lastModified: File.GetLastWriteTime(path),
                        sheetName: null,
                        inserted: 0,
                        deleted: 0,
                        error: ex.ToString(),
                        batchId: batchId
                    );
                }
                finally
                {
                    // === Archive move with timestamp ===
                    try
                    {
                        string fileDir = Path.GetDirectoryName(path) ?? folderPath;
                        string archiveDir = Path.Combine(fileDir, archiveFolderName);
                        Directory.CreateDirectory(archiveDir);

                        // If the file is already under the Archive root, skip moving.
                        string fullCurrent = Path.GetFullPath(path);
                        if (fullCurrent.StartsWith(archiveRoot, StringComparison.OrdinalIgnoreCase))
                        {
                            Logger.Log(logFilePath, batchId, $"File already in Archive, skipping move: {path}");
                        }
                        else
                        {
                            string newName = Path.GetFileNameWithoutExtension(path) + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmssfff") + Path.GetExtension(path);
                            string destPath = Path.Combine(archiveDir, newName);

                            int counter = 1;
                            while (File.Exists(destPath))
                            {
                                newName = Path.GetFileNameWithoutExtension(path) + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmssfff") + $"_{counter}" + Path.GetExtension(path);
                                destPath = Path.Combine(archiveDir, newName);
                                counter++;
                            }

                            File.Move(path, destPath);
                            Logger.Log(logFilePath, batchId, $"Moved file to archive: {destPath}");
                        }
                    }
                    catch (Exception moveEx)
                    {
                        Logger.Log(logFilePath, batchId, $"ERROR moving file '{path}' to archive: {moveEx}");
                    }
                }
            }

            Console.WriteLine("Done.");
            Logger.Log(logFilePath, batchId, "Job completed.");

            // Send notification email if configured
            try
            {
                if (sendEmail && batchId > 0)
                {
                    SendBatchStatusEmail(connectionString, batchId);
                    Console.WriteLine("Notification email sent for batch " + batchId);
                    Logger.Log(logFilePath, batchId, "Notification email sent.");
                }
            }
            catch (Exception mailEx)
            {
                Console.WriteLine("Failed to send notification email: " + mailEx.Message);
                Logger.Log(logFilePath, batchId, $"ERROR sending email: {mailEx}");
            }

            Console.ReadLine();
        }


        private static List<string> GetNonArchivedExcelFiles(
    string rootFolder,
    string archiveFolderName)
        {
            if (string.IsNullOrWhiteSpace(rootFolder))
                throw new ArgumentException("Root folder path is invalid.");

            string archiveRoot = Path.GetFullPath(
                Path.Combine(rootFolder, archiveFolderName)
            ) + Path.DirectorySeparatorChar;

            return Directory
                .EnumerateFiles(rootFolder, "*.xlsx", SearchOption.AllDirectories)
                // Skip Excel temp files (~$)
                .Where(p => !Path.GetFileName(p)
                    .StartsWith("~$", StringComparison.OrdinalIgnoreCase))

                // ✅ HARD BLOCK: anything inside Archive
                .Where(p =>
                {
                    string fullPath = Path.GetFullPath(p);
                    return !fullPath.StartsWith(
                        archiveRoot,
                        StringComparison.OrdinalIgnoreCase);
                })
                .ToList();
        }


        // ===================== Mapping via stored procedure =====================
        private struct TableMapping
        {
            public bool Found;          // True only if mapping exists (and table validated)
            public string Schema;        // e.g., dbo
            public string Table;         // e.g., Deposit
            public string FullName;      // e.g., [dbo].[Deposit]
        }

        private static TableMapping GetMappedTableForSheet(string conn, string sheetName)
        {
            if (string.IsNullOrWhiteSpace(sheetName))
                return new TableMapping { Found = false };

            // Call dbo.usp_GetExcelTabMapping and read first row
            string combined = null; // expected as "schema.table"
            using (var con = new SqlConnection(conn))
            using (var cmd = new SqlCommand("dbo.usp_GetExcelTabMapping", con))
            {
                cmd.CommandType = CommandType.StoredProcedure;
                cmd.Parameters.AddWithValue("@ExcelTabName", (object)sheetName ?? DBNull.Value);
                // The SP default @IsActive=1 will filter to active mappings

                con.Open();
                using (var r = cmd.ExecuteReader())
                {
                    if (r.Read())
                    {
                        // Look for column named 'SqlTableName' (schema.table)
                        int ord = GetOrdinalSafe(r, "SqlTableName");
                        if (ord >= 0 && !r.IsDBNull(ord))
                            combined = r.GetString(ord);
                    }
                }
            }

            if (string.IsNullOrWhiteSpace(combined))
                return new TableMapping { Found = false };

            // Parse "schema.table"
            string schema = null, table = null;
            var parts = combined.Split(new[] { '.' }, 2);
            if (parts.Length == 2)
            {
                schema = parts[0]?.Trim(' ', '[', ']');
                table = parts[1]?.Trim(' ', '[', ']');
            }

            if (string.IsNullOrWhiteSpace(schema) || string.IsNullOrWhiteSpace(table))
                return new TableMapping { Found = false };

            // Optional: Validate that the table actually exists; if not, skip.
            bool exists = false;
            using (var con = new SqlConnection(conn))
            using (var cmd = new SqlCommand(@"SELECT CASE WHEN EXISTS (
                        SELECT 1 FROM sys.tables t
                        INNER JOIN sys.schemas s ON s.schema_id = t.schema_id
                        WHERE s.name = @schema AND t.name = @table
                    ) THEN 1 ELSE 0 END", con))
            {
                cmd.Parameters.AddWithValue("@schema", schema);
                cmd.Parameters.AddWithValue("@table", table);
                con.Open();
                exists = Convert.ToInt32(cmd.ExecuteScalar()) == 1;
            }

            if (!exists)
                return new TableMapping { Found = false };

            return new TableMapping
            {
                Found = true,
                Schema = schema,
                Table = table,
                FullName = $"[{schema}].[{table}]"
            };
        }

        private static int GetOrdinalSafe(IDataRecord r, string name)
        {
            for (int i = 0; i < r.FieldCount; i++)
            {
                if (string.Equals(r.GetName(i), name, StringComparison.OrdinalIgnoreCase))
                    return i;
            }
            return -1;
        }

        // ===================== BatchId helper =====================
        private static long GetNextBatchId(string conn)
        {
            using (var con = new SqlConnection(conn))
            using (var cmd = new SqlCommand("SELECT ISNULL(MAX(BatchID), 0) + 1 FROM dbo.Excel_Job_Tracker;", con))
            {
                con.Open();
                object val = cmd.ExecuteScalar();
                return Convert.ToInt64(val);
            }
        }

        // ===================== Job Tracker insert =====================
        private static void InsertJobTrackerLog(string conn, string fileName, string fullPath, DateTime lastModified, string sheetName, int inserted, int deleted, string error, long batchId)
        {
            using (var con = new SqlConnection(conn))
            using (var cmd = new SqlCommand(@"INSERT INTO dbo.Excel_Job_Tracker
                    (FileName, FullPath, LastModified, ProcessedAt, SheetName, InsertedRows, DeletedRows, ErrorMessages, BatchID, InsertedDateTime)
                    VALUES (@FileName, @FullPath, @LastModified, SYSUTCDATETIME(), @SheetName, @InsertedRows, @DeletedRows, @ErrorMessages, @BatchID, GETDATE());", con))
            {
                cmd.Parameters.AddWithValue("@FileName", (object)fileName ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@FullPath", (object)fullPath ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@LastModified", lastModified);
                cmd.Parameters.AddWithValue("@SheetName", (object)sheetName ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@InsertedRows", inserted);
                cmd.Parameters.AddWithValue("@DeletedRows", deleted);
                cmd.Parameters.AddWithValue("@ErrorMessages", (object)error ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@BatchID", batchId);

                con.Open();
                cmd.ExecuteNonQuery();
            }
        }

        // ===================== Read Excel Sheet =====================
        static DataTable ReadSheet(IExcelDataReader reader)
        {
            var dataSet = reader.AsDataSet(new ExcelDataSetConfiguration()
            {
                ConfigureDataTable = _ => new ExcelDataTableConfiguration
                {
                    UseHeaderRow = true
                }
            });

            DataTable table = dataSet.Tables[0];

            // ✅ Ensure Rate stays numeric (DOUBLE)
            if (table.Columns.Contains("Rate"))
            {
                foreach (DataRow row in table.Rows)
                {
                    if (row["Rate"] == DBNull.Value)
                        continue;

                    // Handle Excel percentage values safely
                    if (double.TryParse(row["Rate"].ToString(), out double rate))
                    {
                        // If Excel provided 7.75%, ExcelDataReader may read as 0.0775
                        // ✅ Store numeric value ONLY
                        row["Rate"] = rate < 1 ? rate * 100 : rate;
                    }
                    else
                    {
                        throw new ApplicationException($"Invalid Rate value: {row["Rate"]}");
                    }
                }
            }

            return table;
        }

        // ===================== Column Reorder =====================
        static void ReorderColumnsToMatchDbTable(string conn, string sheetOrTableName, DataTable data)
        {
            string target = QuoteObjectNameWithSchema(sheetOrTableName);

            using (var con = new SqlConnection(conn))
            using (var cmd = new SqlCommand(@"
        SELECT c.name
        FROM sys.columns c
        JOIN sys.tables t ON t.object_id = c.object_id
        JOIN sys.schemas s ON s.schema_id = t.schema_id
        WHERE s.name = PARSENAME(@table, 2)
          AND t.name = PARSENAME(@table, 1)
          AND c.is_identity = 0
        ORDER BY c.column_id;", con))
            {
                cmd.Parameters.AddWithValue("@table", target.Replace("[", "").Replace("]", ""));
                con.Open();

                var reordered = new DataTable();
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        string colName = reader.GetString(0);

                        if (!data.Columns.Contains(colName))
                            throw new ApplicationException($"Excel missing column '{colName}' for {target}.");

                        reordered.Columns.Add(colName, typeof(object));
                    }
                }

                foreach (DataRow r in data.Rows)
                {
                    var nr = reordered.NewRow();
                    foreach (DataColumn c in reordered.Columns)
                        nr[c.ColumnName] = r[c.ColumnName];
                    reordered.Rows.Add(nr);
                }

                data.Clear();
                data.Columns.Clear();
                foreach (DataColumn c in reordered.Columns)
                    data.Columns.Add(c.ColumnName, typeof(object));
                foreach (DataRow r in reordered.Rows)
                    data.ImportRow(r);
            }
        }



        // ===================== ReplaceAll (Delete+BulkInsert) =====================
        static (int deleted, int inserted) ReplaceAll(string conn, string sheetOrTableName, DataTable toInsert)
        {
            string target = QuoteObjectNameWithSchema(sheetOrTableName);

            using (var con = new SqlConnection(conn))
            {
                con.Open();
                using (var tran = con.BeginTransaction())
                {
                    int deleted = 0, inserted = 0;

                    try
                    {
                        using (var d = new SqlCommand($"DELETE FROM {target};", con, tran))
                            deleted = d.ExecuteNonQuery();

                        using (var bulk = new SqlBulkCopy(con, SqlBulkCopyOptions.KeepNulls, tran))
                        {
                            bulk.DestinationTableName = target;
                            bulk.BulkCopyTimeout = 300;

                            // ✅ NAME‑BASED MAPPING (THIS FIXES YOUR ISSUE)
                            foreach (DataColumn col in toInsert.Columns)
                            {
                                bulk.ColumnMappings.Add(col.ColumnName, col.ColumnName);
                            }

                            bulk.WriteToServer(toInsert);
                            inserted = toInsert.Rows.Count;
                        }

                        tran.Commit();
                        return (deleted, inserted);
                    }
                    catch
                    {
                        tran.Rollback();
                        throw;
                    }
                }
            }
        }


        // ===================== Helpers =====================
        static string QuoteObjectNameWithSchema(string name)
        {
            if (string.IsNullOrWhiteSpace(name))
                throw new ArgumentException("Invalid table name.");
            int idx = name.IndexOf('.');
            string schema = idx >= 0 ? name.Substring(0, idx).Trim(' ', '[', ']') : "dbo";
            string table = idx >= 0 ? name.Substring(idx + 1).Trim(' ', '[', ']') : name.Trim(' ', '[', ']');
            if (string.IsNullOrWhiteSpace(schema) || string.IsNullOrWhiteSpace(table))
                throw new ArgumentException("Invalid schema or table in name: " + name);
            return $"[{schema}].[{table}]";
        }

        // ===================== EMAIL: HTML TABLE GENERATOR =====================
        public static string GenerateHtmlTableFromDataTable(DataTable dt)
        {
            if (dt == null || dt.Rows.Count == 0)
            {
                return "<p style='font-family: Arial, sans-serif;'>No records found for this batch.</p>";
            }

            StringBuilder html = new StringBuilder();

            // 1. Start the HTML Table with Inline CSS
            html.Append("<table style='border-collapse: collapse; width: 100%; font-family: Arial, sans-serif; font-size: 13px;'>");

            // 2. Generate Table Headers
            html.Append("<thead>");
            html.Append("<tr style='background-color: #2b579a; color: white; text-align: left;'>"); // Dark blue header
            foreach (DataColumn column in dt.Columns)
            {
                html.Append($"<th style='padding: 10px; border: 1px solid #dddddd;'>{column.ColumnName}</th>");
            }
            html.Append("</tr>");
            html.Append("</thead>");

            // 3. Generate Data Rows
            html.Append("<tbody>");
            foreach (DataRow row in dt.Rows)
            {
                html.Append("<tr>");
                foreach (DataColumn column in dt.Columns)
                {
                    string cellValue = row[column] != DBNull.Value ? row[column].ToString() : "";

                    // Base style for all cells
                    string tdStyle = "padding: 8px; border: 1px solid #dddddd;";

                    // Highlight the Status Column specifically
                    if (column.ColumnName == "Status")
                    {
                        if (cellValue != null && cellValue.IndexOf("Failed", StringComparison.OrdinalIgnoreCase) >= 0)
                            tdStyle += " color: #d9534f; font-weight: bold;"; // Red
                        else if (cellValue != null && cellValue.IndexOf("Success", StringComparison.OrdinalIgnoreCase) >= 0)
                            tdStyle += " color: #5cb85c; font-weight: bold;"; // Green
                    }

                    html.Append($"<td style='{tdStyle}'>{cellValue}</td>");
                }
                html.Append("</tr>");
            }
            html.Append("</tbody>");
            html.Append("</table>");

            return html.ToString();
        }

        // ===================== EMAIL: SEND BATCH STATUS =====================
        public static void SendBatchStatusEmail(string connectionString, long batchId)
        {
            DataTable dtStatus = new DataTable();

            // 1. Execute your Stored Procedure
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                using (SqlCommand cmd = new SqlCommand("dbo.usp_GetBatchStatusForEmail", conn))
                {
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.Parameters.AddWithValue("@BatchID", batchId);

                    SqlDataAdapter da = new SqlDataAdapter(cmd);
                    da.Fill(dtStatus);
                }
            }

            // 2. Convert Data to HTML
            string tableHtml = GenerateHtmlTableFromDataTable(dtStatus);

            // 3. Build your final Email Body
            string emailBody =
                $"<h2 style='font-family: Arial, sans-serif; color: #333;'>Excel Data Load Report - Batch #{batchId}</h2>" +
                "<p style='font-family: Arial, sans-serif;'>Please review the status of the recently processed Excel files below:</p>" +
                "<br/>" +
                tableHtml +
                "<br/>" +
                "<p style='font-family: Arial, sans-serif; font-size: 12px; color: gray;'>This is an automated message. Please do not reply.</p>";

            // 4. Send the Email (from app.config settings)
            string subject = $"Data Load Status: Batch {batchId}";
            SendMail(subject, emailBody, isBodyHtml: true);
        }

        // ===================== EMAIL: GENERIC SENDER USING APP.CONFIG =====================
        public static void SendMail(string subject, string body, bool isBodyHtml)
        {
            // Settings
            string fromEmail = ConfigurationManager.AppSettings["Mail.FromEmail"];
            string fromName = ConfigurationManager.AppSettings["Mail.FromName"] ?? "Data Loader";
            string toList = ConfigurationManager.AppSettings["Mail.To"] ?? string.Empty;
            string ccList = ConfigurationManager.AppSettings["Mail.Cc"] ?? string.Empty;
            string bccList = ConfigurationManager.AppSettings["Mail.Bcc"] ?? string.Empty;

            string host = ConfigurationManager.AppSettings["Mail.SmtpHost"];
            int port = 25;
            int.TryParse(ConfigurationManager.AppSettings["Mail.SmtpPort"], out port);
            bool enableSsl = string.Equals(ConfigurationManager.AppSettings["Mail.EnableSsl"], "true", StringComparison.OrdinalIgnoreCase);
            string user = ConfigurationManager.AppSettings["Mail.Username"];
            string password = ConfigurationManager.AppSettings["Mail.Password"];

            if (string.IsNullOrWhiteSpace(fromEmail))
                throw new ApplicationException("Mail.FromEmail is not configured.");
            if (string.IsNullOrWhiteSpace(host))
                throw new ApplicationException("Mail.SmtpHost is not configured.");
            if (string.IsNullOrWhiteSpace(toList))
                throw new ApplicationException("Mail.To is not configured.");

            using (var msg = new MailMessage())
            {
                msg.From = new MailAddress(fromEmail, fromName);

                foreach (var to in toList.Split(new[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries))
                    msg.To.Add(to.Trim());
                foreach (var cc in ccList.Split(new[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries))
                    msg.CC.Add(cc.Trim());
                foreach (var bcc in bccList.Split(new[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries))
                    msg.Bcc.Add(bcc.Trim());

                msg.Subject = subject;
                msg.Body = body;
                msg.IsBodyHtml = isBodyHtml;

                using (var client = new SmtpClient(host, port))
                {
                    client.EnableSsl = enableSsl;
                    if (!string.IsNullOrWhiteSpace(user))
                    {
                        client.Credentials = new NetworkCredential(user, password ?? string.Empty);
                    }
                    else
                    {
                        client.UseDefaultCredentials = true; // Use machine/AD credentials if configured
                    }

                    client.Send(msg);
                }
            }
        }
    }

    // ===================== Simple File Logger =====================
    internal static class Logger
    {
        public static void Log(string logFilePath, long batchId, string message)
        {
            try
            {
                string line = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff}] [Batch:{batchId}] {message}";
                File.AppendAllText(logFilePath, line + Environment.NewLine);
            }
            catch { /* Swallow logging errors to not break the job */ }
        }
    }
}
