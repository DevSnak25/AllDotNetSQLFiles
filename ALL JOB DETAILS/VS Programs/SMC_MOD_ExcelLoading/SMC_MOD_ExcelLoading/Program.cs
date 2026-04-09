using ExcelDataReader;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Mail;
using System.Text;

namespace SMC_MOD_ExcelLoading
{
    class Program
    {
        static void Main(string[] args)
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

            string folderPath = ConfigurationManager.AppSettings["FolderPath"] ?? Directory.GetCurrentDirectory();
            string connectionString = ConfigurationManager.ConnectionStrings["MainDB"]?.ConnectionString;
            string logFilePath = ConfigurationManager.AppSettings["LogFilePath"] ?? @"C:\ExcelReadingLogs.txt";
            string archiveFolderName = ConfigurationManager.AppSettings["ArchiveFolderName"] ?? "Archive";
            bool sendEmail = string.Equals(ConfigurationManager.AppSettings["SendEmailOnCompletion"], "true", StringComparison.OrdinalIgnoreCase);

            if (string.IsNullOrWhiteSpace(connectionString))
                return;

            long batchId = GetNextBatchId(connectionString);
            Logger.Log(logFilePath, batchId, "Job started.");

         


            var excelFiles = GetExcelFilesExcludingArchive(
                folderPath,
                archiveFolderName
            );


            foreach (var path in excelFiles)
            {
                try
                {
                    using (var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        while (true)
                        {
                            string sheetName = reader.Name;
                            var mapping = GetMappedTableForSheet(connectionString, sheetName);

                            if (mapping.Found && IsSMC_MOD_DATA(mapping.Schema, mapping.Table))
                            {
                                DataTable table = ReadSheet(reader);

                                if (table.Rows.Count > 0)
                                {
                                    int deleted = DeleteByDistinctFYAndDataType(
                                        connectionString,
                                        mapping.FullName,
                                        table
                                    );

                                    CoerceDataTypesToSqlSchema(connectionString, mapping.FullName, table);

                                    using (var con = new SqlConnection(connectionString))
                                    {
                                        con.Open();
                                        using (var bulk = new SqlBulkCopy(con, SqlBulkCopyOptions.KeepNulls,null))
                                        {
                                            bulk.DestinationTableName = mapping.FullName;
                                            bulk.BulkCopyTimeout = 300;

                                            foreach (DataColumn col in table.Columns)
                                                bulk.ColumnMappings.Add(col.ColumnName, col.ColumnName);

                                            bulk.WriteToServer(table);
                                        }
                                    }

                                    Logger.Log(logFilePath, batchId,
                                        $"Sheet {sheetName}: Deleted={deleted}, Inserted={table.Rows.Count}");

                                    InsertJobTrackerLog(
                                        connectionString,
                                        Path.GetFileName(path),
                                        path,
                                        File.GetLastWriteTime(path),
                                        sheetName,
                                        table.Rows.Count,
                                        deleted,
                                        null,
                                        batchId
                                    );
                                }
                            }

                            if (!reader.NextResult())
                                break;
                        }
                    }
                }
                catch (Exception ex)
                {
                    Logger.Log(logFilePath, batchId, "ERROR: " + ex);
                }
                finally
                {
                    try
                    {
                        string archiveDir = Path.Combine(Path.GetDirectoryName(path), archiveFolderName);
                        Directory.CreateDirectory(archiveDir);

                        string dest = Path.Combine(
                            archiveDir,
                            Path.GetFileNameWithoutExtension(path) + "_" +
                            DateTime.Now.ToString("yyyyMMdd_HHmmssfff") +
                            Path.GetExtension(path));

                        File.Move(path, dest);
                    }
                    catch { }
                }
            }

            Logger.Log(logFilePath, batchId, "Job completed.");

            if (sendEmail)
            {
                try { SendBatchStatusEmail(connectionString, batchId); }
                catch { }
            }
        }

        private static List<string> GetExcelFilesExcludingArchive(
    string rootFolder,
    string archiveFolderName)
        {
            if (string.IsNullOrWhiteSpace(rootFolder))
                throw new ArgumentException("FolderPath is invalid.");

            string archiveRoot =
                Path.GetFullPath(Path.Combine(rootFolder, archiveFolderName))
                + Path.DirectorySeparatorChar;

            return Directory
                .EnumerateFiles(rootFolder, "*.xlsx", SearchOption.AllDirectories)

                // Skip Excel temp files (~$)
                .Where(f => !Path.GetFileName(f)
                    .StartsWith("~$", StringComparison.OrdinalIgnoreCase))

                // ❌ DO NOT READ FROM ARCHIVE
                .Where(f =>
                {
                    string fullPath = Path.GetFullPath(f);
                    return !fullPath.StartsWith(
                        archiveRoot,
                        StringComparison.OrdinalIgnoreCase);
                })
                .ToList();
        }

        // ===================== READ EXCEL =====================
        static DataTable ReadSheet(IExcelDataReader reader)
        {
            DataTable table = new DataTable();
            bool header = true;

            while (reader.Read())
            {
                if (header)
                {
                    for (int i = 0; i < reader.FieldCount; i++)
                    {
                        string name = reader.GetValue(i)?.ToString()?.Trim();
                        if (string.IsNullOrWhiteSpace(name))
                            name = $"Column{i + 1}";

                        table.Columns.Add(name);
                    }
                    header = false;
                }
                else
                {
                    object[] values = new object[reader.FieldCount];
                    bool allNull = true;

                    for (int i = 0; i < reader.FieldCount; i++)
                    {
                        var v = reader.GetValue(i);
                        values[i] = v ?? DBNull.Value;
                        if (v != null && !string.IsNullOrWhiteSpace(v.ToString()))
                            allNull = false;
                    }

                    if (!allNull)
                    {
                        var row = table.NewRow();
                        row.ItemArray = values;
                        table.Rows.Add(row);
                    }
                }
            }
            return table;
        }

        // ===================== DELETE FY + DATATYPE =====================
        static int DeleteByDistinctFYAndDataType(string conn, string tableName, DataTable data)
        {
            var pairs = data.AsEnumerable()
                .Where(r => r["FY"] != DBNull.Value && r["DataType"] != DBNull.Value)
                .Select(r => new
                {
                    FY = r["FY"].ToString(),
                    DataType = r["DataType"].ToString()
                })
                .Distinct()
                .ToList();

            if (!pairs.Any()) return 0;

            int deleted = 0;

            using (var con = new SqlConnection(conn))
            {
                con.Open();
                using (var tran = con.BeginTransaction())
                {
                    foreach (var p in pairs)
                    {
                        using (var cmd = new SqlCommand(
                            $"DELETE FROM {tableName} WHERE FY=@fy AND DataType=@dt", con, tran))
                        {
                            cmd.Parameters.AddWithValue("@fy", p.FY);
                            cmd.Parameters.AddWithValue("@dt", p.DataType);
                            deleted += cmd.ExecuteNonQuery();
                        }
                    }
                    tran.Commit();
                }
            }
            return deleted;
        }

        // ===================== DATA COERCION =====================
        static void CoerceDataTypesToSqlSchema(string conn, string tableName, DataTable data)
        {
            using (var con = new SqlConnection(conn))
            using (var cmd = new SqlCommand(@"
SELECT c.name
FROM sys.columns c
JOIN sys.tables t ON t.object_id=c.object_id
JOIN sys.schemas s ON s.schema_id=t.schema_id
WHERE s.name='dbo' AND t.name='SMC_MOD_DATA'
AND c.is_identity=0", con))
            {
                con.Open();
                using (var r = cmd.ExecuteReader())
                {
                    while (r.Read())
                    {
                        string col = r.GetString(0);
                        if (!data.Columns.Contains(col))
                            continue;

                        foreach (DataRow row in data.Rows)
                        {
                            if (row[col] == DBNull.Value)
                                continue;

                            if (decimal.TryParse(row[col].ToString(), out decimal d))
                                row[col] = d;
                        }
                    }
                }
            }
        }

        // ===================== HELPERS =====================
        private struct TableMapping
        {
            public bool Found;
            public string Schema;
            public string Table;
            public string FullName;
        }

        private static TableMapping GetMappedTableForSheet(string conn, string sheetName)
        {
            using (var con = new SqlConnection(conn))
            using (var cmd = new SqlCommand("dbo.usp_GetExcelTabMapping", con))
            {
                cmd.CommandType = CommandType.StoredProcedure;
                cmd.Parameters.AddWithValue("@ExcelTabName", sheetName);
                con.Open();

                using (var r = cmd.ExecuteReader())
                {
                    if (!r.Read()) return new TableMapping { Found = false };

                    var p = r["SqlTableName"].ToString().Split('.');
                    return new TableMapping
                    {
                        Found = true,
                        Schema = p[0],
                        Table = p[1],
                        FullName = $"[{p[0]}].[{p[1]}]"
                    };
                }
            }
        }

        private static bool IsSMC_MOD_DATA(string schema, string table)
            => schema.Equals("dbo", StringComparison.OrdinalIgnoreCase)
            && table.Replace(" ", "").Equals("SMC_MOD_DATA", StringComparison.OrdinalIgnoreCase);

        private static long GetNextBatchId(string conn)
        {
            using (var con = new SqlConnection(conn))
            using (var cmd = new SqlCommand("SELECT ISNULL(MAX(BatchID),0)+1 FROM dbo.Excel_Job_Tracker", con))
            {
                con.Open();
                return Convert.ToInt64(cmd.ExecuteScalar());
            }
        }

        private static void InsertJobTrackerLog(
            string conn, string fileName, string fullPath,
            DateTime lastModified, string sheetName,
            int inserted, int deleted, string error, long batchId)
        {
            using (var con = new SqlConnection(conn))
            using (var cmd = new SqlCommand(@"
INSERT INTO dbo.Excel_Job_Tracker
(FileName, FullPath, LastModified, ProcessedAt, SheetName,
 InsertedRows, DeletedRows, ErrorMessages, BatchID, InsertedDateTime)
VALUES
(@File,@Path,@Mod,SYSUTCDATETIME(),@Sheet,@Ins,@Del,@Err,@Batch,GETDATE())", con))
            {
                cmd.Parameters.AddWithValue("@File", fileName);
                cmd.Parameters.AddWithValue("@Path", fullPath);
                cmd.Parameters.AddWithValue("@Mod", lastModified);
                cmd.Parameters.AddWithValue("@Sheet", sheetName);
                cmd.Parameters.AddWithValue("@Ins", inserted);
                cmd.Parameters.AddWithValue("@Del", deleted);
                cmd.Parameters.AddWithValue("@Err", error ?? (object)DBNull.Value);
                cmd.Parameters.AddWithValue("@Batch", batchId);
                con.Open();
                cmd.ExecuteNonQuery();
            }
        }

        internal static class Logger
        {
            public static void Log(string path, long batchId, string msg)
            {
                try
                {
                    File.AppendAllText(path,
                        $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] [Batch:{batchId}] {msg}{Environment.NewLine}");
                }
                catch { }
            }
        }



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

            // 3. Build your final Email Body (as per provided template) 
            string emailBody = $@" 
                <h2 style='font-family: Arial, sans-serif; color: #333;'>Excel Data Load Report - Batch #{batchId}</h2> 
                <p style='font-family: Arial, sans-serif;'>Please review the status of the recently processed Excel files below:</p> 
                <br/> 
                {tableHtml} 
                <br/> 
                <p style='font-family: Arial, sans-serif; font-size: 12px; color: gray;'>This is an automated message. Please do not reply.</p>";

            // 4. Send the Email using app.config settings 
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

                    // Highlight the Status Column specifically (case-sensitive Contains as given) 
                    if (column.ColumnName == "Status")
                    {
                        if (!string.IsNullOrEmpty(cellValue) && cellValue.Contains("Failed"))
                            tdStyle += " color: #d9534f; font-weight: bold;"; // Red 
                        else if (!string.IsNullOrEmpty(cellValue) && cellValue.Contains("Success"))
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

       

        
    }
}





