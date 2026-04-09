// File: Program.cs

using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Linq;
using System.Text; // for UTF8Encoding and StringBuilder
using System.Net;
using System.Net.Mail;
using ExcelDataReader;

namespace ExcelReadingProject
{
    /// <summary>
    /// Strongly-typed per-sheet processing result.
    /// Captures sheet name and row counts for deletion/insertion operations.
    /// </summary>
    internal sealed class SheetProcessResult
    {
        public string SheetName { get; set; }
        public int DeletedRows { get; set; }
        public int InsertedRows { get; set; }
        public string ErrorMessage { get; set; }
    }

    internal static class EffectiveConfig
    {
        public static string FolderPath { get; private set; }
        public static string ConnectionString { get; private set; }
        public static string FyToReload { get; private set; }
        public static bool FilterByFY { get; private set; }
        public static bool ReprocessAllFiles { get; private set; }

        // Existing flags for the 4 logics
        public static string LoadMode { get; private set; } // DeleteInsert | InsertOnly
        public static bool UseSecondRowFY { get; private set; }
        public static bool UseSecondRowDataType { get; private set; }
        public static bool SecondRowIsMetadata { get; private set; }
        public static bool SkipUnknownOrEmptySheets { get; private set; }

        // Archive + Email settings
        public static string ArchiveFolderName { get; private set; }
        public static bool EmailEnabled { get; private set; }
        public static string EmailSubjectPrefix { get; private set; }
        public static string FromEmail { get; private set; }
        public static string ToEmail { get; private set; }
        public static string SmtpHost { get; private set; }
        public static int SmtpPort { get; private set; }
        public static bool SmtpEnableSsl { get; private set; }
        public static string SmtpUser { get; private set; }
        public static string SmtpPassword { get; private set; }

        private static readonly Dictionary<string, string> _argsMap =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        public static void Initialize(string[] args)
        {
            // Parse args into a simple map: --key=value or --key value
            for (int i = 0; i < args.Length; i++)
            {
                var token = args[i];
                if (!token.StartsWith("--")) continue;

                string key, val;

                int eq = token.IndexOf('=');
                if (eq > 2)
                {
                    key = token.Substring(2, eq - 2);
                    val = token.Substring(eq + 1).Trim('"');
                }
                else
                {
                    key = token.Substring(2);
                    // Peek next as value if present and not another switch
                    if (i + 1 < args.Length && !args[i + 1].StartsWith("--"))
                    {
                        val = args[++i].Trim('"');
                    }
                    else
                    {
                        val = "true"; // treat as boolean flag
                    }
                }
                _argsMap[key] = val;
            }

            FolderPath = Choose(
                env: "FOLDER_PATH",
                arg: "folder",
                app: "FolderPath",
                fallback: Directory.GetCurrentDirectory());

            ConnectionString = ChooseConnString();

            FyToReload = Choose(
                env: "FY_TO_RELOAD",
                arg: "fy",
                app: "FyToReload",
                fallback: null);

            // Keep original behavior: default true
            FilterByFY = ChooseBool(
                env: "FILTER_BY_FY",
                arg: "filterByFy",
                app: "FilterByFY",
                fallback: true);

            ReprocessAllFiles = ChooseBool(
                env: "REPROCESS_ALL_FILES",
                arg: "reprocessAll",
                app: "ReprocessAllFiles",
                fallback: false);

            // Existing flags
            LoadMode = Choose("LOAD_MODE", "loadMode", "LoadMode", "DeleteInsert");
            UseSecondRowFY = ChooseBool("USE_SECOND_ROW_FY", "useSecondRowFy", "UseSecondRowFY", true);
            UseSecondRowDataType = ChooseBool("USE_SECOND_ROW_DATATYPE", "useSecondRowDataType", "UseSecondRowDataType", true);
            SecondRowIsMetadata = ChooseBool("SECOND_ROW_IS_METADATA", "secondRowIsMetadata", "SecondRowIsMetadata", true);
            SkipUnknownOrEmptySheets = ChooseBool("SKIP_UNKNOWN_OR_EMPTY_SHEETS", "skipUnknownOrEmptySheets", "SkipUnknownOrEmptySheets", true);

            // Archive + Email picks
            ArchiveFolderName = Choose("ARCHIVE_FOLDER_NAME", "archiveFolder", "ArchiveFolderName", "Archive");
            EmailEnabled = ChooseBool("EMAIL_ENABLED", "emailEnabled", "EmailEnabled", true);
            EmailSubjectPrefix = Choose("EMAIL_SUBJECT_PREFIX", "emailSubjectPrefix", "EmailSubjectPrefix", "[Excel Loader]");
            FromEmail = Choose("FROM_EMAIL", "fromEmail", "FromEmail", null);
            ToEmail = Choose("TO_EMAIL", "toEmail", "ToEmail", null);
            SmtpHost = Choose("SMTP_HOST", "smtpHost", "SmtpHost", null);
            SmtpPort = int.TryParse(Choose("SMTP_PORT", "smtpPort", "SmtpPort", "587"), out var p) ? p : 587;
            SmtpEnableSsl = ChooseBool("SMTP_ENABLE_SSL", "smtpEnableSsl", "SmtpEnableSsl", true);
            SmtpUser = Choose("SMTP_USER", "smtpUser", "SmtpUser", null);
            SmtpPassword = Choose("SMTP_PASSWORD", "smtpPassword", "SmtpPassword", null);
        }

        public static void Print()
        {
            Console.WriteLine("==== Effective Configuration ====");
            Console.WriteLine($"FolderPath                : {FolderPath}");
            Console.WriteLine($"FilterByFY                : {FilterByFY}");
            Console.WriteLine($"FyToReload                : {(string.IsNullOrWhiteSpace(FyToReload) ? "<not set>" : FyToReload)}");
            Console.WriteLine($"ReprocessAllFiles         : {ReprocessAllFiles}");
            Console.WriteLine($"LoadMode                  : {LoadMode}");
            Console.WriteLine($"UseSecondRowFY            : {UseSecondRowFY}");
            Console.WriteLine($"UseSecondRowDataType      : {UseSecondRowDataType}");
            Console.WriteLine($"SecondRowIsMetadata       : {SecondRowIsMetadata}");
            Console.WriteLine($"SkipUnknownOrEmptySheets  : {SkipUnknownOrEmptySheets}");
            Console.WriteLine($"ConnectionString          : {(string.IsNullOrWhiteSpace(ConnectionString) ? "<not set>" : "<loaded>")}");
            Console.WriteLine($"ArchiveFolderName         : {ArchiveFolderName}");
            Console.WriteLine($"EmailEnabled              : {EmailEnabled}");
            Console.WriteLine($"EmailSubjectPrefix        : {EmailSubjectPrefix}");
            Console.WriteLine($"FromEmail                 : {FromEmail}");
            Console.WriteLine($"ToEmail                   : {ToEmail}");
            Console.WriteLine($"SmtpHost                  : {SmtpHost}");
            Console.WriteLine($"SmtpPort                  : {SmtpPort}");
            Console.WriteLine($"SmtpEnableSsl             : {SmtpEnableSsl}");
            Console.WriteLine("=================================");
        }

        private static string Choose(string env, string arg, string app, string fallback)
        {
            if (_argsMap.TryGetValue(arg, out var v) && !string.IsNullOrWhiteSpace(v)) return v;
            var ev = Environment.GetEnvironmentVariable(env);
            if (!string.IsNullOrWhiteSpace(ev)) return ev;
            var av = ConfigurationManager.AppSettings[app];
            if (!string.IsNullOrWhiteSpace(av)) return av;
            return fallback;
        }

        private static bool ChooseBool(string env, string arg, string app, bool fallback)
        {
            if (_argsMap.TryGetValue(arg, out var v) && bool.TryParse(v, out var bArg)) return bArg;
            var ev = Environment.GetEnvironmentVariable(env);
            if (bool.TryParse(ev, out var bEnv)) return bEnv;
            var av = ConfigurationManager.AppSettings[app];
            if (bool.TryParse(av, out var bApp)) return bApp;
            return fallback;
        }

        private static string ChooseConnString()
        {
            if (_argsMap.TryGetValue("conn", out var v) && !string.IsNullOrWhiteSpace(v)) return v;
            var ev = Environment.GetEnvironmentVariable("CONNECTION_STRING");
            if (!string.IsNullOrWhiteSpace(ev)) return ev;
            var cs = ConfigurationManager.ConnectionStrings["MainDb"];
            return cs?.ConnectionString;
        }
    }

    // Existing: SQL metadata cache (used for safe column mapping & optional skipping)
    internal static class SqlMetadataCache
    {
        private static bool _loaded;
        private static readonly object _sync = new object();
        private static HashSet<string> _tables; // supports "schema.table" and "table"
        private static Dictionary<string, HashSet<string>> _colsByFull; // key: "schema.table"

        public static void EnsureLoaded()
        {
            if (_loaded) return;
            lock (_sync)
            {
                if (_loaded) return;

                _tables = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                _colsByFull = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);

                using (var con = new SqlConnection(EffectiveConfig.ConnectionString))
                using (var cmd = new SqlCommand(@"
                    SELECT t.TABLE_SCHEMA, t.TABLE_NAME, c.COLUMN_NAME
                    FROM INFORMATION_SCHEMA.TABLES t
                    JOIN INFORMATION_SCHEMA.COLUMNS c
                      ON c.TABLE_SCHEMA = t.TABLE_SCHEMA
                     AND c.TABLE_NAME  = t.TABLE_NAME
                    WHERE t.TABLE_TYPE='BASE TABLE';", con))
                {
                    con.Open();
                    using (var r = cmd.ExecuteReader())
                    {
                        while (r.Read())
                        {
                            string schema = r.GetString(0);
                            string table = r.GetString(1);
                            string col = r.GetString(2);

                            string full = $"{schema}.{table}";
                            _tables.Add(table);
                            _tables.Add(full);

                            if (!_colsByFull.TryGetValue(full, out var set))
                            {
                                set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                                _colsByFull[full] = set;
                            }
                            set.Add(col);
                        }
                    }
                }

                _loaded = true;
            }
        }

        public static bool TableExists(string name, out string fullName, out HashSet<string> sqlCols)
        {
            ParseSchemaAndTable(name, out string schema, out string table);
            string full = $"{schema}.{table}";

            EnsureLoaded();
            if (!_tables.Contains(full) && !(schema.Equals("dbo", StringComparison.OrdinalIgnoreCase) && _tables.Contains(table)))
            {
                sqlCols = null;
                fullName = full;
                return false;
            }

            string key = _colsByFull.ContainsKey(full) ? full : $"dbo.{table}";
            fullName = key;
            sqlCols = _colsByFull[key];
            return true;
        }

        public static void ParseSchemaAndTable(string name, out string schema, out string table)
        {
            int idx = name.IndexOf('.');
            if (idx >= 0)
            {
                schema = name.Substring(0, idx).Trim();
                table = name.Substring(idx + 1).Trim();
                if (string.IsNullOrWhiteSpace(schema)) schema = "dbo";
                if (string.IsNullOrWhiteSpace(table)) throw new ArgumentException("Invalid table in name: " + name);
            }
            else
            {
                schema = "dbo";
                table = name.Trim();
            }
        }
    }

    // Small, safe file logger
    internal static class FileLogger
    {
        private static readonly object _sync = new object();
        private static readonly string LogPath = @"C:\ExcelReadingLogs.txt";

        public static void LogInfo(int batchId, string message) =>
            Write("INFO", batchId, message);

        public static void LogError(int batchId, string message, Exception ex = null) =>
            Write("ERROR", batchId, message + (ex != null ? $"{Environment.NewLine}{ex}" : ""));

        private static void Write(string level, int batchId, string message)
        {
            try
            {
                var dir = Path.GetDirectoryName(LogPath);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                    Directory.CreateDirectory(dir);

                var line = $"{DateTime.UtcNow:yyyy-MM-dd HH:mm:ss.fff}Z | {level} | BatchID={batchId} | {message}";
                lock (_sync)
                {
                    using (var sw = new StreamWriter(LogPath, append: true, encoding: new UTF8Encoding(false)))
                    {
                        sw.WriteLine(line);
                    }
                }
            }
            catch
            {
                // Never break the job because of logging
            }
        }
    }

    class Program
    {
        // For top-level catch logging safety
        static int _lastBatchId;
        static int GetSafeBatchId() => _lastBatchId > 0 ? _lastBatchId : -1;

        static void Main(string[] args)
        {
            // For ExcelDataReader on some encodings (.xls), though .xlsx usually doesn’t need this.
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);

            int batchId = -1;

            try
            {
                EffectiveConfig.Initialize(args);
                EffectiveConfig.Print();

                if (string.IsNullOrWhiteSpace(EffectiveConfig.ConnectionString))
                {
                    Console.WriteLine("Connection string is required.");
                    FileLogger.LogError(-1, "Connection string is required.");
                    return;
                }

                // Load SQL metadata once
                SqlMetadataCache.EnsureLoaded();

                // Determine this run's BatchID
                batchId = GetNextBatchId();
                _lastBatchId = batchId;
                Console.WriteLine($"Current BatchID: {batchId}");
                FileLogger.LogInfo(batchId, $"Batch started. Root='{EffectiveConfig.FolderPath}' LoadMode='{EffectiveConfig.LoadMode}' FilterByFY={EffectiveConfig.FilterByFY} FY='{EffectiveConfig.FyToReload ?? "<null>"}' ReprocessAllFiles={EffectiveConfig.ReprocessAllFiles}");

                string folderPath = EffectiveConfig.FolderPath;

                if (!Directory.Exists(folderPath))
                {
                    Console.WriteLine($"Root path not found: {folderPath}");
                    FileLogger.LogError(batchId, $"Root path not found: {folderPath}");
                    return;
                }

                // Ensure Archive folder exists upfront
                EnsureArchiveFolder();

                // Summary counts for operator visibility

                string folderPath1 = ConfigurationManager.AppSettings["FolderPath"];
                string archiveFolderName = ConfigurationManager.AppSettings["ArchiveFolderName"];

                PrintFileCounts(folderPath1, archiveFolderName);

                PrintCountsPerFolder(folderPath);

                // 1) Find all Excel files recursively (skip temp lock files "~$") & EXCLUDE Archive
                var allFiles = Directory
                    .EnumerateFiles(folderPath, "*.xlsx", SearchOption.AllDirectories)
                    .Where(p => !Path.GetFileName(p).StartsWith("~$"))
                    .Where(p => !IsUnderArchive(p))
                    .Select(p => new FileInfo(p))
                    .ToList();

                // 2) Load tracker: last processed timestamp per file
                var processed = GetProcessedMap();

                // 3) Compute files to process
                var toProcess = EffectiveConfig.ReprocessAllFiles
                    ? allFiles.OrderBy(fi => fi.LastWriteTimeUtc).ToList()
                    : allFiles
                        .Where(fi =>
                            !processed.TryGetValue(fi.FullName, out var trackedUtc) ||
                            fi.LastWriteTimeUtc > trackedUtc.ToUniversalTime())
                        .OrderBy(fi => fi.LastWriteTimeUtc)
                        .ToList();

                if (toProcess.Count == 0)
                {
                    Console.WriteLine("No new or modified Excel files to process.");
                    FileLogger.LogInfo(batchId, "No new or modified Excel files to process.");

                    // Send the new Batch Status Email (table from SP)
                    SendBatchStatusEmail(batchId);

                    return;
                }

                // 4) Process each Excel file
                foreach (var file in toProcess)
                {
                    Console.WriteLine($"\nProcessing file: {file.FullName}");
                    FileLogger.LogInfo(batchId, $"Processing file: {file.FullName}");
                    ProcessExcelFile(file.FullName, file.LastWriteTimeUtc, batchId);

                    // After reading/processing the file, move to Archive with timestamp
                    MoveFileToArchiveSafe(file.FullName, batchId);

                    Console.WriteLine($"Completed file: {file.FullName}");
                    FileLogger.LogInfo(batchId, $"Completed file: {file.FullName}");
                }

                Console.WriteLine("Job completed successfully.");
                FileLogger.LogInfo(batchId, "Job completed successfully.");

                // Send the new Batch Status Email (table from SP)
                SendBatchStatusEmail(batchId);
            }
            catch (Exception ex)
            {
                Console.WriteLine("JOB FAILED: " + ex.Message);
                Console.WriteLine(ex.ToString());
                try { FileLogger.LogError(GetSafeBatchId(), "JOB FAILED", ex); } catch { }

                // Per requirement #1: remove success/fail job email notifications with logs -> no email here
            }
            // Console.ReadLine();
        }
        private static List<string> GetExcelFilesExcludingArchive(
    string rootFolder,
    string archiveFolderName)
        {
            string archiveRoot =
                Path.GetFullPath(Path.Combine(rootFolder, archiveFolderName))
                + Path.DirectorySeparatorChar;

            return Directory
                .EnumerateFiles(rootFolder, "*.xlsx", SearchOption.AllDirectories)
                .Where(f => !Path.GetFileName(f)
                    .StartsWith("~$", StringComparison.OrdinalIgnoreCase))
                .Where(f =>
                {
                    string fullPath = Path.GetFullPath(f);
                    return !fullPath.StartsWith(
                        archiveRoot,
                        StringComparison.OrdinalIgnoreCase);
                })
                .ToList();
        }
        /// <summary>
        /// Logic 3 - compute job BatchID = MAX(BatchID)+1 from Excel_Job_Tracker (returns 1 if column missing)
        /// </summary>
        static int GetNextBatchId()
        {
            using (var con = new SqlConnection(EffectiveConfig.ConnectionString))
            using (var cmd = new SqlCommand(@"
                IF COL_LENGTH('dbo.Excel_Job_Tracker', 'BatchID') IS NULL
                    SELECT 1;
                ELSE
                    SELECT ISNULL(MAX(BatchID), 0) + 1 FROM dbo.Excel_Job_Tracker;", con))
            {
                con.Open();
                var v = cmd.ExecuteScalar();
                return Convert.ToInt32(v);
            }
        }

        // Ensure a column exists, otherwise add it (string by default).
        static string EnsureColumn(DataTable dt, string wanted, Type type = null)
        {
            string col = ResolveColumnName(dt, wanted);
            if (col != null) return col;

            col = wanted.Trim();
            dt.Columns.Add(new DataColumn(col, type ?? typeof(string)));
            return col;
        }

        // Returns true if the row only has values in 'allowed' columns and is empty elsewhere
        static bool RowIsOnlyTheseColumnsFilled(DataRow r, IEnumerable<string> allowedCols)
        {
            var allow = new HashSet<string>(allowedCols ?? Enumerable.Empty<string>(), StringComparer.OrdinalIgnoreCase);
            bool hasAnyAllowedValue = false;

            foreach (DataColumn c in r.Table.Columns)
            {
                var v = r[c]?.ToString()?.Trim();
                bool hasValue = !string.IsNullOrWhiteSpace(v);

                if (allow.Contains(c.ColumnName))
                {
                    if (hasValue) hasAnyAllowedValue = true;
                    continue;
                }

                if (hasValue) return false; // some other column has value -> not metadata-only
            }
            return hasAnyAllowedValue;
        }

        static void ApplyDefaultToColumn(DataTable dt, string col, string defaultValue, bool overrideMissingOnly = true)
        {
            if (string.IsNullOrWhiteSpace(col) || string.IsNullOrWhiteSpace(defaultValue)) return;

            foreach (DataRow row in dt.Rows)
            {
                var v = row[col]?.ToString()?.Trim();
                if (overrideMissingOnly)
                {
                    if (string.IsNullOrWhiteSpace(v))
                        row[col] = defaultValue;
                }
                else
                {
                    row[col] = defaultValue;
                }
            }
        }

        /// <summary>
        /// Processes all sheets of an Excel file implementing your existing Logics (1,2,4) and writing BatchID (Logic 3)
        /// *** CHANGED ONLY where marked: resolve mapped SQL table via SP and skip when missing + file logging ***
        /// </summary>
        static void ProcessExcelFile(string excelPath, DateTime fileLastWriteUtc, int batchId)
        {
            using (var stream = File.Open(excelPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var reader = ExcelReaderFactory.CreateReader(stream))
            {
                do
                {
                    string sheetName = reader.Name;
                    DataTable sheet = ReadSheet(reader);

                    // Skip empty sheets (existing behavior)
                    if (EffectiveConfig.SkipUnknownOrEmptySheets && sheet.Rows.Count == 0)
                    {
                        Console.WriteLine($"[SKIP] Sheet '{sheetName}': empty.");
                        FileLogger.LogInfo(batchId, $"[SKIP] File='{excelPath}' Sheet='{sheetName}' | empty.");
                        continue;
                    }

                    // ========= NEW: resolve target SQL table via stored procedure =========
                    string mappedTable = null;
                    try
                    {
                        mappedTable = GetMappedTableForSheet(sheetName); // e.g., "dbo.MyTargetTable"
                    }
                    catch (Exception ex)
                    {
                        string err = $"Mapping lookup failed for sheet '{sheetName}': {ex.Message}";
                        Console.WriteLine(err);
                        FileLogger.LogError(batchId, $"File='{excelPath}' Sheet='{sheetName}' | {err}", ex);
                        SaveOrUpdateTracker(
                            fullPath: excelPath,
                            modifiedDateUtc: fileLastWriteUtc,
                            sheetName: sheetName,
                            insertedRows: 0,
                            deletedRows: 0,
                            errorMessages: ex.ToString(),
                            batchId: batchId);
                        continue;
                    }

                    if (string.IsNullOrWhiteSpace(mappedTable))
                    {
                        string err = $"No active mapping in dbo.usp_GetExcelTabMapping for Excel tab '{sheetName}'. Sheet skipped.";
                        Console.WriteLine($"[SKIP] {err}");
                        FileLogger.LogInfo(batchId, $"[SKIP] File='{excelPath}' Sheet='{sheetName}' | {err}");
                        SaveOrUpdateTracker(
                            fullPath: excelPath,
                            modifiedDateUtc: fileLastWriteUtc,
                            sheetName: sheetName,
                            insertedRows: 0,
                            deletedRows: 0,
                            errorMessages: err,
                            batchId: batchId);
                        continue;
                    }
                    // ======== END NEW ========

                    // Optional: also ensure the mapped table actually exists when that flag is enabled
                    if (EffectiveConfig.SkipUnknownOrEmptySheets)
                    {
                        if (!SqlMetadataCache.TableExists(mappedTable, out string _, out var _))
                        {
                            string err = $"Mapped SQL table '{mappedTable}' not found. Sheet '{sheetName}' skipped.";
                            Console.WriteLine($"[SKIP] {err}");
                            FileLogger.LogInfo(batchId, $"[SKIP] File='{excelPath}' Sheet='{sheetName}' | {err}");
                            SaveOrUpdateTracker(
                                fullPath: excelPath,
                                modifiedDateUtc: fileLastWriteUtc,
                                sheetName: sheetName,
                                insertedRows: 0,
                                deletedRows: 0,
                                errorMessages: err,
                                batchId: batchId);
                            continue;
                        }
                    }

                    // Ensure required columns exist in DataTable (existing)
                    string fyCol = ResolveColumnName(sheet, "FY") ?? EnsureColumn(sheet, "FY", typeof(string));
                    string dtCol = ResolveColumnName(sheet, "DataType") ?? EnsureColumn(sheet, "DataType", typeof(string));

                    // Read defaults from second row (first data row) (existing)
                    string fyDefault = null;
                    string dtDefault = null;
                    if (sheet.Rows.Count > 0)
                    {
                        var second = sheet.Rows[0];
                        if (EffectiveConfig.UseSecondRowFY)
                            fyDefault = second[fyCol]?.ToString()?.Trim();
                        if (EffectiveConfig.UseSecondRowDataType)
                            dtDefault = second[dtCol]?.ToString()?.Trim();

                        if (EffectiveConfig.SecondRowIsMetadata)
                        {
                            bool onlyMeta = RowIsOnlyTheseColumnsFilled(second, new[] { fyCol, dtCol });
                            if (onlyMeta)
                            {
                                sheet.Rows.RemoveAt(0);
                            }
                        }
                    }

                    // Fill missing FY/DataType with defaults (existing)
                    ApplyDefaultToColumn(sheet, fyCol, fyDefault, overrideMissingOnly: true);
                    ApplyDefaultToColumn(sheet, dtCol, dtDefault, overrideMissingOnly: true);

                    // Preserve your optional in-memory filtering (existing)
                    DataTable toInsert;
                    string fyForDeleteOrFilter = !string.IsNullOrWhiteSpace(fyDefault) ? fyDefault : EffectiveConfig.FyToReload;
                    if (EffectiveConfig.FilterByFY && !string.IsNullOrWhiteSpace(fyForDeleteOrFilter))
                        toInsert = FilterByFY(sheet, fyCol, fyForDeleteOrFilter);
                    else
                        toInsert = sheet;

                    try
                    {
                        SheetProcessResult result;

                        if (string.Equals(EffectiveConfig.LoadMode, "InsertOnly", StringComparison.OrdinalIgnoreCase))
                        {
                            // Logic 2: insert only (now into mapped table)
                            int inserted = BulkInsertOnly(mappedTable, toInsert);
                            result = new SheetProcessResult { SheetName = sheetName, DeletedRows = 0, InsertedRows = inserted };
                            Console.WriteLine($"[{sheetName} -> {mappedTable}] InsertOnly -> Inserted {inserted} row(s).");
                            FileLogger.LogInfo(batchId, $"SUCCESS InsertOnly | File='{excelPath}' Sheet='{sheetName}' -> Table='{mappedTable}' | Inserted={inserted}");
                        }
                        else
                        {
                            // Logic 1: delete then insert (using FY/DataType if available in SQL), into mapped table
                            result = DeleteByFYAndDataTypeAndBulkInsert(
                                sheetOrTableName: mappedTable,
                                fyCol: fyCol, fyValue: fyForDeleteOrFilter,
                                dtCol: dtCol, dtValue: dtDefault,
                                toInsert: toInsert);

                            Console.WriteLine($"[{sheetName} -> {mappedTable}] Deleted (FY='{fyForDeleteOrFilter ?? "<ALL>"}', DataType='{dtDefault ?? "<ALL>"}') -> {result.DeletedRows} row(s), Inserted -> {result.InsertedRows} row(s).");
                            FileLogger.LogInfo(batchId,
                                $"SUCCESS DeleteInsert | File='{excelPath}' Sheet='{sheetName}' -> Table='{mappedTable}' | Deleted={result.DeletedRows} Inserted={result.InsertedRows} FY='{fyForDeleteOrFilter ?? "<ALL>"}' DataType='{dtDefault ?? "<ALL>"}'");
                        }

                        SaveOrUpdateTracker(
                            fullPath: excelPath,
                            modifiedDateUtc: fileLastWriteUtc,
                            sheetName: sheetName,
                            insertedRows: result.InsertedRows,
                            deletedRows: result.DeletedRows,
                            errorMessages: null,
                            batchId: batchId);
                    }
                    catch (Exception ex)
                    {
                        string err = $"[{sheetName} -> {mappedTable}] Error: {ex.Message}";
                        Console.WriteLine(err);
                        FileLogger.LogError(batchId, $"File='{excelPath}' Sheet='{sheetName}' -> Table='{mappedTable ?? "<null>"}' | {err}", ex);

                        SaveOrUpdateTracker(
                            fullPath: excelPath,
                            modifiedDateUtc: fileLastWriteUtc,
                            sheetName: sheetName,
                            insertedRows: 0,
                            deletedRows: 0,
                            errorMessages: ex.ToString(),
                            batchId: batchId);
                    }

                } while (reader.NextResult());
            }
        }

        /// <summary>
        /// Calls dbo.usp_GetExcelTabMapping for the given Excel sheet/tab name.
        /// Returns "schema.table" (e.g., "dbo.MyTable") if found and IsActive=1; otherwise null.
        /// </summary>
        static string GetMappedTableForSheet(string excelTabName)
        {
            if (string.IsNullOrWhiteSpace(excelTabName))
                return null;

            string connectionString = EffectiveConfig.ConnectionString;
            if (string.IsNullOrWhiteSpace(connectionString))
                throw new ApplicationException("Connection string not configured. Provide it in App.config, env var, or --conn.");

            using (var con = new SqlConnection(connectionString))
            using (var cmd = new SqlCommand("dbo.usp_GetExcelTabMapping", con))
            {
                cmd.CommandType = CommandType.StoredProcedure;

                cmd.Parameters.Add("@ExcelTabName", SqlDbType.VarChar, 255).Value = excelTabName;
                cmd.Parameters.Add("@IsActive", SqlDbType.Bit).Value = true;

                con.Open();
                using (var r = cmd.ExecuteReader())
                {
                    if (!r.Read())
                        return null;

                    // SP: SELECT ExcelTabName, SqlSchemaName+'.'+SqlTableName AS SqlTableName
                    string schemaDotTable = r.GetString(1);
                    return schemaDotTable;
                }
            }
        }

        /// <summary>
        /// Reads the active sheet into a DataTable:
        /// - First non-empty row is header (duplicates made unique)
        /// - Skips completely-empty rows
        /// </summary>
        static DataTable ReadSheet(IExcelDataReader reader)
        {
            DataTable table = new DataTable();
            bool isHeader = true;

            while (reader.Read())
            {
                if (isHeader)
                {
                    for (int i = 0; i < reader.FieldCount; i++)
                    {
                        var name = reader.GetValue(i)?.ToString()?.Trim();
                        if (string.IsNullOrWhiteSpace(name)) name = $"Column{i + 1}";

                        string unique = name;
                        int n = 1;
                        while (table.Columns.Contains(unique))
                            unique = $"{name}_{n++}";

                        table.Columns.Add(unique);
                    }
                    isHeader = false;
                }
                else
                {
                    bool allNull = true;
                    object[] values = new object[reader.FieldCount];
                    for (int i = 0; i < reader.FieldCount; i++)
                    {
                        var v = reader.GetValue(i);
                        values[i] = v ?? DBNull.Value;
                        if (v != null && !string.IsNullOrWhiteSpace(v.ToString())) allNull = false;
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

        /// <summary>
        /// Helper to find a column by name (case-insensitive).
        /// Returns the actual column name if found; otherwise null.
        /// </summary>
        static string ResolveColumnName(DataTable dt, string wanted)
        {
            return dt.Columns
                     .Cast<DataColumn>()
                     .FirstOrDefault(c => string.Equals(c.ColumnName.Trim(), wanted, StringComparison.OrdinalIgnoreCase))
                     ?.ColumnName;
        }

        /// <summary>
        /// Returns a new DataTable that contains only rows whose FY column equals fyValue (case-insensitive).
        /// </summary>
        static DataTable FilterByFY(DataTable source, string fyCol, string fyValue)
        {
            var result = source.Clone();
            foreach (DataRow r in source.Rows)
            {
                var v = r[fyCol]?.ToString()?.Trim();
                if (string.Equals(v, fyValue, StringComparison.OrdinalIgnoreCase))
                {
                    result.ImportRow(r);
                }
            }
            return result;
        }

        // === ORIGINAL: FY-only delete + insert (kept for backward compatibility) ===
        static SheetProcessResult DeleteFYAndBulkInsert(string sheetOrTableName, string fyCol, string fyValue, DataTable toInsert)
        {
            string target = QuoteObjectNameWithSchema($"dbo.{sheetOrTableName}");
            string connectionString = EffectiveConfig.ConnectionString;

            if (string.IsNullOrWhiteSpace(connectionString))
                throw new ApplicationException("Connection string not configured. Provide it in App.config, env var, or --conn.");

            using (SqlConnection con = new SqlConnection(connectionString))
            {
                con.Open();
                using (SqlTransaction tran = con.BeginTransaction())
                {
                    int deleted = 0;
                    int inserted = 0;

                    try
                    {
                        string deleteSql = $@"DELETE FROM {target} WHERE [{fyCol}] = @fy;";
                        using (var del = new SqlCommand(deleteSql, con, tran))
                        {
                            del.Parameters.AddWithValue("@fy", fyValue ?? (object)DBNull.Value);
                            deleted = del.ExecuteNonQuery();
                        }

                        if (toInsert.Rows.Count > 0)
                        {
                            // Map only intersection columns (safer)
                            HashSet<string> sqlCols;
                            string full;
                            SqlMetadataCache.TableExists(sheetOrTableName, out full, out sqlCols);

                            using (var bulk = new SqlBulkCopy(con, SqlBulkCopyOptions.KeepNulls, tran))
                            {
                                bulk.DestinationTableName = target;
                                bulk.BulkCopyTimeout = 300;

                                int mapped = 0;
                                foreach (DataColumn col in toInsert.Columns)
                                {
                                    if (sqlCols != null && sqlCols.Contains(col.ColumnName))
                                    {
                                        bulk.ColumnMappings.Add(col.ColumnName, col.ColumnName);
                                        mapped++;
                                    }
                                }
                                if (mapped == 0)
                                    throw new ApplicationException($"No matching columns found between Excel and {target}.");

                                bulk.WriteToServer(toInsert);
                                inserted = toInsert.Rows.Count;
                            }
                        }

                        tran.Commit();

                        return new SheetProcessResult
                        {
                            DeletedRows = deleted,
                            InsertedRows = inserted,
                            ErrorMessage = null
                        };
                    }
                    catch
                    {
                        tran.Rollback();
                        throw;
                    }
                }
            }
        }

        // Logic 1 - Delete by FY and/or DataType (only if columns exist in SQL), then bulk insert (column intersection)
        static SheetProcessResult DeleteByFYAndDataTypeAndBulkInsert(
            string sheetOrTableName,
            string fyCol, string fyValue,
            string dtCol, string dtValue,
            DataTable toInsert)
        {
            if (!SqlMetadataCache.TableExists(sheetOrTableName, out string full, out var sqlCols))
                throw new ApplicationException($"SQL table does not exist: '{sheetOrTableName}'.");

            string target = QuoteObjectNameWithSchema(full);
            string cs = EffectiveConfig.ConnectionString;
            if (string.IsNullOrWhiteSpace(cs))
                throw new ApplicationException("Connection string not configured.");

            using (var con = new SqlConnection(cs))
            {
                con.Open();
                using (var tran = con.BeginTransaction())
                {
                    int deleted = 0;
                    int inserted = 0;

                    try
                    {
                        var where = new List<string>();
                        bool canUseFY = !string.IsNullOrWhiteSpace(fyCol) && sqlCols.Contains(fyCol) && !string.IsNullOrWhiteSpace(fyValue);
                        bool canUseDT = !string.IsNullOrWhiteSpace(dtCol) && sqlCols.Contains(dtCol) && !string.IsNullOrWhiteSpace(dtValue);

                        string deleteSql;
                        if (canUseFY || canUseDT)
                        {
                            if (canUseFY) where.Add($"[{fyCol}] = @fy");
                            if (canUseDT) where.Add($"[{dtCol}] = @dt");
                            deleteSql = $@"DELETE FROM {target} WHERE {string.Join(" AND ", where)};";
                        }
                        else
                        {
                            // If no keys available, delete ALL as per Logic 1
                            deleteSql = $@"DELETE FROM {target};";
                        }

                        using (var del = new SqlCommand(deleteSql, con, tran))
                        {
                            if (deleteSql.Contains("@fy")) del.Parameters.AddWithValue("@fy", fyValue);
                            if (deleteSql.Contains("@dt")) del.Parameters.AddWithValue("@dt", dtValue);
                            deleted = del.ExecuteNonQuery();
                        }

                        if (toInsert.Rows.Count > 0)
                        {
                            using (var bulk = new SqlBulkCopy(con, SqlBulkCopyOptions.KeepNulls, tran))
                            {
                                bulk.DestinationTableName = target;
                                bulk.BulkCopyTimeout = 300;

                                int mapped = 0;
                                foreach (DataColumn col in toInsert.Columns)
                                {
                                    if (sqlCols.Contains(col.ColumnName))
                                    {
                                        bulk.ColumnMappings.Add(col.ColumnName, col.ColumnName);
                                        mapped++;
                                    }
                                }
                                if (mapped == 0)
                                    throw new ApplicationException($"No matching columns found between Excel and {target}.");

                                bulk.WriteToServer(toInsert);
                                inserted = toInsert.Rows.Count;
                            }
                        }

                        tran.Commit();
                        return new SheetProcessResult { DeletedRows = deleted, InsertedRows = inserted };
                    }
                    catch
                    {
                        tran.Rollback();
                        throw;
                    }
                }
            }
        }

        // Logic 2 - Insert-only with column intersection mapping
        static int BulkInsertOnly(string sheetOrTableName, DataTable toInsert)
        {
            if (!SqlMetadataCache.TableExists(sheetOrTableName, out string full, out var sqlCols))
                throw new ApplicationException($"SQL table does not exist: '{sheetOrTableName}'.");

            if (toInsert == null || toInsert.Rows.Count == 0) return 0;

            string target = QuoteObjectNameWithSchema(full);
            using (var con = new SqlConnection(EffectiveConfig.ConnectionString))
            {
                con.Open();
                using (var bulk = new SqlBulkCopy(con, SqlBulkCopyOptions.KeepNulls, null))
                {
                    bulk.DestinationTableName = target;
                    bulk.BulkCopyTimeout = 300;

                    int mapped = 0;
                    foreach (DataColumn col in toInsert.Columns)
                    {
                        if (sqlCols.Contains(col.ColumnName))
                        {
                            bulk.ColumnMappings.Add(col.ColumnName, col.ColumnName);
                            mapped++;
                        }
                    }
                    if (mapped == 0)
                        throw new ApplicationException($"No matching columns found between Excel and {target}.");

                    bulk.WriteToServer(toInsert);
                    return toInsert.Rows.Count;
                }
            }
        }

        /// <summary>
        /// Quotes a table name as [schema].[name]. Accepts "name" or "schema.name".
        /// </summary>
        static string QuoteObjectNameWithSchema(string schemaDotName)
        {
            SqlMetadataCache.ParseSchemaAndTable(schemaDotName, out var schema, out var table);
            return $"[{schema}].[{table}]";
        }

        static void PrintFileCounts(string rootPath, string archiveFolderName)
        {
            // ✅ Get excel files EXCLUDING Archive
            var excelFiles = GetExcelFilesExcludingArchive(
                rootPath,
                archiveFolderName
            );

            // ✅ Total files can stay same OR also exclude Archive (optional)
            int totalFiles = Directory
                .EnumerateFiles(rootPath, "*", SearchOption.AllDirectories)
                .Count();

            Console.WriteLine($"Total files (all types) under '{rootPath}': {totalFiles}");
            Console.WriteLine($".xlsx files (excluding Archive): {excelFiles.Count}");
        }

        static void PrintCountsPerFolder(string rootPath)
        {
            var perFolder = Directory
                .EnumerateFiles(rootPath, "*", SearchOption.AllDirectories)
                .GroupBy(p =>
                {
                    var parent = new DirectoryInfo(p).Parent;
                    return parent != null ? parent.FullName : "(root)";
                })
                .Select(g => new { Folder = g.Key, Count = g.Count() })
                .OrderBy(x => x.Folder);

            Console.WriteLine("File count per folder:");
            foreach (var item in perFolder)
                Console.WriteLine($"{item.Folder} -> {item.Count}");
        }

        /// <summary>
        /// Returns a map of FullPath -> Max(LastModified) from the tracker, aggregating by file.
        /// </summary>
        static Dictionary<string, DateTime> GetProcessedMap()
        {
            var map = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
            string connectionString = EffectiveConfig.ConnectionString;

            if (string.IsNullOrWhiteSpace(connectionString))
                return map;

            using (var con = new SqlConnection(connectionString))
            using (var cmd = new SqlCommand(
                @"SELECT FullPath, MAX(LastModified) AS LastModified 
                  FROM dbo.Excel_Job_Tracker 
                  GROUP BY FullPath;", con))
            {
                con.Open();
                using (var r = cmd.ExecuteReader())
                {
                    while (r.Read())
                    {
                        string fullPath = r.GetString(0);
                        DateTime lastMod = r.GetDateTime(1);
                        map[fullPath] = lastMod;
                    }
                }
            }
            return map;
        }

        /// <summary>
        /// Upserts (MERGE) a row in dbo.Excel_Job_Tracker for the given file + sheet; writes BatchID.
        /// </summary>
        static void SaveOrUpdateTracker(
            string fullPath,
            DateTime modifiedDateUtc,
            string sheetName,
            int insertedRows,
            int deletedRows,
            string errorMessages,
            int batchId)
        {
            if (modifiedDateUtc.Kind != DateTimeKind.Utc)
                modifiedDateUtc = modifiedDateUtc.ToUniversalTime();

            string connectionString = EffectiveConfig.ConnectionString;
            if (string.IsNullOrWhiteSpace(connectionString))
            {
                Console.WriteLine("Warning: Connection string not configured; tracker update skipped.");
                FileLogger.LogError(batchId, "Tracker update skipped due to missing connection string.");
                return;
            }

            using (var con = new SqlConnection(connectionString))
            using (var cmd = new SqlCommand(@"
MERGE dbo.Excel_Job_Tracker AS tgt
USING (VALUES (@fullPath, @fileName, @sheetName, @lastModUtc, @insertedRows, @deletedRows, @errorMessages, @batchId)) 
      AS src(FullPath, FileName, SheetName, LastModified, InsertedRows, DeletedRows, ErrorMessages, BatchID)
    ON tgt.FullPath = src.FullPath
   AND ISNULL(tgt.SheetName, N'') = ISNULL(src.SheetName, N'')
WHEN MATCHED THEN
    UPDATE SET 
        tgt.LastModified = src.LastModified,
        tgt.ProcessedAt = SYSUTCDATETIME(),
        tgt.FileName = src.FileName,
        tgt.InsertedRows = src.InsertedRows,
        tgt.DeletedRows = src.DeletedRows,
        tgt.ErrorMessages = src.ErrorMessages,
        tgt.BatchID = src.BatchID
WHEN NOT MATCHED THEN
    INSERT (FileName, FullPath, SheetName, LastModified, ProcessedAt, InsertedRows, DeletedRows, ErrorMessages, BatchID)
    VALUES (src.FileName, src.FullPath, src.SheetName, src.LastModified, SYSUTCDATETIME(), src.InsertedRows, src.DeletedRows, src.ErrorMessages, src.BatchID);", con))
            {
                con.Open();

                var pFull = cmd.Parameters.Add("@fullPath", SqlDbType.NVarChar, 400);
                pFull.Value = fullPath;

                var pFile = cmd.Parameters.Add("@fileName", SqlDbType.NVarChar, 255);
                pFile.Value = Path.GetFileName(fullPath);

                var pSheet = cmd.Parameters.Add("@sheetName", SqlDbType.NVarChar, 255);
                pSheet.Value = string.IsNullOrWhiteSpace(sheetName) ? (object)DBNull.Value : sheetName;

                var pLast = cmd.Parameters.Add("@lastModUtc", SqlDbType.DateTime2);
                pLast.Value = modifiedDateUtc;

                var pIns = cmd.Parameters.Add("@insertedRows", SqlDbType.Int);
                pIns.Value = insertedRows;

                var pDel = cmd.Parameters.Add("@deletedRows", SqlDbType.Int);
                pDel.Value = deletedRows;

                var pErr = cmd.Parameters.Add("@errorMessages", SqlDbType.NVarChar, -1);
                pErr.Value = string.IsNullOrWhiteSpace(errorMessages) ? (object)DBNull.Value : errorMessages;

                var pBatch = cmd.Parameters.Add("@batchId", SqlDbType.Int);
                pBatch.Value = batchId;

                cmd.ExecuteNonQuery();

                // Optional confirmation log (non-invasive)
                try
                {
                    var status = string.IsNullOrWhiteSpace(errorMessages) ? "OK" : "ERR";
                    FileLogger.LogInfo(batchId, $"TrackerUpsert {status} | File='{fullPath}' Sheet='{(sheetName ?? "<null>")}' LastModUtc='{modifiedDateUtc:O}' Inserted={insertedRows} Deleted={deletedRows}");
                }
                catch { /* never throw from logging */ }
            }
        }

        // === ARCHIVE HELPERS ===
        static void EnsureArchiveFolder()
        {
            try
            {
                string arch = Path.Combine(EffectiveConfig.FolderPath, EffectiveConfig.ArchiveFolderName ?? "Archive");
                if (!Directory.Exists(arch)) Directory.CreateDirectory(arch);
            }
            catch (Exception ex)
            {
                FileLogger.LogError(GetSafeBatchId(), "Failed to ensure Archive folder.", ex);
            }
        }

        static bool IsUnderArchive(string path)
        {
            try
            {
                string arch = Path.Combine(EffectiveConfig.FolderPath, EffectiveConfig.ArchiveFolderName ?? "Archive");
                string fullArch = Path.GetFullPath(arch).TrimEnd(Path.DirectorySeparatorChar);
                string fullPath = Path.GetFullPath(path);
                return fullPath.StartsWith(fullArch + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(Path.GetDirectoryName(fullPath), fullArch, StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        static string GetArchiveDestinationPath(string sourcePath)
        {
            string archDir = Path.Combine(EffectiveConfig.FolderPath, EffectiveConfig.ArchiveFolderName ?? "Archive");
            string nameNoExt = Path.GetFileNameWithoutExtension(sourcePath);
            string ext = Path.GetExtension(sourcePath);
            string ts = DateTime.Now.ToString("yyyyMMdd_HHmmssfff");
            string dest = Path.Combine(archDir, $"{nameNoExt}_{ts}{ext}");

            // Ensure uniqueness
            int i = 1;
            while (File.Exists(dest))
            {
                dest = Path.Combine(archDir, $"{nameNoExt}_{ts}_{i++}{ext}");
            }
            return dest;
        }

        static void MoveFileToArchiveSafe(string sourcePath, int batchId)
        {
            try
            {
                if (!File.Exists(sourcePath))
                {
                    FileLogger.LogInfo(batchId, $"Archive skip: source not found '{sourcePath}'");
                    return;
                }
                EnsureArchiveFolder();

                string dest = GetArchiveDestinationPath(sourcePath);
                File.Move(sourcePath, dest);
                FileLogger.LogInfo(batchId, $"Archived file: '{sourcePath}' -> '{dest}'");
            }
            catch (Exception ex)
            {
                FileLogger.LogError(batchId, $"Failed to archive '{sourcePath}'", ex);
            }
        }

        // ===========================
        // NEW: Notification methods
        // ===========================

        /// <summary>
        /// Build HTML table from DataTable (with status colorization).
        /// </summary>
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
                        if (cellValue.IndexOf("Failed", StringComparison.OrdinalIgnoreCase) >= 0)
                            tdStyle += " color: #d9534f; font-weight: bold;"; // Red
                        else if (cellValue.IndexOf("Success", StringComparison.OrdinalIgnoreCase) >= 0)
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
        /// <summary>
        /// Sends a Batch Status email:
        /// - Executes dbo.usp_GetBatchStatusForEmail @BatchID
        /// - Renders results as an HTML table
        /// - Sends via SMTP using appSettings (FromEmail/ToEmail/Smtp*)
        /// </summary>
        public static void SendBatchStatusEmail(long batchId)
        {
            if (!EffectiveConfig.EmailEnabled) return;

            DataTable dtStatus = new DataTable();

            // 1. Execute your Stored Procedure
            using (SqlConnection conn = new SqlConnection(EffectiveConfig.ConnectionString))
            {
                using (SqlCommand cmd = new SqlCommand("dbo.usp_GetBatchStatusForEmail", conn))
                {
                    cmd.CommandType = CommandType.StoredProcedure;
                    // Assuming BatchID is INT in DB
                    cmd.Parameters.Add("@BatchID", SqlDbType.Int).Value = (int)batchId;

                    SqlDataAdapter da = new SqlDataAdapter(cmd);
                    da.Fill(dtStatus);
                }
            }

            // 2. Convert Data to HTML
            string tableHtml = GenerateHtmlTableFromDataTable(dtStatus);

            // 3. Build your final Email Body
            string emailBody = $@"
                <h2 style='font-family: Arial, sans-serif; color: #333;'>Excel Data Load Report - Batch #{batchId}</h2>
                <p style='font-family: Arial, sans-serif;'>Please review the status of the recently processed Excel files below:</p>
                <br/>
                {tableHtml}
                <br/>
                <p style='font-family: Arial, sans-serif; font-size: 12px; color: gray;'>This is an automated message. Please do not reply.</p>";

            string subject = $"{EffectiveConfig.EmailSubjectPrefix} Data Load Status: Batch {batchId}";

            // 4. Send the Email via SMTP
            try
            {
                SendMail(subject, emailBody);
                FileLogger.LogInfo((int)batchId, "Batch status email sent.");
            }
            catch (Exception ex)
            {
                FileLogger.LogError((int)batchId, "Failed to send batch status email.", ex);
            }
        }

        /// <summary>
        /// SMTP sender using appSettings in EffectiveConfig.
        /// Supports multiple recipients separated by comma/semicolon.
        /// </summary>
        private static void SendMail(string subject, string bodyHtml)
        {
            if (!EffectiveConfig.EmailEnabled) return;

            if (string.IsNullOrWhiteSpace(EffectiveConfig.FromEmail) ||
                string.IsNullOrWhiteSpace(EffectiveConfig.ToEmail) ||
                string.IsNullOrWhiteSpace(EffectiveConfig.SmtpHost))
            {
                throw new ApplicationException("Email config incomplete (FromEmail/ToEmail/SmtpHost).");
            }

            using (var msg = new MailMessage())
            {
                msg.From = new MailAddress(EffectiveConfig.FromEmail);

                foreach (var to in EffectiveConfig.ToEmail.Split(new[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    msg.To.Add(to.Trim());
                }

                msg.Subject = subject;
                msg.Body = bodyHtml;
                msg.IsBodyHtml = true;

                using (var client = new SmtpClient(EffectiveConfig.SmtpHost, EffectiveConfig.SmtpPort))
                {
                    client.EnableSsl = EffectiveConfig.SmtpEnableSsl;

                    if (!string.IsNullOrWhiteSpace(EffectiveConfig.SmtpUser))
                    {
                        client.UseDefaultCredentials = false;
                        client.Credentials = new NetworkCredential(EffectiveConfig.SmtpUser, EffectiveConfig.SmtpPassword);
                    }
                    else
                    {
                        client.UseDefaultCredentials = true; // e.g., Integrated auth in domain
                    }

                    client.Send(msg);
                }
            }
        }
    }
}