using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Mail;
using System.Text;
using System.Threading.Tasks;
using System.Xml.Linq;

namespace Sp.PCF.InterfaceLogsBatchJob
{
    class Program
    {
        static void Main()
        {
            string rootFolder = ConfigurationManager.AppSettings["BaseLogFolderPath"];
            string ExcelLogFolderPath = ConfigurationManager.AppSettings["ExcelLogFolderPath"];

            // Step 1: Get yesterday's folder
            string yesterday = ConfigurationManager.AppSettings["DateFolderPath"];

            // If config is empty or null, use yesterday's folder (format: YYYYMMDD)
            if (string.IsNullOrWhiteSpace(yesterday))
            {
                yesterday = DateTime.Now.AddDays(-1).ToString("yyyyMMdd");
            }

            string logFolder = Path.Combine(rootFolder, yesterday);

            if (!Directory.Exists(logFolder))
            {
                LogError("Yesterday's log folder not found: " + logFolder);
                return;
            }

            string outputFile = Path.Combine(ExcelLogFolderPath, $"InterfaceLogSummary_{yesterday}_{DateTime.Now:HHmmss}.xlsx");

            // Step 2: Generate report
            DataTable masterTable = CreateTable();

            foreach (var file in Directory.GetFiles(logFolder, "*.txt"))
            {
                try
                {
                    ParseLogFile(file, DateTime.ParseExact(yesterday, "yyyyMMdd", null), masterTable);
                }
                catch (Exception ex)
                {
                    LogError($"Error: {ex.ToString()}");
                    LogError(ex.StackTrace);
                }
            }
            try
            {
                GenerateExcel(masterTable, outputFile);
            }
            catch (Exception ex)
            {
                LogError($"Error: {ex.ToString()}");
                LogError(ex.StackTrace);
            }

            LogError("Report generated: " + outputFile);

            try
            {
                //Step 3: Send email
                SendEmailWithAttachment(outputFile);

            }
            catch (Exception ex)
            {
                LogError($"Error: {ex.ToString()}");
                LogError(ex.StackTrace);
            }
        }

        static void LogError(string message)
        {
            try
            {
                // 1️⃣ Get log folder from config
                string logFolderPath = ConfigurationManager.AppSettings["ApplicationLogFolderPath"];

                // 2️⃣ Create folder if it doesn't exist
                if (!Directory.Exists(logFolderPath))
                    Directory.CreateDirectory(logFolderPath);

                // 3️⃣ Use a single daily log file (one per day)
                string logFilePath = Path.Combine(logFolderPath, $"Log_{DateTime.Now:yyyyMMdd}.log");

                // 4️⃣ Create log entry with timestamp
                string logEntry = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} : {message}";

                // 5️⃣ Append to file (creates the file if it doesn't exist)
                File.AppendAllText(logFilePath, logEntry + Environment.NewLine);

                // Optional: Also write to console
                Console.WriteLine(logEntry);
            }
            catch
            {
                // Ignore any errors to prevent recursion
            }
        }

        static DataTable CreateTable()
        {
            DataTable dt = new DataTable();
            //dt.Columns.Add("Date");
            dt.Columns.Add("Entity");
            dt.Columns.Add("Process Name");
            dt.Columns.Add("ProcessCount");
            dt.Columns.Add("SuccessCount");
            dt.Columns.Add("FailureCount");
            dt.Columns.Add("NoFilesCount");
            // dt.Columns.Add("Start Time");
            //dt.Columns.Add("End Time");
            //dt.Columns.Add("Duration (sec)");
            dt.Columns.Add("Status");
            dt.Columns.Add("Files Processed");
            dt.Columns.Add("Remarks");
            return dt;
        }

        static void ParseLogFile(string filePath, DateTime logDate, DataTable dt)
        {
            string fileName = Path.GetFileNameWithoutExtension(filePath);

            int totalcount = 0;
            int successCount = 0;
            int failCount = 0;
            int totalfileCount = 0;
            int nofilecount = 0;


            string entity = fileName.Length >= 3 ? fileName.Substring(0, 3) : "";
            string processName = "";
            int underscoreIndex = fileName.IndexOf('_');
            if (fileName.Length > 3 && underscoreIndex > 3)
                processName = fileName.Substring(3, underscoreIndex - 3);

            string[] lines = File.ReadAllLines(filePath);

            string status = "";
           // string remarks = "";
            List<string> remarksList = new List<string>();

            bool hasException = false, hasFail = false, hasSuccess = false, hasNoFiles = false;

            List<string> filesWithTimestamp = new List<string>();

            DateTime logTimestamp;
            string currentTimestamp = "";

            foreach (var line in lines)
            {

                if (string.IsNullOrWhiteSpace(line)) continue;

                // Extract timestamp
                string timestamp = line.Length >= 14 ? line.Substring(0, 14) : "";

                if (timestamp.Length == 14 &&
                    DateTime.TryParseExact(timestamp, "yyyyMMddHHmmss",
                    null, System.Globalization.DateTimeStyles.None, out logTimestamp))
                {
                    currentTimestamp = logTimestamp.ToString("yyyy-MM-dd HH:mm:ss");
                }

                if (line.Contains("START"))
                {
                    totalcount++;
                }

                if (line.Contains("FAIL"))
                {
                    hasFail = true;
                    failCount++;

                    remarksList.Add(currentTimestamp + " - " + ExtractMessage(line));
                }


                else if (line.Contains("SUCCESS"))
                {
                    hasSuccess = true;
                    successCount++;
                }


                else if (line.Contains("NOFILES"))
                {
                    hasNoFiles = true;
                    //remarks = currentTimestamp + " - " + ExtractMessage(line);
                    remarksList.Add(currentTimestamp + " - " + ExtractMessage(line));

                    nofilecount++;
                }

                // ✅ Each file becomes a separate row entry
                //if (line.Contains("Downloaded file:"))
                //{
                //    string f = line.Split(new[] { "Downloaded file:" }, StringSplitOptions.None)[1].Trim();

                //    string fileWithTs = currentTimestamp + " - " + f;
                //    filesWithTimestamp.Add(fileWithTs);

                //    totalfileCount++;
                //}
                // ✅ Each file becomes a separate row entry
                //if (line.Contains("Downloaded file:"))
                //{

                //    string fileWithTs = "";

                //    string f = line.Split(new[] { "Downloaded file:" }, StringSplitOptions.None)[1].Trim();
                //    if (f.Contains("Payment"))
                //    {
                //        //check if this is a payment file then add record count
                //        int recordCount = 0;

                //        try
                //        {
                //            // Full path of downloaded file
                //            // Replace DownloadFolderPath with your actual config/app setting
                //            string downloadFolder = ConfigurationManager.AppSettings["BLOBFolderPath"];
                //            string subFolder = "";

                //            switch (entity.ToUpper())
                //            {
                //                case "PCF":
                //                    subFolder = "Payment";
                //                    break;

                //                case "SPT":
                //                    subFolder = "PaymentSPT";
                //                    break;

                //                case "SPC":
                //                    subFolder = "PaymentSPC";
                //                    break;

                //                default:
                //                    subFolder = "";
                //                    break;
                //            }

                //            string fullFilePath = Path.Combine(
                //                downloadFolder,
                //                subFolder,
                //                "Processed",
                //                logDate.ToString("yyyyMMdd"),
                //                f
                //            );


                // ✅ Capture Downloaded / Uploaded files with row count
                if (line.IndexOf("Downloaded", StringComparison.OrdinalIgnoreCase) >= 0 || line.IndexOf("Uploaded", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    string fileWithTs = "";
                    string actionType = "";
                    string f = "";

                    // ✅ Downloaded
                    if (line.IndexOf("Downloaded", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        actionType = "Downloaded";

                        int idx = line.IndexOf(":", line.IndexOf("Downloaded", StringComparison.OrdinalIgnoreCase));

                        if (idx >= 0)
                            f = line.Substring(idx + 1).Trim();
                    }
                    // ✅ Uploaded
                    else if (line.IndexOf("Uploaded", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        actionType = "Uploaded";

                        int idx = line.IndexOf(":", line.IndexOf("Uploaded", StringComparison.OrdinalIgnoreCase));

                        if (idx >= 0)
                            f = line.Substring(idx + 1).Trim();
                    }

                    // ✅ Remove accidental prefixes
                    f = f.Replace("File:", "").Replace("file:", "").Trim();

                    if (!string.IsNullOrWhiteSpace(f))
                    {
                        if (f.Contains("Payment"))
                        {
                            int recordCount = 0;

                            try
                            {
                                string baseFolder = ConfigurationManager.AppSettings["BLOBFolderPath"];
                                string subFolder = "";

                                switch (entity.ToUpper())
                                {
                                    case "PCF":
                                        subFolder = "Payment";
                                        break;

                                    case "SPT":
                                        subFolder = "PaymentSPT";
                                        break;

                                    case "SPC":
                                        subFolder = "PaymentSPC";
                                        break;

                                    default:
                                        subFolder = "";
                                        break;
                                }

                                // ✅ Build file path
                                string fullFilePath = Path.Combine(baseFolder, subFolder, "Processed", logDate.ToString("yyyyMMdd"), f);

                                // ✅ If uploaded files are stored elsewhere
                                // you can adjust folder logic here if needed

                                if (File.Exists(fullFilePath))
                                {
                                    var fileLines = File.ReadAllLines(fullFilePath);

                                    // Exclude header/footer
                                    recordCount = fileLines.Length >= 2 ? fileLines.Length - 2 : fileLines.Length;
                                }
                            }
                            catch
                            {
                                recordCount = 0;
                            }

                            fileWithTs = currentTimestamp + " - " + actionType + ": " + f + " (" + recordCount + " records)";
                        }
                        else
                        {
                            fileWithTs = currentTimestamp + " - " + actionType + ": " + f;
                        }

                        filesWithTimestamp.Add(fileWithTs);

                        totalfileCount++;
                    }
                }

            }

            // Determine status
            if (hasException) status = "EXCEPTION";
            else if (hasFail) status = "FAIL";
            else if (hasSuccess) status = "SUCCESS";
            else if (hasNoFiles) status = "NOFILES";

            // ✅ CASE 1: Files exist → one row per file
            //if (filesWithTimestamp.Any())
            //{
            //    foreach (var fileEntry in filesWithTimestamp)
            //    {
            //        DataRow row = dt.NewRow();

            //        row["Entity"] = entity;
            //        row["Process Name"] = processName;
            //        row["Status"] = status;

            //        row["Files Processed"] = fileEntry; // timestamp + filename
            //        row["Remarks"] = "";

            //        dt.Rows.Add(row);
            //    }
            //}
            // ✅ CASE 1: Files exist → single row with multiline file list
            if (filesWithTimestamp.Any())
            {
                DataRow row = dt.NewRow();

                row["Entity"] = entity;
                row["Process Name"] = processName;
                row["Status"] = status;

                // join all files into multiline string
                row["Files Processed"] = string.Join(Environment.NewLine, filesWithTimestamp);

                row["Remarks"] = string.Join(Environment.NewLine, remarksList);

                row["ProcessCount"] = totalcount;
                row["SuccessCount"] = successCount;
                row["FailureCount"] = failCount;
                row["NoFilesCount"] = nofilecount;

                dt.Rows.Add(row);
            }
            // ✅ CASE 2: No files → single row with timestamp in remarks
            else
            {
                

                DataRow row = dt.NewRow();

                row["Entity"] = entity;
                row["Process Name"] = processName;
                row["Status"] = status;

                row["Files Processed"] = "-";
                //row["Remarks"] = remarks; // already includes timestamp

                row["Remarks"] = string.Join(Environment.NewLine, remarksList);

                row["ProcessCount"] = totalcount;
                row["SuccessCount"] = successCount;
                row["FailureCount"] = failCount;
                row["NoFilesCount"] = nofilecount;
                dt.Rows.Add(row);
            }
        }


        static string ExtractMessage(string line)
        {
            int idx = line.IndexOf('-');
            return idx >= 0 ? line.Substring(idx + 1).Trim() : "";
        }

        static void GenerateExcel(DataTable master, string filePath)
        {
            using (var wb = new XLWorkbook())
            {
                var entities = new[] { "PCF", "SPT", "SPC" };

                // --- Entity-specific sheets ---
                foreach (var entity in entities)
                {
                    var filteredRows = master.AsEnumerable()
                        .Where(r => r["Entity"].ToString() == entity);

                    if (!filteredRows.Any()) continue;

                    var dt = filteredRows.CopyToDataTable();

                    var ws = wb.Worksheets.Add(entity);
                    ws.Clear();

                    // Insert DataTable as Table
                    var table = ws.Cell(1, 1).InsertTable(dt, "Table_" + entity, true);
                    ws.Columns().AdjustToContents();

                    ApplyFormatting(ws);
                }

                //---Summary sheet-- -
                var summaryData = master.AsEnumerable()
                    .GroupBy(r => r["Entity"].ToString())
                    .Select(g => new
                    {
                        Entity = g.Key,
                        Total = g.Count(),
                        Success = g.Count(r => r["Status"].ToString() == "SUCCESS"),
                        Fail = g.Count(r => r["Status"].ToString() == "FAIL"),
                        Exception = g.Count(r => r["Status"].ToString() == "EXCEPTION"),
                        NoFiles = g.Count(r => r["Status"].ToString() == "NOFILES")
                    }).ToList();

                //var summaryData = master.AsEnumerable()
                //.GroupBy(r => r["Entity"].ToString())
                //.Select(g => new
                //{
                //    Entity = g.Key,
                //    Total = g.Sum(r => Convert.ToInt32(r["ProcessCount"])),
                //    Success = g.Sum(r => Convert.ToInt32(r["SuccessCount"])),
                //    Fail = g.Sum(r => Convert.ToInt32(r["FailureCount"])),
                //    NoFiles = g.Sum(r => Convert.ToInt32(r["NoFilesCount"]))
                //}).ToList();

                var wsSummary = wb.Worksheets.Add("Summary");

                // Create table manually
                var headers = new[] { "Entity", "Total", "Success", "Fail", "Exception", "NoFiles" };
                for (int h = 0; h < headers.Length; h++)
                    wsSummary.Cell(1, h + 1).Value = headers[h];

                for (int i = 0; i < summaryData.Count; i++)
                {
                    wsSummary.Cell(i + 2, 1).Value = summaryData[i].Entity;
                    wsSummary.Cell(i + 2, 2).Value = summaryData[i].Total;
                    wsSummary.Cell(i + 2, 3).Value = summaryData[i].Success;
                    wsSummary.Cell(i + 2, 4).Value = summaryData[i].Fail;
                    wsSummary.Cell(i + 2, 5).Value = summaryData[i].Exception;
                    wsSummary.Cell(i + 2, 6).Value = summaryData[i].NoFiles;
                }

                // Convert range to table for formatting
                var summaryTable = wsSummary.Range(1, 1, summaryData.Count + 1, headers.Length)
                                             .CreateTable("Table_Summary");
                wsSummary.Columns().AdjustToContents();
                ApplyFormatting(wsSummary);

                // --- Vendor Inbound sheet ---
                var vendorInboundData = GetVendorData();
                var wsVendorIn = wb.Worksheets.Add("Vendor");
                var vendorInTable = wsVendorIn.Cell(1, 1).InsertTable(vendorInboundData, "Table_VendorIn", true);
                wsVendorIn.Columns().AdjustToContents();
                ApplyFormatting(wsVendorIn);

                // --- Vendor Outbound sheet ---
                var vendorOutboundData = GetVendorResponseData();
                var wsVendorOut = wb.Worksheets.Add("VendorResponse");
                var vendorOutTable = wsVendorOut.Cell(1, 1).InsertTable(vendorOutboundData, "Table_VendorOut", true);
                wsVendorOut.Columns().AdjustToContents();
                ApplyFormatting(wsVendorOut);

                // --- Save workbook ---
                wb.SaveAs(filePath);
            }
        }

        // --- Example ApplyFormatting method ---
        static void ApplyFormatting(IXLWorksheet ws)
        {
            // Format all tables on the sheet
            foreach (var table in ws.Tables)
            {
                table.Theme = XLTableTheme.TableStyleMedium9;
                table.ShowAutoFilter = true;
                table.ShowTotalsRow = false;
            }

            // Bold header row
            ws.Row(1).Style.Font.Bold = true;

            // Freeze header row
            ws.SheetView.FreezeRows(1);

            // Safe last row
            var lastRow = ws.LastRowUsed()?.RowNumber() ?? 1;

            // --- Conditional Formatting for Summary sheet ---
            if (ws.Name.Equals("Summary", StringComparison.OrdinalIgnoreCase))
            {
                int successCol = 3;
                int failCol = 4;
                int exceptionCol = 5;

                // Apply formatting safely
                if (lastRow > 1)
                {
                    ws.Range(2, successCol, lastRow, successCol)
                      .AddConditionalFormat()
                      .WhenGreaterThan(0)
                      .Fill.SetBackgroundColor(XLColor.LightGreen);

                    ws.Range(2, failCol, lastRow, failCol)
                      .AddConditionalFormat()
                      .WhenGreaterThan(0)
                      .Fill.SetBackgroundColor(XLColor.LightPink);

                    ws.Range(2, exceptionCol, lastRow, exceptionCol)
                      .AddConditionalFormat()
                      .WhenGreaterThan(0)
                      .Fill.SetBackgroundColor(XLColor.LightPink);
                }
            }
            else
            {
                // Highlight "Status" column in other sheets
                var statusCell = ws.Row(1).Cells().FirstOrDefault(c => c.GetString() == "Status");
                if (statusCell == null) return; // no Status column → skip

                int statusColumn = statusCell.Address.ColumnNumber;

                foreach (var row in ws.RowsUsed().Skip(1))
                {
                    var cell = row.Cell(statusColumn);
                    switch (cell.GetString().ToUpper())
                    {
                        case "SUCCESS":
                            cell.Style.Fill.BackgroundColor = XLColor.LightGreen;
                            break;
                        case "FAIL":
                            cell.Style.Fill.BackgroundColor = XLColor.LightPink;
                            break;
                        case "EXCEPTION":
                            cell.Style.Fill.BackgroundColor = XLColor.Orange;
                            break;
                        case "NOFILES":
                            cell.Style.Fill.BackgroundColor = XLColor.LightGray;
                            break;
                    }
                }
            }
        }
        //static void GenerateExcel(DataTable master, string filePath)
        //{
        //    using (var wb = new XLWorkbook())
        //    {
        //        var entities = new[] { "PCF", "SPT", "SPC" };

        //        foreach (var entity in entities)
        //        {
        //            var filtered = master.AsEnumerable()
        //                .Where(r => r["Entity"].ToString() == entity);

        //            if (!filtered.Any()) continue;

        //            var dt = filtered.CopyToDataTable();
        //            var ws = wb.Worksheets.Add(entity);
        //            ws.Clear();
        //            ws.Cell(1, 1).InsertTable(dt, "Table_" + entity, true);
        //            ws.Columns().AdjustToContents();
        //            ApplyFormatting(ws);
        //        }

        //        // Summary sheet
        //        var summary = master.AsEnumerable()
        //            .GroupBy(r => r["Entity"].ToString())
        //            .Select(g => new
        //            {
        //                Entity = g.Key,
        //                Total = g.Count(),
        //                Success = g.Count(r => r["Status"].ToString() == "SUCCESS"),
        //                Fail = g.Count(r => r["Status"].ToString() == "FAIL"),
        //                Exception = g.Count(r => r["Status"].ToString() == "EXCEPTION"),
        //                NoFiles = g.Count(r => r["Status"].ToString() == "NOFILES")
        //            }).ToList();

        //        var summarySheet = wb.Worksheets.Add("Summary");
        //        // Create headers
        //        var headers = new[] { "Entity", "Total", "Success", "Fail", "Exception", "NoFiles" };
        //        for (int h = 0; h < headers.Length; h++)
        //        {
        //            summarySheet.Cell(1, h + 1).Value = headers[h];
        //        }
        //        //summarySheet.Cell(1, 1).Value = "Entity";
        //        //summarySheet.Cell(1, 2).Value = "Total";
        //        //summarySheet.Cell(1, 3).Value = "Success";
        //        //summarySheet.Cell(1, 4).Value = "Fail";
        //        //summarySheet.Cell(1, 5).Value = "Exception";
        //        //summarySheet.Cell(1, 6).Value = "NoFiles";

        //        for (int i = 0; i < summary.Count; i++)
        //        {
        //            summarySheet.Cell(i + 2, 1).Value = summary[i].Entity;
        //            summarySheet.Cell(i + 2, 2).Value = summary[i].Total;
        //            summarySheet.Cell(i + 2, 3).Value = summary[i].Success;
        //            summarySheet.Cell(i + 2, 4).Value = summary[i].Fail;
        //            summarySheet.Cell(i + 2, 5).Value = summary[i].Exception;
        //            summarySheet.Cell(i + 2, 6).Value = summary[i].NoFiles;
        //        }

        //        // Convert range to table so ApplyFormatting works properly
        //        var lastRow = summary.Count + 1;
        //        var tableRange = summarySheet.Range(1, 1, lastRow, headers.Length);
        //        var table = tableRange.CreateTable("Table_Summary");

        //        // Adjust column widths
        //        summarySheet.Columns().AdjustToContents();

        //        // Apply formatting (your method can format the table)
        //        ApplyFormatting(summarySheet);
        //        //summarySheet.Columns().AdjustToContents();


        //        //  Vendor sheet
        //        var vendorInboundData = GetVendorData();

        //        var wsVendorIn = wb.Worksheets.Add("Vendor");
        //        wsVendorIn.Cell(1, 1).InsertTable(vendorInboundData, "Table_VendorIn", true);
        //        wsVendorIn.Columns().AdjustToContents();
        //        //ApplyFormatting(wsVendorIn);

        //        var vendorOutboundData = GetVendorResponseData();

        //        var wsVendorOut = wb.Worksheets.Add("VendorResponse");
        //        wsVendorOut.Cell(1, 1).InsertTable(vendorOutboundData, "Table_VendorOut", true);
        //        wsVendorOut.Columns().AdjustToContents();
        //        //ApplyFormatting(wsVendorOut);

        //        wb.SaveAs(filePath);
        //    }
        //}

        //static void ApplyFormatting(IXLWorksheet ws)
        //{
        //    //var range = ws.RangeUsed();
        //    //range.FirstRow().Style.Font.Bold = true;
        //    //range.SetAutoFilter();

        //    int statusColumn = ws.Row(1).Cells()
        //        .First(c => c.Value.ToString() == "Status").Address.ColumnNumber;

        //    foreach (var row in ws.RowsUsed().Skip(1))
        //    {
        //        var cell = row.Cell(statusColumn);
        //        switch (cell.GetString())
        //        {
        //            case "SUCCESS": cell.Style.Fill.BackgroundColor = XLColor.LightGreen; break;
        //            case "FAIL": cell.Style.Fill.BackgroundColor = XLColor.LightPink; break;
        //            case "EXCEPTION": cell.Style.Fill.BackgroundColor = XLColor.Orange; break;
        //            case "NOFILES": cell.Style.Fill.BackgroundColor = XLColor.LightGray; break;
        //        }
        //    }
        //}


        //static DataTable GetVendorData()
        //{
        //    DataTable dt = new DataTable();
        //    dt.Columns.Add("Date");
        //    dt.Columns.Add("TotalInterfaceFiles");
        //    dt.Columns.Add("Remarks");

        //    string basePath = ConfigurationManager.AppSettings["VendorInboundFolderPath"];

        //    // Step 1: Get yesterday's folder
        //    string yesterday = ConfigurationManager.AppSettings["DateFolderPath"];

        //    // If config is empty or null, use yesterday's folder (format: YYYYMMDD)
        //    if (string.IsNullOrWhiteSpace(yesterday))
        //    {
        //        yesterday = DateTime.Now.AddDays(-1).ToString("yyyyMMdd");
        //    }

        //    string fullPath = Path.Combine(basePath, yesterday);

        //    int fileCount = 0;
        //    string fileNames = "";
        //    int uniqueVendorCount = 0;

        //    if (Directory.Exists(fullPath))
        //    {
        //        var files = Directory.GetFiles(fullPath);

        //        fileCount = files.Length;

        //        // Use HashSet to ensure uniqueness
        //        var newVendors = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        //        var updatedVendors = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        //        var terminatedVendors = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        //        foreach (var file in files)
        //        {
        //            string fileName = Path.GetFileName(file);

        //            if (fileName.StartsWith("Vendor", StringComparison.OrdinalIgnoreCase))
        //            {
        //                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(fileName);
        //                string[] parts = fileNameWithoutExt.Split('_');

        //                string vendorCode = "";

        //                if (parts.Length == 4) // Existing Vendor: Vendor_{Update/Terminate}_{VendorCode}_{timestamp}
        //                {
        //                    vendorCode = parts[2];
        //                    if (parts[1].Equals("Update", StringComparison.OrdinalIgnoreCase))
        //                        updatedVendors.Add(vendorCode);
        //                    else if (parts[1].Equals("Terminate", StringComparison.OrdinalIgnoreCase))
        //                        terminatedVendors.Add(vendorCode);
        //                }
        //                else if (parts.Length == 3) // New Vendor: Vendor_{VendorCode}_{timestamp}
        //                {
        //                    vendorCode = parts[1];
        //                    newVendors.Add(vendorCode);
        //                }
        //            }
        //        }


        //        // Count unique vendors across all categories
        //        var allUniqueVendors = new HashSet<string>(newVendors, StringComparer.OrdinalIgnoreCase);
        //        allUniqueVendors.UnionWith(updatedVendors);
        //        allUniqueVendors.UnionWith(terminatedVendors);
        //        uniqueVendorCount = allUniqueVendors.Count;

        //        // Build final string
        //        List<string> finalOutput = new List<string>();

        //        if (newVendors.Any())
        //            finalOutput.Add("VM Create:" + Environment.NewLine + string.Join(Environment.NewLine, newVendors));

        //        if (updatedVendors.Any())
        //            finalOutput.Add("VM Update:" + Environment.NewLine + string.Join(Environment.NewLine, updatedVendors));

        //        if (terminatedVendors.Any())
        //            finalOutput.Add("VM Terminate:" + Environment.NewLine + string.Join(Environment.NewLine, terminatedVendors));

        //        fileNames = finalOutput.Any() ? string.Join(" | ", finalOutput) : "No matching files";
        //    }
        //    else
        //    {
        //        fileNames = "Folder not found";
        //    }

        //    DataRow row = dt.NewRow();
        //    row["Date"] = DateTime.Now.AddDays(-1).ToString("yyyy-MM-dd");
        //    row["TotalInterfaceFiles"] = uniqueVendorCount;
        //    row["Remarks"] = fileNames;

        //    dt.Rows.Add(row);

        //    return dt;
        //}

        //static DataTable GetVendorData()
        //{
        //    DataTable dt = new DataTable();
        //    dt.Columns.Add("Date");
        //    dt.Columns.Add("TotalInterfaceFiles");
        //    dt.Columns.Add("Remarks");

        //    string basePath = ConfigurationManager.AppSettings["VendorInboundFolderPath"];

        //    string yesterday = ConfigurationManager.AppSettings["DateFolderPath"];

        //    if (string.IsNullOrWhiteSpace(yesterday))
        //    {
        //        yesterday = DateTime.Now.AddDays(-1).ToString("yyyyMMdd");
        //    }

        //    string fullPath = Path.Combine(basePath, yesterday);

        //    int uniqueVendorCount = 0;
        //    string fileNames = "";

        //    if (Directory.Exists(fullPath))
        //    {
        //        var files = Directory.GetFiles(fullPath);

        //        // Store VendorCode + Timestamp
        //        var newVendors = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        //        var updatedVendors = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        //        var terminatedVendors = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        //        foreach (var file in files)
        //        {
        //            string fileName = Path.GetFileName(file);

        //            if (fileName.StartsWith("Vendor", StringComparison.OrdinalIgnoreCase))
        //            {
        //                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(fileName);
        //                string[] parts = fileNameWithoutExt.Split('_');

        //                string vendorCode = "";
        //                string timestampRaw = "";
        //                string formattedTimestamp = "";

        //                // Extract timestamp (last part always)
        //                if (parts.Length >= 3)
        //                {
        //                    timestampRaw = parts[parts.Length - 1];

        //                    DateTime ts;
        //                    if (DateTime.TryParseExact(timestampRaw, "yyyyMMddHHmmssfff",
        //                        null, System.Globalization.DateTimeStyles.None, out ts))
        //                    {
        //                        formattedTimestamp = ts.ToString("yyyy-MM-dd HH:mm:ss");
        //                    }
        //                    else if (DateTime.TryParseExact(timestampRaw, "yyyyMMddHHmmss",
        //                        null, System.Globalization.DateTimeStyles.None, out ts))
        //                    {
        //                        formattedTimestamp = ts.ToString("yyyy-MM-dd HH:mm:ss");
        //                    }
        //                    else
        //                    {
        //                        formattedTimestamp = timestampRaw; // fallback
        //                    }
        //                }

        //                if (parts.Length == 4) // Update / Terminate
        //                {
        //                    vendorCode = parts[2];
        //                    string value = vendorCode + " - " + formattedTimestamp;

        //                    if (parts[1].Equals("Update", StringComparison.OrdinalIgnoreCase))
        //                        updatedVendors.Add(value);
        //                    else if (parts[1].Equals("Terminate", StringComparison.OrdinalIgnoreCase))
        //                        terminatedVendors.Add(value);
        //                }
        //                else if (parts.Length == 3) // New Vendor
        //                {
        //                    vendorCode = parts[1];
        //                    string value = vendorCode + " - " + formattedTimestamp;

        //                    newVendors.Add(value);
        //                }
        //            }
        //        }

        //        // Unique vendor count (based on vendor code only)
        //        var allUniqueVendorCodes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        //        foreach (var v in newVendors)
        //            allUniqueVendorCodes.Add(v.Split('-')[0].Trim());

        //        foreach (var v in updatedVendors)
        //            allUniqueVendorCodes.Add(v.Split('-')[0].Trim());

        //        foreach (var v in terminatedVendors)
        //            allUniqueVendorCodes.Add(v.Split('-')[0].Trim());

        //        uniqueVendorCount = allUniqueVendorCodes.Count;

        //        // Build output
        //        List<string> finalOutput = new List<string>();

        //        if (newVendors.Any())
        //            finalOutput.Add("VM Create:" + Environment.NewLine + string.Join(Environment.NewLine, newVendors));

        //        if (updatedVendors.Any())
        //            finalOutput.Add("VM Update:" + Environment.NewLine + string.Join(Environment.NewLine, updatedVendors));

        //        if (terminatedVendors.Any())
        //            finalOutput.Add("VM Terminate:" + Environment.NewLine + string.Join(Environment.NewLine, terminatedVendors));

        //        fileNames = finalOutput.Any() ? string.Join(" | ", finalOutput) : "No matching files";
        //    }
        //    else
        //    {
        //        fileNames = "Folder not found";
        //    }

        //    DataRow row = dt.NewRow();
        //    row["Date"] = DateTime.Now.AddDays(-1).ToString("yyyy-MM-dd");
        //    row["TotalInterfaceFiles"] = uniqueVendorCount;
        //    row["Remarks"] = fileNames;

        //    dt.Rows.Add(row);

        //    return dt;
        //}

        static DataTable GetVendorData()
        {
            DataTable dt = new DataTable();
            dt.Columns.Add("Timestamp");
            dt.Columns.Add("FileName");
            dt.Columns.Add("VendorCode");

            string basePath = ConfigurationManager.AppSettings["VendorInboundFolderPath"];
            string yesterday = ConfigurationManager.AppSettings["DateFolderPath"];

            if (string.IsNullOrWhiteSpace(yesterday))
            {
                yesterday = DateTime.Now.AddDays(-1).ToString("yyyyMMdd");
            }

            string fullPath = Path.Combine(basePath, yesterday);

            if (Directory.Exists(fullPath))
            {
                var files = Directory.GetFiles(fullPath);

                foreach (var file in files)
                {
                    string fileName = Path.GetFileName(file);

                    if (!fileName.StartsWith("Vendor", StringComparison.OrdinalIgnoreCase))
                        continue;

                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(fileName);
                    string[] parts = fileNameWithoutExt.Split('_');

                    string vendorCode = "";
                    string timestampRaw = "";
                    string formattedTimestamp = "";

                    // Extract timestamp (last part)
                    if (parts.Length >= 3)
                    {
                        timestampRaw = parts[parts.Length - 1];

                        DateTime ts;
                        if (DateTime.TryParseExact(timestampRaw, "yyyyMMddHHmmssfff",
                            null, System.Globalization.DateTimeStyles.None, out ts))
                        {
                            formattedTimestamp = ts.ToString("yyyy-MM-dd HH:mm:ss");
                        }
                        else if (DateTime.TryParseExact(timestampRaw, "yyyyMMddHHmmss",
                            null, System.Globalization.DateTimeStyles.None, out ts))
                        {
                            formattedTimestamp = ts.ToString("yyyy-MM-dd HH:mm:ss");
                        }
                        else
                        {
                            formattedTimestamp = timestampRaw; // fallback
                        }
                    }

                    // Extract vendor code
                    if (parts.Length == 4) // Vendor_Update_XXX_timestamp
                    {
                        vendorCode = parts[2];
                    }
                    else if (parts.Length == 3) // Vendor_XXX_timestamp
                    {
                        vendorCode = parts[1];
                    }

                    // Add row
                    DataRow row = dt.NewRow();
                    row["Timestamp"] = formattedTimestamp;
                    row["FileName"] = fileName;
                    row["VendorCode"] = vendorCode;

                    dt.Rows.Add(row);
                }
            }
            else
            {
                // Optional: add a row indicating folder not found
                DataRow row = dt.NewRow();
                row["Timestamp"] = "";
                row["FileName"] = "No files found";
                row["VendorCode"] = "";
                dt.Rows.Add(row);
            }

            return dt;
        }

        static DataTable GetVendorResponseData()
        {
            DataTable dt = new DataTable();
            dt.Columns.Add("Timestamp");
            dt.Columns.Add("FileName");
            dt.Columns.Add("VendorCode");
            dt.Columns.Add("Message");

            string basePath = ConfigurationManager.AppSettings["VendorResponseFolderPath"];

            string yesterday = ConfigurationManager.AppSettings["DateFolderPath"];
            if (string.IsNullOrWhiteSpace(yesterday))
                yesterday = DateTime.Now.AddDays(-1).ToString("yyyyMMdd");

            string fullPath = Path.Combine(basePath, yesterday);

            if (!Directory.Exists(fullPath))
            {
                DataRow row = dt.NewRow();
                row["Timestamp"] = "";
                row["FileName"] = "No files found";
                row["VendorCode"] = "";
                row["Message"] = "";
                dt.Rows.Add(row);
                return dt;
            }

            var files = Directory.GetFiles(fullPath);

            foreach (var file in files)
            {
                string fileName = Path.GetFileName(file);
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(file);

                if (string.IsNullOrWhiteSpace(fileNameWithoutExt))
                    continue;

                // VendorCode = before first "_"
                string vendorCode = fileNameWithoutExt.Contains("_")
                    ? fileNameWithoutExt.Split('_')[0]
                    : fileNameWithoutExt;

                // File system timestamp
                DateTime fileDate = File.GetLastWriteTime(file);

                // Extract timestamp from filename (last part)
                DateTime fileNameDate = DateTime.MinValue;
                bool isFileNameDateValid = false;

                string[] parts = fileNameWithoutExt.Split('_');
                if (parts.Length >= 2)
                {
                    string timestampRaw = parts[parts.Length - 1];

                    if (DateTime.TryParseExact(timestampRaw, "yyyyMMddHHmmssfff",
                        null, System.Globalization.DateTimeStyles.None, out fileNameDate))
                    {
                        isFileNameDateValid = true;
                    }
                    else if (DateTime.TryParseExact(timestampRaw, "yyyyMMddHHmmss",
                        null, System.Globalization.DateTimeStyles.None, out fileNameDate))
                    {
                        isFileNameDateValid = true;
                    }
                }

                // Final timestamp logic
                DateTime finalDate = fileDate;

                if (isFileNameDateValid && fileDate < fileNameDate)
                {
                    finalDate = fileNameDate;
                }

                string formattedTimestamp = finalDate.ToString("yyyy-MM-dd HH:mm:ss");

                // Extract message from XML
                string message = "";

                try
                {
                    var xml = XDocument.Load(file);

                    message = xml.Root?
                                 .Element("_message_")?
                                 .Value?
                                 .Trim();

                    if (string.IsNullOrWhiteSpace(message))
                        message = "No message found";
                }
                catch
                {
                    message = "Invalid XML / Read error";
                }

                // Add row
                DataRow row = dt.NewRow();
                row["Timestamp"] = formattedTimestamp;
                row["FileName"] = fileName;
                row["VendorCode"] = vendorCode;
                row["Message"] = message;

                dt.Rows.Add(row);
            }

            if (dt.Rows.Count == 0)
            {
                DataRow row = dt.NewRow();
                row["Timestamp"] = "";
                row["FileName"] = "No matching files";
                row["VendorCode"] = "";
                row["Message"] = "";
                dt.Rows.Add(row);
            }

            return dt;
        }

        //static DataTable GetVendorResponseData()
        //{
        //    DataTable dt = new DataTable();
        //    dt.Columns.Add("Date"); // Will store latest file datetime per vendor
        //    dt.Columns.Add("TotalInterfaceFiles");
        //    dt.Columns.Add("Remarks");

        //    string basePath = ConfigurationManager.AppSettings["VendorResponseFolderPath"];

        //    string yesterday = ConfigurationManager.AppSettings["DateFolderPath"];
        //    if (string.IsNullOrWhiteSpace(yesterday))
        //        yesterday = DateTime.Now.AddDays(-1).ToString("yyyyMMdd");

        //    string fullPath = Path.Combine(basePath, yesterday);

        //    if (!Directory.Exists(fullPath))
        //    {
        //        DataRow row = dt.NewRow();
        //        row["Date"] = DateTime.Now.AddDays(-1).ToString("yyyy-MM-dd");
        //        row["TotalInterfaceFiles"] = 0;
        //        row["Remarks"] = "Folder not found";
        //        dt.Rows.Add(row);
        //        return dt;
        //    }

        //    var files = Directory.GetFiles(fullPath);

        //    // Vendor → Unique Messages
        //    var vendorMessages = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);

        //    // Vendor → Latest File DateTime
        //    var vendorLatestDate = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);

        //    foreach (var file in files)
        //    {
        //        string fileName = Path.GetFileNameWithoutExtension(file);

        //        if (string.IsNullOrWhiteSpace(fileName))
        //            continue;

        //        string vendorCode = fileName.Contains("_")
        //            ? fileName.Split('_')[0]
        //            : fileName;

        //        if (string.IsNullOrWhiteSpace(vendorCode))
        //            continue;

        //        // Get file received time
        //        DateTime fileDate = File.GetLastWriteTime(file);

        //        if (!vendorLatestDate.ContainsKey(vendorCode) || fileDate > vendorLatestDate[vendorCode])
        //            vendorLatestDate[vendorCode] = fileDate;

        //        // Extract message from XML
        //        string message = "";

        //        try
        //        {
        //            var xml = XDocument.Load(file);

        //            message = xml.Root?
        //                         .Element("_message_")?
        //                         .Value?
        //                         .Trim();

        //            if (string.IsNullOrWhiteSpace(message))
        //                message = "No message found";
        //        }
        //        catch
        //        {
        //            message = "Invalid XML / Read error";
        //        }

        //        if (!vendorMessages.ContainsKey(vendorCode))
        //            vendorMessages[vendorCode] = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        //        vendorMessages[vendorCode].Add(message);
        //    }

        //    int totalVendors = vendorMessages.Count;

        //    if (totalVendors == 0)
        //    {
        //        DataRow row = dt.NewRow();
        //        row["Date"] = DateTime.Now.AddDays(-1).ToString("yyyy-MM-dd");
        //        row["TotalInterfaceFiles"] = 0;
        //        row["Remarks"] = "No matching files";
        //        dt.Rows.Add(row);
        //        return dt;
        //    }

        //    // Create one row per vendor
        //    foreach (var kvp in vendorMessages.OrderBy(x => x.Key))
        //    {
        //        string vendor = kvp.Key;
        //        var messages = kvp.Value;

        //        string combinedMessages = string.Join(Environment.NewLine + "  ", messages);

        //        DataRow row = dt.NewRow();
        //        row["Date"] = vendorLatestDate.ContainsKey(vendor)
        //            ? vendorLatestDate[vendor].ToString("yyyy-MM-dd HH:mm:ss")
        //            : "";
        //        row["TotalInterfaceFiles"] = totalVendors;
        //        row["Remarks"] = $"{vendor} - {combinedMessages}";

        //        dt.Rows.Add(row);
        //    }

        //    return dt;
        //}

        //static DataTable GetVendorResponseData()
        //{
        //    DataTable dt = new DataTable();
        //    dt.Columns.Add("Date");
        //    dt.Columns.Add("TotalInterfaceFiles");
        //    dt.Columns.Add("Remarks");

        //    string basePath = ConfigurationManager.AppSettings["VendorResponseFolderPath"];

        //    // Step 1: Get yesterday's folder
        //    string yesterday = ConfigurationManager.AppSettings["DateFolderPath"];
        //    if (string.IsNullOrWhiteSpace(yesterday))
        //        yesterday = DateTime.Now.AddDays(-1).ToString("yyyyMMdd");

        //    string fullPath = Path.Combine(basePath, yesterday);

        //    string fileNames = "";
        //    int uniqueVendorCount = 0;

        //    if (Directory.Exists(fullPath))
        //    {
        //        var files = Directory.GetFiles(fullPath);

        //        // Use HashSet to store unique vendor codes
        //        var uniqueVendors = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        //        foreach (var file in files)
        //        {
        //            string fileName = Path.GetFileNameWithoutExtension(file);
        //            if (!string.IsNullOrWhiteSpace(fileName))
        //            {
        //                // VendorCode is everything before first "_"
        //                string vendorCode = fileName.Split('_')[0];
        //                if (!string.IsNullOrWhiteSpace(vendorCode))
        //                    uniqueVendors.Add(vendorCode);
        //            }
        //        }

        //        uniqueVendorCount = uniqueVendors.Count;

        //        // Build Remarks string
        //        if (uniqueVendors.Any())
        //            fileNames = string.Join(Environment.NewLine, uniqueVendors.OrderBy(x => x));
        //        else
        //            fileNames = "No matching files";
        //    }
        //    else
        //    {
        //        fileNames = "Folder not found";
        //    }

        //    DataRow row = dt.NewRow();
        //    row["Date"] = DateTime.Now.AddDays(-1).ToString("yyyy-MM-dd");
        //    row["TotalInterfaceFiles"] = uniqueVendorCount;
        //    row["Remarks"] = fileNames;

        //    dt.Rows.Add(row);

        //    return dt;
        //}

        static void SendEmailWithAttachment(string attachmentPath)
        {
            try
            {
                var yesterdaydate = DateTime.Now.AddDays(-1).ToString("dd-MMM-yyyy", System.Globalization.CultureInfo.InvariantCulture);

                var fromEmail = System.Configuration.ConfigurationManager.AppSettings["FromEmail"];
                var smtpHost = System.Configuration.ConfigurationManager.AppSettings["ServerHost"];
                var smtpPort = 25; // or 465/25 depending on your server

                using (MailMessage mail = new MailMessage())
                {
                    String Toaddressees = ConfigurationManager.AppSettings["ToEmail"] ?? "";
                    foreach (string ToEmail in Toaddressees.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        mail.To.Add(new MailAddress(ToEmail.Trim()));
                    }

                    String CCaddressees = ConfigurationManager.AppSettings["MailCc"] ?? "";
                    foreach (string ccEmail in CCaddressees.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        mail.CC.Add(new MailAddress(ccEmail.Trim()));
                    }

                    mail.From = new MailAddress(fromEmail);
                    mail.Subject = "Report of Interface log summary as of Date: " + yesterdaydate;
                    mail.Body = "Please find attached Report of Interface log summary as of Date: " + yesterdaydate + "<br/>";
                    mail.IsBodyHtml = true;
                    //String addressees = System.Configuration.ConfigurationManager.AppSettings["ToEmail"];
                    //String[] addr = addressees.Split(',');
                    //foreach (string MultiEmailId in addr)
                    //{
                    //    mail.To.Add(new MailAddress(MultiEmailId));
                    //}

                    if (!string.IsNullOrEmpty(attachmentPath) && File.Exists(attachmentPath))
                    {
                        mail.Attachments.Add(new Attachment(attachmentPath));
                    }

                    using (SmtpClient smtp = new SmtpClient(smtpHost, smtpPort))
                    {
                        //smtp.Credentials = new NetworkCredential(fromEmail, fromPassword);
                        //smtp.EnableSsl = true;
                        smtp.Send(mail);
                    }
                }

                LogError("Email sent successfully.");
            }
            catch (Exception ex)
            {
                LogError("Error sending email: " + ex.ToString());
            }
        }
    }
}
