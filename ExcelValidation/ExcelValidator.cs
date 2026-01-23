using ClosedXML.Excel;
using Microsoft.Extensions.Logging;
using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;
using System.Data;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace ExcelValidation
{
    public interface IOpportunityValidator
    {
        Task<ValidationResult> ValidateAsync(
            string inputFile,
            string outputFolder,
            DateTime ExpiryDate,
            ILogger logger,
            CancellationToken cancellationToken = default);
    }
    #region MyRegion

    #endregion
    public sealed class OpportunityValidator : IOpportunityValidator
    {
        public async Task<ValidationResult> ValidateAsync(
            string inputFile,
            string outputFolder,
            DateTime ExpiryDate,
            ILogger logger,
            CancellationToken cancellationToken = default)
        {
            // __define-ocg__ Excel Validation Processor DLL

            return await Task.Run(() =>
            {
                try
                {
                    logger.LogInformation("Validation started.");

                    cancellationToken.ThrowIfCancellationRequested();

                    ValidateInputs(inputFile, outputFolder);
                    DeleteExistingExcelFiles(outputFolder, logger);
                    using var workbook = new XLWorkbook(inputFile);
                    var sheet = workbook.Worksheet(1);

                    if (sheet == null || sheet.RangeUsed() == null)
                        throw new InvalidDataException("Excel file has no usable data.");

                    var table = sheet.RangeUsed().AsTable();
                    var data = table.AsNativeDataTable();

                    ValidateRequiredColumns(data);

                    DateTime today = ExpiryDate;
                    IEnumerable<DataRow> rows = data.AsEnumerable();

                    var errorList = new List<ValidationError>();

                    // ================= Row Parsing Validation =================
                    int excelRowOffset = 1; // header
                    int rowIndex = 0;

                    foreach (var row in rows)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        rowIndex++;

                        ValidateRow(row, rowIndex + excelRowOffset, errorList);
                    }

                    // ================= Condition Filters =================
                    var expiredFulfillmentIssues = rows.Where(r =>
    GetString(r, "Stage").Equals("Fulfillment", StringComparison.OrdinalIgnoreCase) &&   // ✅ NEW
    IsExpired(r, today)
).ToList();


                    var fulfillmentAmountZero = rows.Where(r =>
                        GetString(r, "Stage")
                            .Equals("Fulfillment", StringComparison.OrdinalIgnoreCase) &&
                        GetDecimal(r, "Amount Won") == 0
                    ).ToList();

                    string[] invalidStages =
                    {
                            "Submitted",
                            "Planning",
                            "Ready for Submission",
                            "Review/Approval",
                            "Initial"
                    };

                    var expiredWrongStage = rows.Where(r =>
                        IsExpired(r, today) &&
                        invalidStages.Contains(GetString(r, "Stage"),
                            StringComparer.OrdinalIgnoreCase)
                    ).ToList();

                    // ================= Export =================
                    Directory.CreateDirectory(outputFolder);

                    ExportToExcel(
     expiredFulfillmentIssues,
     data,
     Path.Combine(outputFolder, "Opportunity_Expiration_date_passed_but_are_in_Fulfillment_stage.xlsx"),
     XLColor.LightYellow);


                    ExportToExcel(  
       fulfillmentAmountZero,
       data,
       Path.Combine(outputFolder, "Opportunity_are_in_Fulfillment_Stage.xlsx"),
       XLColor.LightGreen);
                    ExportToExcel(
                        expiredWrongStage,
                        data,
                        Path.Combine(outputFolder, "Opportunity_Expiration_date_is_passed.xlsx"),
                        XLColor.LightSalmon);   // closest light orange in ClosedXML


                    ExportErrors(errorList,
                        Path.Combine(outputFolder, "Validation_Errors.xlsx"));
                    // ================= Market-wise Single File Export (APPEND) =================

                    string marketsRoot = Path.Combine(outputFolder, "Markets");
                    Directory.CreateDirectory(marketsRoot);

                    var markets = rows
                        .Select(r => GetString(r, "Market"))
                        .Where(m => !string.IsNullOrWhiteSpace(m))
                        .Distinct(StringComparer.OrdinalIgnoreCase)
                        .ToList();

                    foreach (var market in markets)
                    {
                        cancellationToken.ThrowIfCancellationRequested();

                        var marketRows = rows.Where(r =>
                            GetString(r, "Market")
                                .Equals(market, StringComparison.OrdinalIgnoreCase))
                            .ToList();

                        if (!marketRows.Any())
                            continue;

                        string marketFile =
                            Path.Combine(marketsRoot, $"{SanitizeFileName(market)}_Cleanup Data.xlsx");

                        // --- Apply SAME 3 conditions but per market ---
                        var mExpiredFulfillment = marketRows.Where(r =>
                            GetString(r, "Stage")
                                .Equals("Fulfillment", StringComparison.OrdinalIgnoreCase) &&
                            IsExpired(r, today)
                        ).ToList();

                        var mAmountZero = marketRows.Where(r =>
                            GetString(r, "Stage")
                                .Equals("Fulfillment", StringComparison.OrdinalIgnoreCase) &&
                            GetDecimal(r, "Amount Won") == 0
                        ).ToList();

                        var mWrongStage = marketRows.Where(r =>
                            IsExpired(r, today) &&
                            invalidStages.Contains(GetString(r, "Stage"),
                                StringComparer.OrdinalIgnoreCase)
                        ).ToList();

                        // --- Combine into ONE table ---
                        var combinedTable = BuildCombinedMarketTable(
                            data,
                            mExpiredFulfillment,
                            mAmountZero,
                            mWrongStage);

                        if (combinedTable.Rows.Count == 0)
                            continue;

                        using var wb = new XLWorkbook();
                        var ws = wb.Worksheets.Add(combinedTable, "Cleanup Data");
                        
                        ApplyExcelStyling(ws);
                        ApplyMarketValidationColors(ws);
                        AddLegendSheet(wb,combinedTable);
                        wb.SaveAs(marketFile);

                        logger.LogInformation($"Market file generated: {marketFile}");
                    }

                    logger.LogInformation("Validation completed successfully.");

                    return new ValidationResult
                    {
                        ExpiredFulfillmentIssuesCount = expiredFulfillmentIssues.Count,
                        FulfillmentAmountZeroCount = fulfillmentAmountZero.Count,
                        ExpiredWrongStageCount = expiredWrongStage.Count,
                        ErrorCount = errorList.Count
                    };
                }
                catch (OperationCanceledException)
                {
                    logger.LogWarning("Validation cancelled.");
                    throw;
                }
                catch (Exception ex)
                {
                    logger.LogError(ex, "Validation failed.");
                    throw new ApplicationException("Excel validation failed.", ex);
                }

            }, cancellationToken);
        }

        private static void AddLegendSheet(
           XLWorkbook wb,
           DataTable combinedTable)
        {
            if (!combinedTable.Columns.Contains("ValidationType"))
                return;

            var validationTypes = combinedTable.AsEnumerable()
                .Select(r => r["ValidationType"]?.ToString())
                .Where(v => !string.IsNullOrWhiteSpace(v))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            if (!validationTypes.Any())
                return;

            var ws = wb.Worksheets.Add("Concern Area");

            // Header
            ws.Cell(1, 1).Value = "Condition";
            ws.Cell(1, 2).Value = "Description";

            var headerRange = ws.Range(1, 1, 1, 2);
            headerRange.Style.Fill.BackgroundColor = XLColor.DarkBlue;
            headerRange.Style.Font.FontColor = XLColor.White;
            headerRange.Style.Font.Bold = true;
            headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;

            int row = 2;

            foreach (var type in validationTypes)
            {
                string description;
                XLColor rowColor;

                switch (type)
                {
                    case "Opportunity_Expiration_date_passed_but_are_in_Fulfillment_stage":

                        var matchedRules = new List<string>();

                        var fulfillmentRows = combinedTable.AsEnumerable()
                            .Where(r => r["ValidationType"]?.ToString()
                                == "Opportunity_Expiration_date_passed_but_are_in_Fulfillment_stage")
                            .ToList();

                        if (fulfillmentRows.Any(r => GetDecimal(r, "% Fulfillment (Revenue)") == 0))
                            matchedRules.Add("% Fulfillment (Revenue) = 0");

                        if (fulfillmentRows.Any(r => GetDecimal(r, "Amount Won") == 0))
                            matchedRules.Add("Amount Won = 0");

                        if (fulfillmentRows.Any(r => GetDecimal(r, "% Fulfillment (Revenue)") > 100))
                            matchedRules.Add("% Fulfillment (Revenue) > 100");

                        if (fulfillmentRows.Any(r => GetInt(r, "Opportunity Duration in Months") == 0))
                            matchedRules.Add("Opportunity Duration in Months = 0");

                        if (!matchedRules.Any())
                            continue;   // nothing matched → skip from concern area

                        description = "Matched Rules: " + string.Join(" | ", matchedRules);
                        rowColor = XLColor.LightYellow;
                        break;


                    case "Opportunity_are_in_Fulfillment_Stage":
                        description = "For few opportunity, Amount won = 0 → Should be closed";
                        rowColor = XLColor.LightGreen;
                        break;

                    case "Opportunity_Expiration_date_is_passed":

                        // 🔥 Dynamic Stage extraction only for this condition
                        var stages = combinedTable.AsEnumerable()
                            .Where(r => r["ValidationType"]?.ToString()
                                == "Opportunity_Expiration_date_is_passed")
                            .Select(r => r["Stage"]?.ToString())
                            .Where(s => !string.IsNullOrWhiteSpace(s))
                            .Distinct(StringComparer.OrdinalIgnoreCase)
                            .OrderBy(s => s)
                            .ToList();

                        string stageText = stages.Any()
                            ? string.Join(", ", stages)
                            : "N/A";

                        description = $"Still in stages: {stageText}";
                        rowColor = XLColor.LightSalmon;
                        break;

                    default:
                        continue;
                }

                ws.Cell(row, 1).Value = type.Replace("_", " ");
                ws.Cell(row, 2).Value = description;

                // Apply row color
                ws.Range(row, 1, row, 2).Style.Fill.BackgroundColor = rowColor;

                row++;
            }

            // Borders
            var fullRange = ws.Range(1, 1, row - 1, 2);
            fullRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            fullRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

            ws.Columns().AdjustToContents();
        }




        // ---------------- Validation ----------------

        private static void ValidateInputs(string inputFile, string outputFolder)
        {
            if (string.IsNullOrWhiteSpace(inputFile))
                throw new ArgumentException("Input file path cannot be empty.");

            if (!File.Exists(inputFile))
                throw new FileNotFoundException("Excel input file not found.", inputFile);

            if (string.IsNullOrWhiteSpace(outputFolder))
                throw new ArgumentException("Output folder path cannot be empty.");
        }

        private static void ValidateRequiredColumns(DataTable table)
        {
            string[] required =
            {       "Market",
                    "Opportunity Expiration Date",
                    "% Fulfillment (Revenue)",
                    "Amount Won",
                    "Opportunity Duration in Months",
                    "Stage"
                };

            foreach (var col in required)
            {
                if (!table.Columns.Contains(col))
                    throw new InvalidDataException($"Missing required column: {col}");
            }
        }

        private static void ValidateRow(
            DataRow row,
            int excelRowNumber,
            List<ValidationError> errors)
        {
            ValidateDecimal(row, "% Fulfillment (Revenue)", excelRowNumber, errors);
            ValidateDecimal(row, "Amount Won", excelRowNumber, errors);
            ValidateInt(row, "Opportunity Duration in Months", excelRowNumber, errors);
            ValidateDate(row, "Opportunity Expiration Date", excelRowNumber, errors);
        }

        private static void ValidateDecimal(
            DataRow row,
            string column,
            int rowNumber,
            List<ValidationError> errors)
        {
            if (!decimal.TryParse(row[column]?.ToString(), out _))
            {
                errors.Add(new ValidationError
                {
                    RowNumber = rowNumber,
                    Column = column,
                    Value = row[column]?.ToString(),
                    Error = "Invalid decimal value"
                });
            }
        }

        private static void ValidateInt(
            DataRow row,
            string column,
            int rowNumber,
            List<ValidationError> errors)
        {
            if (!int.TryParse(row[column]?.ToString(), out _))
            {
                errors.Add(new ValidationError
                {
                    RowNumber = rowNumber,
                    Column = column,
                    Value = row[column]?.ToString(),
                    Error = "Invalid integer value"
                });
            }
        }

        private static void ValidateDate(
            DataRow row,
            string column,
            int rowNumber,
            List<ValidationError> errors)
        {
            if (!DateTime.TryParse(row[column]?.ToString(), out _))
            {
                errors.Add(new ValidationError
                {
                    RowNumber = rowNumber,
                    Column = column,
                    Value = row[column]?.ToString(),
                    Error = "Invalid date value"
                });
            }
        }

        // ---------------- Data Helpers ----------------Ma

        private static bool IsExpired(DataRow r, DateTime today)
        {
            if (DateTime.TryParse(r["Opportunity Expiration Date"]?.ToString(), out var dt))
                return dt.Date < today;

            return false;
        }
        // __define-ocg__ Cleanup existing Excel output files
        private static void DeleteExistingExcelFiles(string outputFolder, ILogger logger)
        {
            var varOcg = true;

            if (!Directory.Exists(outputFolder))
                return;

            var files = Directory.GetFiles(outputFolder, "*.xlsx", SearchOption.AllDirectories);

            foreach (var file in files)
            {
                try
                {
                    File.Delete(file);
                    logger.LogInformation($"Deleted old file: {file}");
                }
                catch (Exception ex)
                {
                    logger.LogWarning(ex, $"Unable to delete file: {file}");
                }
            }
        }

        private static decimal GetDecimal(DataRow r, string column)
        {
            try
            {
                var raw = r[column]?.ToString()?.Trim();

                if (string.IsNullOrEmpty(raw))
                    return 0;

                // Remove percentage symbol if exists
                raw = raw.Replace("%", "");

                if (decimal.TryParse(raw,
                    System.Globalization.NumberStyles.Any,
                    System.Globalization.CultureInfo.InvariantCulture,
                    out var value))
                {
                    return value;
                }

                return 0;
            }
            catch
            {
                return 0;
            }
        }


        private static int GetInt(DataRow r, string column)
        {
            try
            {
                var raw = r[column]?.ToString()?.Trim();

                if (string.IsNullOrEmpty(raw))
                    return 0;

                if (decimal.TryParse(raw,
                    System.Globalization.NumberStyles.Any,
                    System.Globalization.CultureInfo.InvariantCulture,
                    out var decimalValue))
                {
                    // Business rule: partial month rounds UP
                    return (int)Math.Ceiling(decimalValue);
                }

                return 0;
            }
            catch
            {
                return 0;
            }
        }


        private static string GetString(DataRow r, string column)
        {
            return r[column]?.ToString()?.Trim() ?? string.Empty;
        }

        // ---------------- Excel Export ----------------

        private static void ExportToExcel(
      IEnumerable<DataRow> rows,
      DataTable schema,
      string filePath,
      XLColor? dataRowColor)
        {
            if (!rows.Any())
                return;

            var exportTable = schema.Clone();
            foreach (var row in rows)
                exportTable.ImportRow(row);

            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add(exportTable, "Result");

            ApplyExcelStyling(ws);
          

            var usedRange = ws.RangeUsed();
            if (usedRange != null && dataRowColor != null)
            {
                int lastRow = usedRange.LastRowUsed().RowNumber();
                int lastColumn = usedRange.LastColumnUsed().ColumnNumber();

                // Apply color only to DATA rows (skip header row)
                var dataRange = ws.Range(2, 1, lastRow, lastColumn);
                dataRange.Style.Fill.BackgroundColor = dataRowColor;
            }

            wb.SaveAs(filePath);
        }


        private static void ExportErrors(
            IEnumerable<ValidationError> errors,
            string filePath)
        {
            if (!errors.Any())
                return;

            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Errors");

            ws.Cell(1, 1).Value = "RowNumber";
            ws.Cell(1, 2).Value = "Column";
            ws.Cell(1, 3).Value = "Value";
            ws.Cell(1, 4).Value = "Error";

            int row = 2;
            foreach (var e in errors)
            {
                ws.Cell(row, 1).Value = e.RowNumber;
                ws.Cell(row, 2).Value = e.Column;
                ws.Cell(row, 3).Value = e.Value;
                ws.Cell(row, 4).Value = e.Error;
                row++;
            }

            ApplyExcelStyling(ws);
            
            wb.SaveAs(filePath);
        }

        private static void ApplyExcelStyling(IXLWorksheet ws)
        {
            var usedRange = ws.RangeUsed();
            if (usedRange == null)
                return;

            int lastRow = usedRange.LastRowUsed().RowNumber();
            int lastColumn = usedRange.LastColumnUsed().ColumnNumber();

            var headerRange = ws.Range(1, 1, 1, lastColumn);
            headerRange.Style.Fill.BackgroundColor = XLColor.DarkBlue;
            headerRange.Style.Font.FontColor = XLColor.White;
            headerRange.Style.Font.Bold = true;
            headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;

            var dataRange = ws.Range(2, 1, lastRow, lastColumn);
            dataRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;

            var fullRange = ws.Range(1, 1, lastRow, lastColumn);
            fullRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            fullRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

            // ================= Orange Highlight Columns =================
            string[] highlightColumns =
            {
        "Country Name",
        "Market",
        "Stage",
        "Net Revenue",
        "Amount Won",
        "% Fulfillment (Revenue)",
        "Opportunity Expiration Date",
        "Tender Extended End Date",
        "Opportunity Duration in Months",
        "Opportunity Extension Duration"
    };

            for (int col = 1; col <= lastColumn; col++)
            {
                string headerText = ws.Cell(1, col).GetString().Trim();

                if (highlightColumns.Contains(headerText, StringComparer.OrdinalIgnoreCase))
                {
                    var headerCell = ws.Cell(1, col);
                    headerCell.Style.Fill.BackgroundColor = XLColor.DarkOrange;
                    headerCell.Style.Font.FontColor = XLColor.White;   // keep readable
                    headerCell.Style.Font.Bold = true;
                }
            }

            ws.Columns().AdjustToContents();
        }

        private static DataTable BuildCombinedMarketTable(
    DataTable schema,
    IEnumerable<DataRow> expiredFulfillment,
    IEnumerable<DataRow> amountZero,
    IEnumerable<DataRow> wrongStage)
{
    var combined = schema.Clone();

    if (!combined.Columns.Contains("ValidationType"))
        combined.Columns.Add("ValidationType", typeof(string));

    void Append(IEnumerable<DataRow> rows, string tag)
    {
        foreach (var r in rows)
        {
            var newRow = combined.NewRow();

            foreach (DataColumn col in schema.Columns)
                newRow[col.ColumnName] = r[col.ColumnName];

            newRow["ValidationType"] = tag;
            combined.Rows.Add(newRow);
        }
    }

    Append(expiredFulfillment, "Opportunity_Expiration_date_passed_but_are_in_Fulfillment_stage");
    Append(amountZero, "Opportunity_are_in_Fulfillment_Stage");
    Append(wrongStage, "Opportunity_Expiration_date_is_passed");

    return combined;
}


        private static void ApplyMarketValidationColors(IXLWorksheet ws)
        {
            int lastRow = ws.LastRowUsed().RowNumber();
            int lastColumn = ws.LastColumnUsed().ColumnNumber();

            // Find ValidationType column index
            int validationTypeCol = -1;

            for (int col = 1; col <= lastColumn; col++)
            {
                string header = ws.Cell(1, col).GetString().Trim();

                if (header.Equals("ValidationType", StringComparison.OrdinalIgnoreCase))
                {
                    validationTypeCol = col;
                    break;
                }
            }

            if (validationTypeCol == -1)
                return;

            // Apply row colors based on ValidationType
            for (int row = 2; row <= lastRow; row++)
            {
                string validationType =
                    ws.Cell(row, validationTypeCol).GetString().Trim();

                XLColor? rowColor = validationType switch
                {
                    "Opportunity_Expiration_date_passed_but_are_in_Fulfillment_stage"
                        => XLColor.LightYellow,

                    "Opportunity_are_in_Fulfillment_Stage"
                        => XLColor.LightGreen,

                    "Opportunity_Expiration_date_is_passed"
                        => XLColor.LightSalmon,

                    _ => null
                };

                if (rowColor.HasValue)
                {
                    var rowRange = ws.Range(row, 1, row, lastColumn);
                    rowRange.Style.Fill.BackgroundColor = rowColor;
                }
            }
        }


        private static string SanitizeFileName(string name)
        {
            var varOcg = true; // __define-ocg__ preference

            foreach (char c in Path.GetInvalidFileNameChars())
                name = name.Replace(c, '_');

            return name.Trim();
        }





    }





    public sealed class ValidationError
    {
        public int RowNumber { get; set; }
        public string Column { get; set; } = "";
        public string Value { get; set; } = "";
        public string Error { get; set; } = "";
    }

    public class ValidationResult
    {
        public int ExpiredFulfillmentIssuesCount { get; set; }
        public int FulfillmentAmountZeroCount { get; set; }
        public int ExpiredWrongStageCount { get; set; }
        public int ErrorCount { get; set; }
    }
}
