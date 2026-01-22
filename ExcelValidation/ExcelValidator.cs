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

                    ExportToExcel(expiredFulfillmentIssues, data,
                        Path.Combine(outputFolder, "Expired_Fulfillment_Issues.xlsx"));

                    ExportToExcel(fulfillmentAmountZero, data,
                        Path.Combine(outputFolder, "Fulfillment_AmountZero.xlsx"));

                    ExportToExcel(expiredWrongStage, data,
                        Path.Combine(outputFolder, "Expired_WrongStage.xlsx"));

                    ExportErrors(errorList,
                        Path.Combine(outputFolder, "Validation_Errors.xlsx"));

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
            {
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

        // ---------------- Data Helpers ----------------

        private static bool IsExpired(DataRow r, DateTime today)
        {
            if (DateTime.TryParse(r["Opportunity Expiration Date"]?.ToString(), out var dt))
                return dt.Date < today;

            return false;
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
            string filePath)
        {
            if (!rows.Any())
                return;

            var exportTable = schema.Clone();
            foreach (var row in rows)
                exportTable.ImportRow(row);

            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add(exportTable, "Result");

            ApplyExcelStyling(ws);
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
            headerRange.Style.Fill.BackgroundColor = XLColor.Blue;
            headerRange.Style.Font.FontColor = XLColor.White;
            headerRange.Style.Font.Bold = true;
            headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;

            var dataRange = ws.Range(2, 1, lastRow, lastColumn);
            dataRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;

            var fullRange = ws.Range(1, 1, lastRow, lastColumn);
            fullRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            fullRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

            ws.Columns().AdjustToContents();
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
