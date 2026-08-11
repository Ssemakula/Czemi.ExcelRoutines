using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace Czemi.ExcelRoutines
{
    public static class ExcelWriter
    {
        /// <summary>
        /// Creates an empty Excel file with a single worksheet
        /// </summary>
        public static bool CreateEmptyExcelFile(string filename, string worksheetName = "Sheet1")
        {
            try
            {
                using (var workbook = new XLWorkbook())
                {
                    workbook.Worksheets.Add(worksheetName);
                    workbook.SaveAs(filename);
                    return true;
                }
            }
            catch
            {
                return false;
            }
        }

        public static bool WriteToExcel<T>(this List<T> items, string filename,
            bool includeHeader = true, string worksheetName = "Sheet1", bool autoSizeColumns = true)
        {
            if (items == null)
                throw new ArgumentNullException(nameof(items));

            if (string.IsNullOrWhiteSpace(filename))
                throw new ArgumentException("Filename cannot be null or empty", nameof(filename));

            // Ensure directory exists
            string directory = Path.GetDirectoryName(filename);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                Directory.CreateDirectory(directory);

            worksheetName = GetValidWorksheetName(worksheetName);

            try
            {
                using (var workbook = new XLWorkbook())
                {
                    string sheetName = string.IsNullOrWhiteSpace(worksheetName) ? "Sheet1" : worksheetName;
                    var worksheet = workbook.Worksheets.Add(sheetName);

                    var properties = typeof(T).GetProperties(
                        System.Reflection.BindingFlags.Public |
                        System.Reflection.BindingFlags.Instance);

                    if (properties.Length == 0)
                        return false;

                    int currentRow = 1;

                    // Write header row
                    if (includeHeader)
                    {
                        for (int col = 0; col < properties.Length; col++)
                        {
                            var cell = worksheet.Cell(currentRow, col + 1);
                            cell.Value = properties[col].Name;
                            cell.Style.Font.Bold = true;
                            cell.Style.Fill.BackgroundColor = XLColor.LightGray;
                            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        }

                        worksheet.Range(1, 1, 1, properties.Length).SetAutoFilter();
                        currentRow++;
                    }

                    // Write data rows
                    foreach (var item in items)
                    {
                        for (int col = 0; col < properties.Length; col++)
                        {
                            var cell = worksheet.Cell(currentRow, col + 1);
                            var value = properties[col].GetValue(item);

                            SetCellValueWithFormatting(cell, value, properties[col].PropertyType);
                        }
                        currentRow++;
                    }

                    // Auto-size columns
                    if (autoSizeColumns && properties.Length > 0)
                        worksheet.Columns(1, properties.Length).AdjustToContents();

                    workbook.SaveAs(filename);
                    return true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error saving List<T> to Excel: {ex.Message}");
                return false;
            }
        }

        // Overload with specific properties to include
        public static bool WriteToExcel<T>(this List<T> items, string filename,
            string[] propertyNames, bool includeHeader = true, string worksheetName = "Sheet1", bool autoSizeColumns = true)
        {
            if (items == null)
                throw new ArgumentNullException(nameof(items));

            if (propertyNames == null || propertyNames.Length == 0)
                return items.WriteToExcel(filename, includeHeader, worksheetName);

            if (string.IsNullOrWhiteSpace(filename))
                throw new ArgumentException("Filename cannot be null or empty", nameof(filename));

            string directory = Path.GetDirectoryName(filename);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                Directory.CreateDirectory(directory);

            worksheetName = GetValidWorksheetName(worksheetName);

            try
            {
                using (var workbook = new XLWorkbook())
                {
                    string sheetName = string.IsNullOrWhiteSpace(worksheetName) ? "Sheet1" : worksheetName;
                    var worksheet = workbook.Worksheets.Add(sheetName);

                    var allProperties = typeof(T).GetProperties(
                        System.Reflection.BindingFlags.Public |
                        System.Reflection.BindingFlags.Instance);

                    // Filter to only requested properties
                    var properties = allProperties
                        .Where(p => propertyNames.Contains(p.Name, StringComparer.OrdinalIgnoreCase))
                        .ToArray();

                    if (properties.Length == 0)
                        throw new ArgumentException("None of the specified properties exist on type " + typeof(T).Name);

                    int currentRow = 1;

                    // Write header row
                    if (includeHeader)
                    {
                        for (int col = 0; col < properties.Length; col++)
                        {
                            var cell = worksheet.Cell(currentRow, col + 1);
                            cell.Value = properties[col].Name;
                            cell.Style.Font.Bold = true;
                            cell.Style.Fill.BackgroundColor = XLColor.LightGray;
                            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        }

                        worksheet.Range(1, 1, 1, properties.Length).SetAutoFilter();
                        currentRow++;
                    }

                    // Write data rows
                    foreach (var item in items)
                    {
                        for (int col = 0; col < properties.Length; col++)
                        {
                            var cell = worksheet.Cell(currentRow, col + 1);
                            var value = properties[col].GetValue(item);

                            SetCellValueWithFormatting(cell, value, properties[col].PropertyType);
                        }
                        currentRow++;
                    }

                    // Auto-size columns
                    if (autoSizeColumns && properties.Length > 0)
                        worksheet.Columns(1, properties.Length).AdjustToContents();

                    workbook.SaveAs(filename);
                    return true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error saving List<T> to Excel: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Sets cell value with appropriate Excel formatting based on data type
        /// </summary>
        private static void SetCellValueWithFormatting(IXLCell cell, object value, Type dataType)
        {
            if (value == null || value == DBNull.Value)
            {
                cell.Value = string.Empty;
                return;
            }

            try
            {
                // Handle different data types with appropriate Excel formatting
                switch (value)
                {
                    case DateTime dateTime:
                        cell.Value = dateTime;
                        cell.Style.DateFormat.Format = GetDateTimeFormat(dateTime);
                        break;

                    case TimeSpan timeSpan:
                        cell.Value = timeSpan;
                        cell.Style.NumberFormat.Format = "hh:mm:ss";
                        break;

                    case decimal decimalValue:
                        cell.Value = (double)decimalValue; // Excel works better with double for decimals
                        cell.Style.NumberFormat.Format = "#,##0.00";
                        break;

                    case double doubleValue:
                        cell.Value = doubleValue;
                        cell.Style.NumberFormat.Format = "#,##0.00";
                        break;

                    case float floatValue:
                        cell.Value = (double)floatValue;
                        cell.Style.NumberFormat.Format = "#,##0.00";
                        break;

                    case int intValue:
                        cell.Value = intValue;
                        cell.Style.NumberFormat.NumberFormatId = 3; // Number with thousand separator
                        break;

                    case long longValue:
                        cell.Value = longValue;
                        cell.Style.NumberFormat.NumberFormatId = 3;
                        break;

                    case bool boolValue:
                        cell.Value = boolValue;
                        break;

                    case string stringValue:
                        cell.Value = stringValue;
                        break;

                    default:
                        // For other types, use string representation
                        cell.Value = value.ToString();
                        break;
                }
            }
            catch
            {
                // Fallback to string representation
                cell.Value = value?.ToString() ?? string.Empty;
            }
        }

        /// <summary>
        /// Ensures worksheet name is valid (Excel has restrictions on sheet names)
        /// </summary>
        private static string GetValidWorksheetName(string proposedName)
        {
            if (string.IsNullOrWhiteSpace(proposedName))
                return "Sheet1";

            // Remove invalid characters
            string validName = proposedName
                .Replace(":", "")
                .Replace("\\", "")
                .Replace("/", "")
                .Replace("?", "")
                .Replace("*", "")
                .Replace("[", "")
                .Replace("]", "");

            // Trim to max 31 characters (Excel limit)
            if (validName.Length > 31)
                validName = validName.Substring(0, 31);

            // Ensure not empty after cleaning
            if (string.IsNullOrWhiteSpace(validName))
                validName = "Sheet1";

            return validName;
        }

        /// <summary>
        /// Gets appropriate Excel date/time format based on the DateTime value
        /// </summary>
        private static string GetDateTimeFormat(DateTime dateTime)
        {
            if (dateTime.TimeOfDay == TimeSpan.Zero)
                return "yyyy/MM/dd"; // Date only
            else if (dateTime.Date == DateTime.MinValue.Date)
                return "hh:mm:ss"; // Time only
            else
                return "yyyy/MM/dd hh:mm:ss"; // Date and time
        }
    }
}
