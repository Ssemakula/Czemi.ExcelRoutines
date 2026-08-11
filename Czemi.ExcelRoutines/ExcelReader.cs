using ClosedXML.Excel;
using ExcelDataReader;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Text;

namespace Czemi.ExcelRoutines
{
    public static class ExcelReader
    {
        // File attribute flag for cloud placeholder files that need to be hydrated
        private const FileAttributes RecallOnDataAccess = (FileAttributes)0x00400000;

        static ExcelReader()
        {
            // Register the CodePagesEncodingProvider to support legacy encodings like Windows-1252
            // Required for reading .xls files with ExcelDataReader
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        }

        public static List<T> ReadExcel<T>(string excelFilePath, string worksheetName = "") where T : new()
        {
            if (string.IsNullOrEmpty(excelFilePath))
                throw new ArgumentNullException(nameof(excelFilePath));

            if (!File.Exists(excelFilePath))
                throw new FileNotFoundException("Excel file not found.", excelFilePath);

            EnsureFileIsHydrated(excelFilePath);

            string extension = Path.GetExtension(excelFilePath).ToLower();

            if (extension == ".xls")
            {
                return ReadXlsFile<T>(excelFilePath, worksheetName);
            }
            else if (extension == ".xlsx" || extension == ".xlsm")
            {
                return ReadXlsxFile<T>(excelFilePath, worksheetName);
            }
            else
            {
                throw new NotSupportedException($"Unsupported Excel file format: {extension}");
            }
        }

        private static List<T> ReadXlsFile<T>(string excelFilePath, string worksheetName = "") where T : new()
        {
            var result = new List<T>();

            using (var stream = File.Open(excelFilePath, FileMode.Open, FileAccess.Read))
            {
                using (var reader = ExcelReaderFactory.CreateBinaryReader(stream))
                {
                    var excelDataSet = reader.AsDataSet(new ExcelDataSetConfiguration()
                    {
                        ConfigureDataTable = (_) => new ExcelDataTableConfiguration()
                        {
                            UseHeaderRow = true
                        }
                    });

                    DataTable sourceTable = string.IsNullOrEmpty(worksheetName)
                        ? excelDataSet.Tables[0]
                        : excelDataSet.Tables[worksheetName];

                    if (sourceTable == null)
                    {
                        throw new ArgumentException($"Worksheet '{worksheetName}' not found in the workbook.");
                    }

                    // Read data rows
                    foreach (DataRow row in sourceTable.Rows)
                    {
                        var item = new T();

                        foreach (DataColumn column in sourceTable.Columns)
                        {
                            // Find property matching column name
                            var property = typeof(T).GetProperty(column.ColumnName,
                                System.Reflection.BindingFlags.IgnoreCase |
                                System.Reflection.BindingFlags.Public |
                                System.Reflection.BindingFlags.Instance);

                            if (property != null && property.CanWrite)
                            {
                                var value = row[column.ColumnName];

                                if (value != DBNull.Value && value != null)
                                {
                                    try
                                    {
                                        property.SetValue(item, Convert.ChangeType(value, property.PropertyType));
                                    }
                                    catch
                                    {
                                        property.SetValue(item, null);
                                    }
                                }
                            }
                        }

                        result.Add(item);
                    }
                }
            }

            return result;
        }

        private static List<T> ReadXlsxFile<T>(string excelFilePath, string worksheetName = "") where T : new()
        {
            var result = new List<T>();

            using (var workbook = new XLWorkbook(excelFilePath))
            {
                var worksheet = string.IsNullOrEmpty(worksheetName)
                    ? workbook.Worksheet(1)
                    : workbook.Worksheet(worksheetName);

                if (worksheet == null)
                {
                    throw new ArgumentException($"Worksheet '{worksheetName}' not found in the workbook.");
                }

                var firstRowUsed = worksheet.FirstRowUsed();
                var firstRow = firstRowUsed.RowNumber();
                var lastRow = worksheet.LastRowUsed().RowNumber();
                var headerRow = worksheet.Row(firstRow);
                var lastColumn = headerRow.LastCellUsed().Address.ColumnNumber;

                // Read headers
                var headers = new string[lastColumn];
                for (int col = 1; col <= lastColumn; col++)
                {
                    var headerCell = headerRow.Cell(col);
                    headers[col - 1] = headerCell.GetValue<string>();
                }

                // Read data rows
                for (int row = firstRow + 1; row <= lastRow; row++)
                {
                    var item = new T();

                    for (int col = 1; col <= lastColumn; col++)
                    {
                        var cell = worksheet.Cell(row, col);
                        var columnName = headers[col - 1];

                        if (string.IsNullOrWhiteSpace(columnName))
                            continue;

                        // Find property matching column name
                        var property = typeof(T).GetProperty(columnName,
                            System.Reflection.BindingFlags.IgnoreCase |
                            System.Reflection.BindingFlags.Public |
                            System.Reflection.BindingFlags.Instance);

                        if (property != null && property.CanWrite)
                        {
                            var value = GetCellValue(cell, property.PropertyType);
                            property.SetValue(item, value);
                        }
                    }

                    result.Add(item);
                }
            }

            return result;
        }

        /// <summary>
        /// Detects the data type of a cell
        /// </summary>
        private static Type DetectCellType(IXLCell cell)
        {
            if (cell.IsEmpty())
            {
                return typeof(string);
            }

            switch (cell.DataType)
            {
                case XLDataType.Number:
                    // Check if it's a whole number or decimal
                    var numValue = cell.GetValue<double>();
                    if (numValue % 1 == 0 && numValue >= int.MinValue && numValue <= int.MaxValue)
                    {
                        return typeof(int);
                    }
                    else if (numValue >= long.MinValue && numValue <= long.MaxValue && numValue % 1 == 0)
                    {
                        return typeof(long);
                    }
                    return typeof(double);

                case XLDataType.Boolean:
                    return typeof(bool);

                case XLDataType.DateTime:
                    return typeof(DateTime);

                case XLDataType.TimeSpan:
                    return typeof(TimeSpan);

                case XLDataType.Text:
                default:
                    return typeof(string);
            }
        }

        /// <summary>
        /// Gets the cell value and converts it to the specified type
        /// </summary>
        private static object GetCellValue(IXLCell cell, Type targetType)
        {
            if (cell.IsEmpty())
            {
                return targetType.IsValueType ? Activator.CreateInstance(targetType) : null;
            }

            try
            {
                if (targetType == typeof(string))
                {
                    return cell.GetValue<string>();
                }
                else if (targetType == typeof(int))
                {
                    return cell.GetValue<int>();
                }
                else if (targetType == typeof(long))
                {
                    return cell.GetValue<long>();
                }
                else if (targetType == typeof(double))
                {
                    return cell.GetValue<double>();
                }
                else if (targetType == typeof(decimal))
                {
                    return cell.GetValue<decimal>();
                }
                else if (targetType == typeof(bool))
                {
                    return cell.GetValue<bool>();
                }
                else if (targetType == typeof(DateTime))
                {
                    return cell.GetValue<DateTime>();
                }
                else if (targetType == typeof(TimeSpan))
                {
                    return cell.GetValue<TimeSpan>();
                }
                else
                {
                    return cell.GetValue<string>();
                }
            }
            catch
            {
                // If conversion fails, return the default value for the target type
                return targetType.IsValueType ? Activator.CreateInstance(targetType) : null;
            }
        }

        /// <summary>
        /// Checks if a file is a cloud placeholder and triggers hydration if needed
        /// </summary>
        private static void EnsureFileIsHydrated(string filePath)
        {
            try
            {
                var fileInfo = new FileInfo(filePath);

                // Check if file has the RecallOnDataAccess attribute (cloud placeholder)
                if ((fileInfo.Attributes & RecallOnDataAccess) != 0)
                {
                    // Trigger hydration by reading the file
                    using (var stream = File.OpenRead(filePath))
                    {
                        // Read a small portion to trigger cloud download
                        byte[] buffer = new byte[1];
                        stream.Read(buffer, 0, 1);

                        // Seek to the end to ensure the entire file is hydrated
                        if (stream.Length > 1)
                        {
                            stream.Seek(-1, SeekOrigin.End);
                            stream.Read(buffer, 0, 1);
                        }
                    }

                    // Wait briefly for hydration to complete
                    System.Threading.Thread.Sleep(100);
                }
            }
            catch (IOException ex) when (ex.Message.Contains("cloud file provider"))
            {
                throw new IOException(
                    $"Unable to access the file '{filePath}'. " +
                    "The file appears to be stored in cloud storage (e.g., OneDrive) but the cloud provider is not available. " +
                    "Please ensure you are connected to the internet and the cloud storage service is running, " +
                    "or manually download the file to your local drive.",
                    ex);
            }
            catch (Exception)
            {
                // Ignore other exceptions; file may not be a cloud placeholder
            }
        }
    }
}
