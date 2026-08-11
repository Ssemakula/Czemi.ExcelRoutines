# Namespace #
	Czemi.ExcelRoutines
# Summary #
	Provides extension methods for reading and writing Excel files using the ClosedXML library.
	The methods read in and out of List<T> where T is a class with public properties. 
	The property names are used as the column headers in the Excel file.
# Classes #

## ExcelWriter ##
	bool WriteToExcel<T>(this List<T> items, string filename,
            bool includeHeader = true, string worksheetName = "Sheet1", bool autoSizeColumns = true)
	bool WriteToExcel<T>(this List<T> items, string filename,
            string[] propertyNames, bool includeHeader = true, string worksheetName = "Sheet1", bool autoSizeColumns = true)
	bool CreateEmptyExcelFile(string filename, string worksheetName = "Sheet1")
## ExcelReader ##
	List<T> ReadExcel<T>(string excelFilePath, string worksheetName = "")
## Usage ##	

### Read Excel File ###
	# Reads Excel file and returns List<JobRow>
	var jobRows = ReadExcel<JobRow>("path/to/file.xlsx");

	# Or with specific worksheet
	var jobRows = ReadExcel<JobRow>("path/to/file.xlsx", "Jobs");

	# Works with .xls files too
	var productRows = ReadExcel<ProductRow>("path/to/file.xls");

### Write Excel File ###
	# Export all properties
	var jobRows = new List<JobRow> { /* ... */ };
	jobRows.WriteToExcel("jobs.xlsx");

	# Export with custom worksheet name
	jobRows.WriteToExcel("jobs.xlsx", worksheetName: "Job Data");

	# Export specific properties only
	jobRows.WriteToExcel("jobs.xlsx", new[] { "JobNo", "ClientCode", "ClientName" });

	# Export with no header
	jobRows.WriteToExcel("jobs.xlsx", includeHeader: false);

# Other Things #
 
 Licensed under [MIT Licence](https://opensource.org/license/mit)
 