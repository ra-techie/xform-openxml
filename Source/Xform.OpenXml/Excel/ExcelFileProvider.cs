using System.Data;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace Xform.OpenXml.Excel;

public interface IExcelFileProvider
{
	/// <summary>
	    /// Returns the rows from the active worksheet.
	    /// </summary>
	IEnumerable<IExcelRow>? Rows { get; }

	/// <summary>
	/// Loads the excel file and sets the specified worksheet as active worksheet.
	/// </summary>
	/// <param name="filePath"></param>
	/// <param name="worksheetName"></param>
	/// <param name="openInEditMode"></param>
	/// <exception cref="ArgumentNullException"></exception>
	/// <exception cref="FileNotFoundException"></exception>
	void Load(string filePath, string worksheetName, bool openInEditMode);

	/// <summary>
	/// Returns a value of specified type from the cell specified.
	/// </summary>
	/// <typeparam name="T"></typeparam>
	/// <param name="cellAddress"></param>
	/// <param name="value"></param>
	/// <param name="worksheetName"></param>
	/// <returns></returns>
	bool Read<T>(string cellAddress, out T? value, string? worksheetName);

	/// <summary>
	/// Returns value from the cell specified.
	/// </summary>
	/// <param name="cellAddress"></param>
	/// <param name="value"></param>
	/// <param name="worksheetName">If not provided, reads from the currently loaded worksheet.</param>
	/// <returns></returns>
	bool Read(string cellAddress, out object? value, string? worksheetName);

	/// <summary>
	/// Writes the given value in the specified cell.
	/// </summary>
	/// <param name="cellReference"></param>
	/// <param name="value"></param>
	void Write<T>(string cellReference, T value);

	/// <summary>
	/// Saves the Excel file.
	/// </summary>
	public void Save();
}

public abstract class ExcelFileProviderBase : IExcelFileProvider, IDisposable
{
	private SpreadsheetDocument? _excelSpreadsheet;

	/// <summary>
	/// The workbook part of the loaded Excel file.
	/// </summary>
	protected WorkbookPart? WorkbookPart { get; private set; }

	/// <summary>
	/// The active sheet.
	/// </summary>
	protected Sheet? ActiveSheet { get; private set; }

	/// <summary>
	/// The worksheet part of the active sheet.
	/// </summary>
	protected WorksheetPart? WorksheetPart { get; private set; }

	/// <summary>
	/// The worksheets in the loaded Excel file.
	/// </summary>
	protected IEnumerable<Sheet>? Worksheets { get; private set; }

	/// <summary>
	/// Returns the rows from the active worksheet.
	/// </summary>
	public abstract IEnumerable<IExcelRow>? Rows { get; }

	/// <summary>
	/// The indexes of the raw rows in the active worksheet. DocumentFormat library does not load empty rows, so this can be used to identify the actual row numbers in Excel.
	/// </summary>
	public IEnumerable<int> RawRowIndexes { get; private set; } = new List<int>();

	#region - Public Methods -

	/// <summary>
	/// Loads the excel file and sets the specified worksheet as active worksheet.
	/// </summary>
	/// <param name="filePath"></param>
	/// <param name="activeWorksheetName"></param>
	/// <param name="openInEditMode"></param>
	/// <exception cref="ArgumentNullException"></exception>
	/// <exception cref="FileNotFoundException"></exception>
	/// <exception cref="FileFormatException"></exception>
	public void Load(string filePath, string activeWorksheetName, bool openInEditMode = false)
	{
		RawRowIndexes = new List<int>();

		if (Path.IsPathRooted(filePath) == false)
		{
			filePath = Path.Combine(Directory.GetCurrentDirectory(), filePath);
		}

		if (string.IsNullOrEmpty(filePath))
		{
			throw new ArgumentNullException(nameof(filePath), @"The path to Excel file cannot be null or empty.");
		}

		if (File.Exists(filePath) == false)
		{
			throw new FileNotFoundException($"The specified Excel file could not be found at '{filePath}'.", filePath);
		}

		_excelSpreadsheet = SpreadsheetDocument.Open(filePath, openInEditMode);
		WorkbookPart = _excelSpreadsheet.WorkbookPart;

		if (WorkbookPart == null
		  || WorkbookPart.Workbook == null)
		{
			throw new FileFormatException($"The workbook could not be loaded from the file at '{filePath}'.");
		}

		if (WorkbookPart.Workbook.Sheets == null)
		{
			throw new FileFormatException($"No worksheets could be loaded from the workbook.");
		}

		Worksheets = WorkbookPart.Workbook.Sheets.Elements<Sheet>();

		DoLoadWorkSheet(activeWorksheetName);

		if (ActiveSheet == null
		  || ActiveSheet.Id == null
		  || WorksheetPart == null)
		{
			throw new ArgumentException($"No worksheet with name '{activeWorksheetName}' found or loaded.");
		}

		var raw_rows = WorksheetPart.Worksheet.Descendants<Row>();
		var indexes = raw_rows.Select(row => (row.RowIndex ?? 0) > 0
											? (int)(row!.RowIndex!.Value)
											: 0)
						?? new List<int>();
		RawRowIndexes = indexes.Where(i => i > 0);
	}

	/// <summary>
	/// Returns a value of specified type from the cell specified.
	/// </summary>
	/// <typeparam name="T"></typeparam>
	/// <param name="cellAddress"></param>
	/// <param name="value"></param>
	/// <param name="worksheetName"></param>
	/// <returns></returns>
	public bool Read<T>(string cellAddress, out T? value, string? worksheetName = null)
	{
		value = default;

		if (string.IsNullOrEmpty(worksheetName) == false)
		{
			DoLoadWorkSheet(worksheetName);
		}

		if (Read(cellAddress, out var parsed_value))
		{
			return DoTryConvertTo(parsed_value, out value, out _);
		}

		return false;
	}

	/// <summary>
	/// Returns value from the cell specified.
	/// </summary>
	/// <param name="cellAddress"></param>
	/// <param name="value"></param>
	/// <param name="worksheetName">If not provided, reads from the currently loaded worksheet.</param>
	/// <returns></returns>
	/// <exception cref="FileFormatException"></exception>
	public bool Read(string cellAddress, out object? value, string? worksheetName = null)
	{
		value = default;

		if (string.IsNullOrEmpty(worksheetName) == false)
		{
			DoLoadWorkSheet(worksheetName);
		}

		if (WorksheetPart == null || WorkbookPart == null)
		{
			throw new FileFormatException("No workbook or worksheet loaded.");
		}

		return TryGetCellValue($"{cellAddress}", WorksheetPart, WorkbookPart, out value, out var _, out var _);
	}

	/// <summary>
	/// Writes the given value in the specified cell.
	/// </summary>
	/// <param name="cellReference"></param>
	/// <param name="value"></param>
	/// <exception cref="ArgumentException"></exception>
	public void Write<T>(string cellReference, T value)
	{
		if (ActiveSheet == null)
		{
			throw new ArgumentException($"No active worksheet sheet found.");
		}

		if (WorksheetPart == null)
		{
			throw new ArgumentException($"No worksheet loaded.");
		}

		// Get the sheet data
		var sheet_data = WorksheetPart.Worksheet.GetFirstChild<SheetData>();

		if (sheet_data != null
		  && value != null)
		{
			// Get or create the row
			var row_index = uint.Parse(new string(cellReference.Where(char.IsDigit).ToArray()));

			var row = sheet_data.Elements<Row>().FirstOrDefault(r => r.RowIndex != null && r.RowIndex == row_index)
				 ?? sheet_data.AppendChild(new Row { RowIndex = row_index });

			// Get or create the cell
			var cell = row.Elements<Cell>().FirstOrDefault(c => c.CellReference == cellReference)
		   ?? row.AppendChild(new Cell { CellReference = cellReference });

			// Set the cell value
			switch (typeof(T))
			{
				case { } type when type == typeof(int):
					cell.DataType = CellValues.Number;
					var converted_value_int = (int)Convert.ChangeType(value, typeof(int));
					cell.CellValue = new CellValue(converted_value_int);
					break;
				case { } type when type == typeof(decimal):
					var converted_value_dec = (decimal)Convert.ChangeType(value, typeof(decimal));
					cell.CellValue = new CellValue(converted_value_dec);
					break;
				case { } type when type == typeof(double):
					cell.DataType = CellValues.Number;
					var converted_value_num = (double)Convert.ChangeType(value, typeof(double));
					cell.CellValue = new CellValue(converted_value_num);
					break;
				case { } type when type == typeof(bool):
					cell.DataType = CellValues.Boolean;
					var converted_value_bool = (bool)Convert.ChangeType(value, typeof(bool));
					cell.CellValue = new CellValue(converted_value_bool);
					break;
				case { } type when type == typeof(string):
					cell.DataType = CellValues.String;
					var converted_value_string = (string)Convert.ChangeType(value, typeof(string));
					cell.CellValue = new CellValue(converted_value_string);
					break;
				case { } type when type == typeof(DateTime):
					cell.DataType = CellValues.Date;
					var converted_value_dt = (DateTime)Convert.ChangeType(value, typeof(DateTime));
					cell.CellValue = new CellValue(converted_value_dt);
					break;
				case { } type when type == typeof(DateTimeOffset):
					cell.DataType = CellValues.Date;
					var converted_value_dto = (DateTimeOffset)Convert.ChangeType(value, typeof(DateTimeOffset));
					cell.CellValue = new CellValue(converted_value_dto);
					break;
				default:
					throw new DataException("Unknown data type.");
			}
		}
	}

	/// <summary>
	/// Saves the Excel file.
	/// </summary>
	public void Save()
	{
		// Save the worksheet
		WorksheetPart?.Worksheet.Save();

		// Save the workbook
		WorkbookPart?.Workbook.Save();

		// Save the spreadsheet
		_excelSpreadsheet?.Save();
	}

	#endregion - Public Methods -

	#region - Private Methods -

	private void DoLoadWorkSheet(string worksheetName)
	{
		if (WorkbookPart == null)
		{
			throw new InvalidDataException($"Workbook could not be read.");
		}

		ActiveSheet = Worksheets?.FirstOrDefault(sheet => sheet.Name == worksheetName);

		if (ActiveSheet == null)
		{
			throw new ArgumentException($"No worksheet with name '{worksheetName}' found.");
		}

		if (ActiveSheet.Id == null)
		{
			throw new ArgumentException($"Active sheet '{worksheetName}' with null id is not usable.");
		}

		WorksheetPart = (WorksheetPart)WorkbookPart.GetPartById(ActiveSheet.Id?.ToString() ?? "");
	}

	private bool DoTryGetCellValue<T>(Cell cell, WorkbookPart workbookPart, out T? value, out object? rawValue,
	  out Exception? exception)
	{
		value = default;
		rawValue = null;
		exception = null;

		if (DoTryGetCellValue(cell, workbookPart, out rawValue, out exception))
		{
			return DoTryConvertTo(rawValue, out value, out exception);
		}

		return false;
	}

	private bool DoTryGetCellValue(Cell cell, WorkbookPart workbookPart, out object? rawValue, out Exception? exception)
	{
		exception = null;
		rawValue = null;
		var result = false;

		try
		{
			if (cell.DataType == null) // Meaning cell is empty
			{
				rawValue = cell.InnerText;
			}
			else if (cell.DataType.Value == CellValues.SharedString)
			{
				var shared_string_table_part = workbookPart.GetPartsOfType<SharedStringTablePart>().FirstOrDefault();
				rawValue = shared_string_table_part?.SharedStringTable.ElementAt(int.Parse(cell.InnerText)).InnerText;
			}
			else
			{
				rawValue = cell.InnerText;
			}

			result = true;
		}
		catch (Exception ex)
		{
			exception = new Exception($"Failed to extract value from cell '{cell.CellReference}'.", ex);
		}

		return result;
	}

	private bool DoTryConvertTo<T>(object? rawValue, out T? value, out Exception? exception)
	{
		exception = null;

		var result = true;
		value = default;
		var target_type = typeof(T);

		try
		{
			if (rawValue == null)
			{
				value = default;
				result = false;
			}
			else if (rawValue.GetType() != target_type)
			{
				if (target_type == typeof(Guid) || target_type == typeof(Guid?))
				{
					if (Guid.TryParse(rawValue.ToString(), out var guid))
					{
						if (guid is T t)
						{
							value = t;
						}
					}
					else
					{
						value = default;
						result = false;
					}
				}
				else if (target_type == typeof(int) || target_type == typeof(int?))
				{
					if (int.TryParse(rawValue.ToString(), out var int_value))
					{
						if (int_value is T t)
						{
							value = t;
						}
					}
					else
					{
						value = default;
						result = false;
					}
				}
				else if (target_type == typeof(bool) || target_type == typeof(bool?))
				{
					if (bool.TryParse(rawValue.ToString(), out var bool_value))
					{
						if (bool_value is T t)
						{
							value = t;
						}
					}
					else
					{
						//value == "1"; result = false;
						value = rawValue.ToString() switch
						{
							"1" => true is T t ? t : default,
							"0" => false is T t ? t : default,
							_ => default
						};

						result = value != null;
					}
				}
				else
				{
					var t = Nullable.GetUnderlyingType(target_type) ?? target_type;
					object obj_val = Convert.ChangeType(rawValue, t);

					value = (T?)obj_val;
				}
			}
			else
			{
				value = (T?)rawValue;
			}
		}
		catch (Exception ex)
		{
			exception = new InvalidCastException(
			  $"Failed to convert value '{rawValue}' to type '{typeof(T).FullName}'.",
			  ex);
		}

		return result;
	}

	protected bool TryGetCellValue<T>(string cellAddress, WorksheetPart worksheetPart, WorkbookPart workbookPart,
	  out T? value, out object? rawValue, out Exception? exception)
	{
		value = default;
		rawValue = null;
		exception = null;

		var cell = worksheetPart.Worksheet.Descendants<Cell>().FirstOrDefault(c => c.CellReference == cellAddress);
		if (cell == null)
		{
			exception = new InvalidOperationException($"Cell '{cellAddress}' not found in the worksheet.");
			return false;
		}

		return DoTryGetCellValue(cell, workbookPart, out value, out rawValue, out exception);
	}

	protected bool TryGetCellValue<T>(string cellAddress, out T? value, out object? rawValue, out Exception? exception)
	{
		value = default;
		rawValue = null;
		exception = null;

		var cell = (WorksheetPart ?? throw new InvalidOperationException("No worksheet loaded."))
						.Worksheet
						.Descendants<Cell>().FirstOrDefault(c => c.CellReference == cellAddress);
		if (cell == null)
		{
			exception = new InvalidOperationException($"Cell '{cellAddress}' not found in the worksheet.");
			return false;
		}

		return DoTryGetCellValue(cell, (WorkbookPart ?? throw new InvalidOperationException("No workbook loaded.")), out value, out rawValue, out exception);
	}

	#endregion - Private Methods -

	public void Dispose()
	{
		_excelSpreadsheet?.Dispose();
	}
}
