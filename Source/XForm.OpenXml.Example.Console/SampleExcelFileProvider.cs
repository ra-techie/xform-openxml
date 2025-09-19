using Xform.OpenXml.Excel;

namespace XForm.OpenXml.Example.Console;

internal class SampleExcelFileProvider : ExcelFileProviderBase
{
	private List<CustomRowObject>? _customRowObjects;

	public override IEnumerable<IExcelRow>? Rows => _customRowObjects;

	public SampleExcelFileProvider(string filePath, string worksheetName = "Sheet1", bool openInEditMode = false)
	{
		Load(filePath, worksheetName, openInEditMode);
	}

	public new void Load(string filePath, string worksheetName = "Sheet1", bool openInEditMode = false)
	{
		// Load the file and the worksheet
		base.Load(filePath, worksheetName, openInEditMode);

		// Load the Excle rows into out custom row objects
		_customRowObjects = DoReadExcelWorksheet();
	}

	/// <summary>
	/// Excel file format:
	///     Row 1:
	///         Col A: Title of the worksheet
	///     Row 2: Headers
	///         Col A: SerialNumber
	///         Col B: Name
	///         Col C: Amount
	///         Col D: IsActive
	/// </summary>
	/// <returns></returns>
	private List<CustomRowObject> DoReadExcelWorksheet()
	{
		var custom_rows = new List<CustomRowObject>();

		foreach (var row in RawRowIndexes)
		{
			var serial_number = TryGetCellValue<int?>($"A{row}",
			  out var val, out var _, out var ex)
			  ? val
			  : null;

			if (serial_number != null)
			{
				var sample_row = new CustomRowObject();

				sample_row.ExcelRowNumber = row;
				sample_row.SerialNumber = serial_number;
				sample_row.Name = TryGetCellValue<string?>($"B{row}", out var name, out var _, out var _)
				  ? name
				  : null;
				sample_row.Amount = TryGetCellValue<double?>($"C{row}", out var amount, out var _, out var _)
				  ? amount
				  : null;
				sample_row.IsActive = TryGetCellValue<bool?>($"D{row}", out var is_active, out var _, out var _)
				  ? is_active
				  : null;

				custom_rows.Add(sample_row);
			}
			else
			{
				// Do nothing, just skip this row as it does not have a SerialNumber
			}
		}

		return custom_rows;
	}
}
