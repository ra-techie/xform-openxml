using Xform.OpenXml.Excel;

namespace XForm.OpenXml.Example.Console;

internal class CustomRowObject : IExcelRow
{
	public Guid RowId { get; private set; } = new Guid();

	public int? SerialNumber { get; set; }
	public string? Name { get; set; }
	public double? Amount { get; set; }
	public bool? IsActive { get; set; }
	public int? ExcelRowNumber { get; set; }

	public CustomRowObject()
	{
		RowId = new Guid();
	}
}
