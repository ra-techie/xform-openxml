using DocumentFormat.OpenXml.Spreadsheet;

namespace Xform.OpenXml.Excel;

/// <summary>
/// Interface for Excel Row objects.
/// </summary>
public interface IExcelRow
{
	public Guid RowId { get; }
}