// See https://aka.ms/new-console-template for more information
using System.Text.Json;
using XForm.OpenXml.Example.Console;

Console.WriteLine("Hello there!");

// Load the sample Excel file
var excel_provider = new SampleExcelFileProvider(@"Resources\Sample.xlsx", "Sheet1", openInEditMode: true);

Console.WriteLine($"Loaded {excel_provider.Rows?.Count()} rows");
Console.WriteLine(JsonSerializer.Serialize((excel_provider.Rows as List<CustomRowObject>), new JsonSerializerOptions { WriteIndented = true }));

// Write "Read" into column E for each row read from the Excel file
foreach (var row_index in excel_provider.RawRowIndexes)
{
	excel_provider.Write($"E{row_index}", "Read");
}
excel_provider.Save();
Console.WriteLine($"Updated and saved data in {excel_provider.Rows?.Count()} rows!");

Console.WriteLine($"Press any key to exit ...");
Console.ReadKey();