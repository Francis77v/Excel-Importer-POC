using ClosedXML.Excel;
using System.Text.Json;
using App;
using DocumentFormat.OpenXml.Bibliography;

var path = System.IO.Path.Combine(Directory.GetCurrentDirectory(), "Data", "mnemonic_lists.xlsx");
if (!File.Exists(path))
{
    Console.WriteLine($"File not found: {path}");
    return;
}

var jsonPath = Path.Combine(Directory.GetCurrentDirectory(),"Data", "db.json");
if (!File.Exists(jsonPath))
{
    Console.WriteLine("no file");
    return;
}

var jsonText = File.ReadAllText(jsonPath);
var items = JsonSerializer.Deserialize<List<Mnemonics>>(jsonText) 
            ?? new List<Mnemonics>();


try
{
    using var book = new XLWorkbook(path);
    var worksheet = book.Worksheet(1);

    foreach (var row in worksheet.RowsUsed().Skip(1))
    {
        items.Add(new Mnemonics
        {
            Id = row.Cell(1).GetValue<int>(),
            Mnemmonic = row.Cell(2).GetValue<string>()
        });
        Console.WriteLine($"Added{row.Cell(2).GetValue<string>()}");
    }

    var updatedJson = JsonSerializer.Serialize(items, new JsonSerializerOptions
    {
        WriteIndented = true
    });

    File.WriteAllText(jsonPath, updatedJson);

    Console.WriteLine("JSON file updated.");

}
catch (Exception ex)
{
    Console.WriteLine($"Error: {ex.Message}");
}
