using ClosedXML.Excel;

string path = Path.Combine(AppContext.BaseDirectory, "Хакатоны призовые.xlsx");
using var workbook = new XLWorkbook(path);
var sheet = workbook.Worksheet(1);
int lastRow = sheet.LastRowUsed()?.RowNumber() ?? 1;

if (lastRow < 2)
{
    Console.WriteLine(0);
    return;
}

decimal total = 0;
var plan = new List<string>();
for (int month = 1; month <= 12; month++)
{
    char column = (char)('A' + month);
    string range = $"{column}2:{column}{lastRow}";
    string maximum = $"MAX({range})";
    decimal prize = (decimal)sheet.Evaluate(maximum).GetNumber();
    if (prize <= 0)
        continue;

    int position = (int)sheet.Evaluate($"MATCH({maximum},{range},0)").GetNumber();
    string name = sheet.Cell(position + 1, 1).GetString();
    plan.Add($"{month}. {name}");
    total += prize;
}

Console.WriteLine(total);
foreach (string trip in plan)
    Console.WriteLine(trip);
