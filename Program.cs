using ClosedXML.Excel;

var path = Path.Combine(AppContext.BaseDirectory, "Хакатоны призовые.xlsx");
using var workbook = new XLWorkbook(path);
var sheet = workbook.Worksheet(1);

var bestByMonth = new SortedDictionary<int, (string Name, decimal Prize)>();

foreach (var cell in sheet.CellsUsed())
{
    int row = cell.Address.RowNumber;
    int month = cell.Address.ColumnNumber - 1;
    if (row == 1 || month < 1 || month > 12 || cell.DataType != XLDataType.Number)
        continue;

    decimal prize = (decimal)cell.GetDouble();
    if (prize <= 0)
        continue;

    if (bestByMonth.TryGetValue(month, out var best) && prize <= best.Prize)
        continue;

    string name = sheet.Cell(row, 1).GetString();
    bestByMonth[month] = (name, prize);
}

Console.WriteLine(bestByMonth.Values.Sum(winner => winner.Prize));
foreach (var (month, winner) in bestByMonth)
    Console.WriteLine($"{month}. {winner.Name}");
