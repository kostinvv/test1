using System.Diagnostics;
using ClosedXML.Excel;

if (args.Length == 0)
{
    Console.WriteLine("Необходимо указать путь до файла первым аргументом");
    return;
}

var path = args[0];

if (!File.Exists(path))
{
    Console.WriteLine($"Файл не найден: {path}");
    return;
}

var sw = Stopwatch.StartNew();

using var workbook = new XLWorkbook(path);
var sheet = workbook.Worksheets.First();

var totalRows = sheet.LastRowUsed()?.RowNumber() ?? 0;
var totalCols = sheet.LastColumnUsed()?.ColumnNumber() ?? 0;

var lastRowWithData = 0;

for (var r = totalRows; r >= 1; r--)
{
    if (sheet.Row(r).CellsUsed().Any())
    {
        lastRowWithData = r;
        break;
    }
}

sw.Stop();

Console.WriteLine($"Количество строк: {totalRows}");
Console.WriteLine($"Количество столбцов: {totalCols}");
Console.WriteLine($"Номер последней строки с данными: {lastRowWithData}");
Console.WriteLine($"Время обработки: {sw.ElapsedMilliseconds} ms");
