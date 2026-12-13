using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace SlaeSolver;

internal static class ExcelSheets
{
    public static string[] List(string path)
    {
        using var document = SpreadsheetDocument.Open(path, false);
        WorkbookPart workbook = GetWorkbook(document);
        return WorksheetEntries(workbook).Select(sheet => sheet.Name!.Value!).ToArray();
    }

    public static decimal[,] Import(string path, string name)
    {
        using var document = SpreadsheetDocument.Open(path, false);
        WorkbookPart workbook = GetWorkbook(document);
        Sheet sheet = WorksheetEntries(workbook).FirstOrDefault(candidate => candidate.Name!.Value == name)
            ?? throw new InvalidDataException("Выбранный лист отсутствует в книге.");
        var worksheet = (WorksheetPart)workbook.GetPartById(sheet.Id!.Value!);
        var strings = workbook.SharedStringTablePart?.SharedStringTable
            .Elements<SharedStringItem>().Select(item => item.InnerText).ToArray() ?? [];
        uint[] formats = workbook.WorkbookStylesPart?.Stylesheet.CellFormats?
            .Elements<CellFormat>().Select(format => format.NumberFormatId?.Value ?? 0).ToArray() ?? [];
        var customFormats = workbook.WorkbookStylesPart?.Stylesheet.NumberingFormats?
            .Elements<NumberingFormat>().Where(format => format.NumberFormatId is not null)
            .ToDictionary(format => format.NumberFormatId!.Value, format => format.FormatCode?.Value ?? "") ?? [];

        var values = new string?[LinearSolver.MaxSize + 1][];
        int height = 0;
        int currentRow = 0;
        int currentColumn = 0;
        using OpenXmlReader reader = OpenXmlReader.Create(worksheet);
        while (reader.Read())
        {
            if (!reader.IsStartElement)
                continue;
            if (reader.ElementType == typeof(Row))
            {
                string? index = reader.Attributes.FirstOrDefault(attribute => attribute.LocalName == "r").Value;
                currentRow = int.TryParse(index, out int rowIndex) ? rowIndex : currentRow + 1;
                currentColumn = 0;
                continue;
            }
            if (reader.ElementType != typeof(Cell))
                continue;

            if (reader.LoadCurrentElement() is not Cell cell)
                throw new InvalidDataException("На листе есть повреждённая ячейка.");

            currentColumn++;
            var (row, column) = cell.CellReference?.Value is string address
                ? ReadAddress(address)
                : (currentRow, currentColumn);
            currentColumn = column;

            string? value = ReadCell(cell, strings, formats, customFormats);
            if (string.IsNullOrWhiteSpace(value))
                continue;

            if (row < 1 || row > values.Length || column > LinearSolver.MaxSize + 2)
                throw new InvalidDataException("Данные выходят за пределы матрицы 50×50 и столбцов B и X.");

            values[row - 1] ??= new string?[column];
            if (values[row - 1].Length < column)
                Array.Resize(ref values[row - 1], column);
            values[row - 1][column - 1] = value;
            height = Math.Max(height, row);
        }

        return MatrixInput.ReadSheet(values.Take(height).Select(row => row ?? []).ToArray());
    }

    public static void Export(string path, object[][] rows)
    {
        string directory = Path.GetDirectoryName(Path.GetFullPath(path))!;
        string temporary = Path.Combine(directory, $".slae-{Guid.NewGuid():N}.xlsx");
        bool append = File.Exists(path);
        try
        {
            if (append)
                File.Copy(path, temporary);

            using (var document = append
                ? SpreadsheetDocument.Open(temporary, true)
                : SpreadsheetDocument.Create(temporary, SpreadsheetDocumentType.Workbook))
            {
                WorkbookPart workbook = document.WorkbookPart ?? document.AddWorkbookPart();
                workbook.Workbook ??= new Workbook();
                Sheets sheets = workbook.Workbook.Sheets ?? workbook.Workbook.AppendChild(new Sheets());
                string name = "Решение СЛАУ";
                for (int suffix = 2; sheets.Elements<Sheet>().Any(
                    sheet => string.Equals(sheet.Name?.Value, name, StringComparison.OrdinalIgnoreCase)); suffix++)
                    name = $"Решение СЛАУ {suffix}";

                uint id = sheets.Elements<Sheet>().Select(sheet => sheet.SheetId?.Value ?? 0).DefaultIfEmpty().Max();
                var part = workbook.AddNewPart<WorksheetPart>();
                part.Worksheet = new Worksheet(new SheetData(
                    rows.Select((row, i) => new Row(row.Select((value, j) =>
                    {
                        Cell cell = WriteCell(value);
                        cell.CellReference = $"{MatrixInput.ColumnName(j + 1)}{i + 1}";
                        return cell;
                    })) { RowIndex = (uint)(i + 1) })));
                sheets.Append(new Sheet { Name = name, SheetId = id + 1, Id = workbook.GetIdOfPart(part) });
                part.Worksheet.Save();
                workbook.Workbook.Save();
            }

            if (append)
                File.Replace(temporary, path, null);
            else
                File.Move(temporary, path);
        }
        finally
        {
            if (File.Exists(temporary))
                File.Delete(temporary);
        }
    }

    private static WorkbookPart GetWorkbook(SpreadsheetDocument document) =>
        document.WorkbookPart ?? throw new InvalidDataException("В файле отсутствует книга Excel.");

    private static IEnumerable<Sheet> WorksheetEntries(WorkbookPart workbook) =>
        (workbook.Workbook.Sheets?.Elements<Sheet>() ?? [])
            .Where(sheet => sheet.Name?.Value is not null && sheet.Id?.Value is string id &&
                workbook.GetPartById(id) is WorksheetPart);

    private static string? ReadCell(Cell cell, string[] strings, uint[] formats, Dictionary<uint, string> customFormats)
    {
        string? value = cell.CellValue?.Text;
        if (cell.DataType?.Value == CellValues.SharedString)
        {
            if (int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int index) && index < strings.Length)
                return strings[index];

            throw new InvalidDataException($"Ячейка {cell.CellReference}. Повреждён текстовый индекс Excel.");
        }

        if (cell.DataType?.Value == CellValues.InlineString)
            return cell.InlineString?.InnerText;

        if (cell.DataType is not null && cell.DataType.Value != CellValues.Number && cell.DataType.Value != CellValues.String)
            throw new InvalidDataException($"Ячейка {cell.CellReference}. Ожидается число без ошибок, дат и логических значений.");

        if (string.IsNullOrWhiteSpace(value) && cell.CellFormula is not null)
            throw new InvalidDataException($"Ячейка {cell.CellReference}. Формула не содержит сохранённого результата.");

        if (!string.IsNullOrWhiteSpace(value) && cell.StyleIndex?.Value is uint style && style < formats.Length)
        {
            uint id = formats[style];
            if (id is >= 14 and <= 22 or >= 27 and <= 36 or >= 45 and <= 47 or >= 50 and <= 58 ||
                customFormats.TryGetValue(id, out string? format) && UsesDateFormat(format))
                throw new InvalidDataException($"Ячейка {cell.CellReference}. Даты и время не подходят для матрицы.");
        }

        return value;
    }

    private static bool UsesDateFormat(string format)
    {
        bool quoted = false;
        for (int i = 0; i < format.Length; i++)
        {
            char token = char.ToLowerInvariant(format[i]);
            if (token == '"')
                quoted = !quoted;
            else if (!quoted && token is '\\' or '_' or '*')
                i++;
            else if (!quoted && token == '[')
            {
                int close = format.IndexOf(']', i + 1);
                if (close < 0)
                    return false;
                string group = format[(i + 1)..close].ToLowerInvariant();
                if (group is "h" or "hh" or "m" or "mm" or "s" or "ss")
                    return true;
                i = close;
            }
            else if (!quoted && token is 'y' or 'm' or 'd' or 'h' or 's')
                return true;
        }
        return false;
    }

    private static (int Row, int Column) ReadAddress(string? address)
    {
        if (string.IsNullOrEmpty(address))
            throw new InvalidDataException("На листе есть ячейка без адреса.");

        int index = 0;
        int column = 0;
        while (index < address.Length && address[index] is >= 'A' and <= 'Z')
        {
            column = column * 26 + address[index++] - 'A' + 1;
            if (column > 16_384)
                break;
        }

        if (column == 0 || column > 16_384 || !int.TryParse(address.AsSpan(index), NumberStyles.None,
            CultureInfo.InvariantCulture, out int row) || row < 1)
            throw new InvalidDataException("В книге обнаружен некорректный адрес ячейки.");

        return (row, column);
    }

    private static Cell WriteCell(object value) => value switch
    {
        decimal number => new Cell { DataType = CellValues.Number, CellValue = new CellValue(number.ToString(CultureInfo.InvariantCulture)) },
        double number => new Cell { DataType = CellValues.Number, CellValue = new CellValue(number.ToString("R", CultureInfo.InvariantCulture)) },
        string text => new Cell { DataType = CellValues.InlineString, InlineString = new InlineString(new Text(text)) },
        _ => throw new ArgumentException("Неподдерживаемый тип ячейки.", nameof(value))
    };
}
