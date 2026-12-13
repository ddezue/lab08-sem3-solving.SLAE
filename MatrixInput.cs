using System.Globalization;

namespace SlaeSolver;

internal static class MatrixInput
{
    public static bool TryParseNumber(string? text, out decimal value)
    {
        string? normalized = text?.Trim().Replace(',', '.').Replace('−', '-');
        if (!decimal.TryParse(normalized, NumberStyles.Float, CultureInfo.InvariantCulture, out value))
            return false;

        // decimal.TryParse может округлить слишком длинную дробь или заменить её нулём.
        string mantissa = normalized!.Split('e', 'E')[0];
        string digits = mantissa.TrimStart('+', '-').Replace(".", "").Trim('0');
        string stored = value.ToString(CultureInfo.InvariantCulture).TrimStart('-').Replace(".", "").Trim('0');
        return digits == stored;
    }

    public static decimal[,] ReadSheet(IReadOnlyList<string?[]> rows)
    {
        int first = rows.Count > 0 && rows[0].Length > 0 && IsHeader(rows[0][0], "A1") ? 1 : 0;
        int size = rows.Count - first;
        if (size is < LinearSolver.MinSize or > LinearSolver.MaxSize)
            throw new InvalidDataException("На листе должно быть от 2 до 50 строк с уравнениями, начиная с A1.");

        bool includesRoots = first == 1 && rows[0].Length > size + 1 && IsHeader(rows[0][size + 1], "X");
        int width = size + 1 + (includesRoots ? 1 : 0);
        if (first == 0 && rows.Max(row => row.Length) == size)
            throw new InvalidDataException($"На листе {size}×{size}. Добавьте столбец B справа и заполните все ячейки.");
        if (first == 1 && (rows[0].Length != width || !IsHeader(rows[0][size], "B") ||
            Enumerable.Range(0, size).Any(column => !IsHeader(rows[0][column], $"A{column + 1}"))))
            throw new InvalidDataException($"Заголовки должны быть A1…A{size}, B и, при наличии результата, X.");

        var values = new decimal[size, size + 1];
        for (int row = 0; row < size; row++)
        {
            string?[] cells = rows[row + first];
            if (cells.Length > width)
                throw new InvalidDataException($"Лист, строка {row + first + 1}. Проверьте число столбцов A и B.");

            for (int column = 0; column <= size; column++)
                if (column >= cells.Length || !TryParseNumber(cells[column], out values[row, column]))
                    throw new InvalidDataException($"Лист, строка {row + first + 1}, столбец {column + 1}. Ожидается число.");
        }

        return values;
    }

    private static bool IsHeader(string? text, string expected) =>
        string.Equals(text?.Trim(), expected, StringComparison.OrdinalIgnoreCase);

    public static string ColumnName(int column)
    {
        string name = "";
        for (; column > 0; column = (column - 1) / 26)
            name = (char)('A' + (column - 1) % 26) + name;
        return name;
    }

    public static object[][] BuildExport(decimal[,] values, IReadOnlyList<Fraction> roots)
    {
        int size = values.GetLength(0);
        var rows = new object[size + 1][];
        rows[0] = [.. Enumerable.Range(1, size).Select(i => $"A{i}"), "B", "X"];
        for (int row = 0; row < size; row++)
        {
            rows[row + 1] = new object[size + 2];
            for (int column = 0; column <= size; column++)
                rows[row + 1][column] = values[row, column];

            Fraction fraction = roots[row];
            double root = fraction.Approximate();
            rows[row + 1][size + 1] = double.IsNormal(root) || fraction.IsZero ? (object)root : fraction.ToString();
        }
        return rows;
    }

    public static decimal[,] CreateRandom(int size)
    {
        var values = new decimal[size, size + 1];
        var roots = new decimal[size];
        for (int i = 0; i < size; i++)
            roots[i] = Random.Shared.Next(-500, 501) / 100m;

        for (int row = 0; row < size; row++)
        {
            decimal offDiagonalSum = 0;
            for (int column = 0; column < size; column++)
            {
                if (column == row)
                    continue;

                values[row, column] = Random.Shared.Next(-200, 201) / 100m;
                offDiagonalSum += Math.Abs(values[row, column]);
            }

            // Строгое диагональное преобладание гарантирует единственное решение.
            values[row, row] = offDiagonalSum + Random.Shared.Next(1, 201) / 100m;
            for (int column = 0; column < size; column++)
                values[row, size] -= values[row, column] * roots[column];
        }

        return values;
    }
}
