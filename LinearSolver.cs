using System.Diagnostics;
using System.Globalization;
using System.Numerics;

namespace SlaeSolver;

internal enum SolutionKind { Unique, Infinite, Inconsistent, CramerUnavailable }

internal sealed record Solution(SolutionKind Kind, Fraction[] Roots)
{
    public static Solution Unique(Fraction[] roots) => new(SolutionKind.Unique, roots);
    public static Solution WithoutRoots(SolutionKind kind) => new(kind, []);
}

internal sealed record MethodResult(string Name, Solution Solution, TimeSpan Elapsed);

internal readonly record struct Fraction
{
    private readonly BigInteger numerator;
    private readonly BigInteger denominator;
    public bool IsZero => numerator.IsZero;

    public Fraction(BigInteger numerator, BigInteger denominator)
    {
        BigInteger divisor = BigInteger.GreatestCommonDivisor(numerator, denominator) * denominator.Sign;
        this.numerator = numerator / divisor;
        this.denominator = denominator / divisor;
    }

    public static Fraction operator -(Fraction left, Fraction right) =>
        new(left.numerator * right.denominator - right.numerator * left.denominator,
            left.denominator * right.denominator);

    public static Fraction operator *(Fraction value, BigInteger factor) =>
        new(value.numerator * factor, value.denominator);

    public static Fraction operator /(Fraction value, BigInteger divisor) =>
        new(value.numerator, value.denominator * divisor);

    public string Format(CultureInfo culture)
    {
        if (denominator.IsOne && BigInteger.Abs(numerator) < 1_000_000_000_000L)
            return numerator.ToString(culture);

        double estimate = Approximate();
        return double.IsFinite(estimate) && estimate != 0
            ? estimate.ToString("G12", culture)
            : ToString();
    }

    public double Approximate()
    {
        BigInteger magnitude = BigInteger.Abs(numerator);
        int numeratorShift = (int)Math.Max(0, magnitude.GetBitLength() - 53);
        int denominatorShift = (int)Math.Max(0, denominator.GetBitLength() - 53);
        return numerator.Sign * Math.ScaleB(
            (double)(magnitude >> numeratorShift) / (double)(denominator >> denominatorShift),
            numeratorShift - denominatorShift);
    }

    public override string ToString() => denominator.IsOne ? $"{numerator}" : $"{numerator}/{denominator}";
}

internal static class LinearSolver
{
    public const int MinSize = 2;
    public const int MaxSize = 50;

    public static Task<MethodResult[]> SolveAsync(decimal[,] augmented)
    {
        int size = augmented.GetLength(0);
        if (size is < MinSize or > MaxSize || augmented.GetLength(1) != size + 1)
            throw new ArgumentException("Ожидается квадратная система с 2–50 переменными.", nameof(augmented));

        BigInteger[,] matrix = ToIntegerRows(augmented, size);
        return Task.WhenAll(
            Task.Run(() => Measure("Гаусса", () => Gauss((BigInteger[,])matrix.Clone(), size))),
            Task.Run(() => Measure("Жордана — Гаусса", () => GaussJordan((BigInteger[,])matrix.Clone(), size))),
            Task.Run(() => Measure("Крамера", () => Cramer(matrix, size))));
    }

    private static Solution Gauss(BigInteger[,] matrix, int size)
    {
        // Прямой ход: исключение неизвестных ниже опорных элементов.
        var (rank, _) = Eliminate(matrix, size, reduceAbove: false);
        if (rank < size)
            return ClassifySingular(matrix, size, rank);

        // Обратный ход: подстановка от последнего уравнения к первому.
        var roots = new Fraction[size];
        for (int row = size - 1; row >= 0; row--)
        {
            var value = new Fraction(matrix[row, size], BigInteger.One);
            for (int column = row + 1; column < size; column++)
                value -= roots[column] * matrix[row, column];
            roots[row] = value / matrix[row, row];
        }

        return Solution.Unique(roots);
    }

    private static Solution GaussJordan(BigInteger[,] matrix, int size)
    {
        var (rank, _) = Eliminate(matrix, size, reduceAbove: true);
        if (rank < size)
            return ClassifySingular(matrix, size, rank);

        var roots = new Fraction[size];
        for (int row = 0; row < size; row++)
            roots[row] = new Fraction(matrix[row, size], matrix[row, row]);
        return Solution.Unique(roots);
    }

    private static Solution Cramer(BigInteger[,] augmented, int size)
    {
        var coefficients = new BigInteger[size, size];
        for (int row = 0; row < size; row++)
        for (int column = 0; column < size; column++)
            coefficients[row, column] = augmented[row, column];

        BigInteger determinant = Determinant((BigInteger[,])coefficients.Clone(), size);
        if (determinant.IsZero)
            return Solution.WithoutRoots(SolutionKind.CramerUnavailable);

        var roots = new Fraction[size];
        for (int variable = 0; variable < size; variable++)
        {
            var replaced = (BigInteger[,])coefficients.Clone();
            for (int row = 0; row < size; row++)
                replaced[row, variable] = augmented[row, size];
            roots[variable] = new Fraction(Determinant(replaced, size), determinant);
        }

        return Solution.Unique(roots);
    }

    private static BigInteger Determinant(BigInteger[,] matrix, int size)
    {
        var (rank, determinant) = Eliminate(matrix, size, reduceAbove: false);
        return rank == size ? determinant : BigInteger.Zero;
    }

    private static (int Rank, BigInteger SignedPivot) Eliminate(
        BigInteger[,] matrix, int variableCount, bool reduceAbove)
    {
        int width = matrix.GetLength(1);
        int rank = 0;
        int sign = 1;
        BigInteger previousPivot = BigInteger.One;
        for (int column = 0; column < variableCount; column++)
        {
            int pivotRow = rank;
            while (pivotRow < variableCount && matrix[pivotRow, column].IsZero)
                pivotRow++;
            if (pivotRow == variableCount)
                continue;

            if (pivotRow != rank)
            {
                for (int j = 0; j < width; j++)
                    (matrix[rank, j], matrix[pivotRow, j]) = (matrix[pivotRow, j], matrix[rank, j]);
                sign = -sign;
            }

            BigInteger pivot = matrix[rank, column];
            int firstRow = reduceAbove ? 0 : rank + 1;
            int firstColumn = reduceAbove ? 0 : column + 1;
            for (int row = firstRow; row < variableCount; row++)
            {
                if (row == rank)
                    continue;

                BigInteger factor = matrix[row, column];
                // Тождество Сильвестра: формула окаймляющих миноров с точным делением.
                for (int j = firstColumn; j < width; j++)
                    if (j != column)
                        matrix[row, j] = (pivot * matrix[row, j] - factor * matrix[rank, j]) / previousPivot;

                matrix[row, column] = BigInteger.Zero;
            }

            previousPivot = pivot;
            rank++;
        }

        return (rank, sign * previousPivot);
    }

    private static Solution ClassifySingular(BigInteger[,] matrix, int size, int rank)
    {
        for (int row = rank; row < size; row++)
            if (!matrix[row, size].IsZero)
                return Solution.WithoutRoots(SolutionKind.Inconsistent);

        return Solution.WithoutRoots(SolutionKind.Infinite);
    }

    private static BigInteger[,] ToIntegerRows(decimal[,] augmented, int size)
    {
        var result = new BigInteger[size, size + 1];
        for (int row = 0; row < size; row++)
        {
            int[] scales = new int[size + 1];
            for (int column = 0; column <= size; column++)
            {
                int[] bits = decimal.GetBits(augmented[row, column]);
                scales[column] = (bits[3] >> 16) & 0xFF;
                BigInteger magnitude = ((BigInteger)(uint)bits[2] << 64)
                    | ((BigInteger)(uint)bits[1] << 32) | (uint)bits[0];
                bool negative = bits[3] < 0;
                // В исходном уравнении A·X + B = 0, поэтому правая часть равна −B.
                result[row, column] = negative != (column == size) ? -magnitude : magnitude;
            }

            int scale = scales.Max();
            BigInteger divisor = BigInteger.Zero;
            for (int column = 0; column <= size; column++)
            {
                result[row, column] *= BigInteger.Pow(10, scale - scales[column]);
                divisor = BigInteger.GreatestCommonDivisor(divisor, result[row, column]);
            }

            if (divisor > BigInteger.One)
                for (int column = 0; column <= size; column++)
                    result[row, column] /= divisor;
        }

        return result;
    }

    private static MethodResult Measure(string name, Func<Solution> solve)
    {
        var stopwatch = Stopwatch.StartNew();
        Solution solution = solve();
        stopwatch.Stop();
        return new MethodResult(name, solution, stopwatch.Elapsed);
    }
}
