using System.Globalization;

namespace SlaeSolver;

internal sealed partial class MainForm : Form
{
    private static readonly CultureInfo Russian = CultureInfo.GetCultureInfo("ru-RU");
    private static readonly Color Ink = Color.FromArgb(32, 44, 60);
    private static readonly Color Error = Color.FromArgb(170, 40, 40);
    private static readonly Color WindowBackground = Color.FromArgb(244, 247, 251);
    private static readonly Color MatrixAccent = Color.FromArgb(77, 111, 150);
    private static readonly Font ComparisonFont = new("Segoe UI", 10.5f);
    private static readonly Font ExpandedGridFont = new("Segoe UI", 11.5f);

    private readonly DataGridView input = CreateGrid();
    private readonly Panel inputFrame = new() { Dock = DockStyle.Fill, Margin = Padding.Empty };
    private readonly DataGridView comparison = CreateGrid();
    private readonly DataGridView roots = CreateGrid();
    private readonly Panel workspace = new() { Dock = DockStyle.Fill };
    private readonly TableLayoutPanel layout = new() { ColumnCount = 2, RowCount = 2, Margin = Padding.Empty };
    private readonly ComboBox sizeInput = new()
    {
        DropDownStyle = ComboBoxStyle.DropDownList,
        Width = 60, Margin = new Padding(7, 3, 0, 0), AccessibleName = "Сколько параметров?"
    };
    private readonly Label status = CreateLabel("", Color.DimGray);
    private readonly Label solutionTitle = CreateLabel("", Ink, bold: true, fontSize: 12.5f);
    private readonly Label solutionNote = CreateLabel("", Color.DimGray, fontSize: 10.5f);
    private readonly Label rootsNote = CreateLabel("", Color.DimGray);
    private readonly Label rootsHint = CreateLabel("", Color.DimGray);
    private readonly MenuStrip menu = new();
    private readonly ToolStripMenuItem exportMenu = new("Экспорт") { Enabled = false };
    private readonly GroupBox inputGroup;
    private object[][]? exportRows;
    private bool updatingInput;

    public MainForm()
    {
        Text = "Методы решения СЛАУ";
        Font = new Font("Segoe UI", 9.5f);
        BackColor = WindowBackground;
        ForeColor = Ink;
        AutoScaleMode = AutoScaleMode.Dpi;
        Rectangle workArea = Screen.FromPoint(Cursor.Position).WorkingArea;
        MinimumSize = new Size(Math.Min(860, workArea.Width), Math.Min(560, workArea.Height));
        Size = new Size(Math.Min(1120, workArea.Width), Math.Min(650, workArea.Height));
        StartPosition = FormStartPosition.CenterScreen;

        menu.Items.Add("Рассчитать", null, async (_, _) => await CalculateAsync());
        menu.Items.Add("Очистить", null, (_, _) => ClearInput());
        var dataMenu = new ToolStripMenuItem("Данные");
        dataMenu.DropDownItems.Add("Сгенерировать случайные данные", null, (_, _) => LoadData(MatrixInput.CreateRandom(SizeOfSystem)));
        dataMenu.DropDownItems.Add("Загрузить пример", null, (_, _) => LoadSample());
        dataMenu.DropDownItems.Add(new ToolStripSeparator());
        dataMenu.DropDownItems.Add("Импорт из Excel…", null, async (_, _) => await ImportExcelAsync());
        dataMenu.DropDownItems.Add("Импорт из Google Таблиц…", null, async (_, _) => await TransferGoogleAsync(export: false));
        menu.Items.Add(dataMenu);
        exportMenu.DropDownItems.Add("Новый лист Excel…", null, async (_, _) => await ExportExcelAsync());
        exportMenu.DropDownItems.Add("Новый лист Google Таблиц…", null, async (_, _) => await TransferGoogleAsync(export: true));
        menu.Items.Add(exportMenu);
        MainMenuStrip = menu;

        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 240));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 152));
        inputGroup = BuildInput();
        layout.Controls.Add(inputGroup, 0, 0);
        layout.Controls.Add(BuildRoots(), 1, 0);
        var results = BuildResults();
        layout.Controls.Add(results, 0, 1);
        layout.SetColumnSpan(results, 2);
        workspace.Controls.Add(layout);
        workspace.Resize += (_, _) => LayoutWorkspace();

        Controls.Add(workspace);
        Controls.Add(menu);
        sizeInput.SelectedIndexChanged += (_, _) => ResizeInput();
        input.CellValueChanged += (_, args) =>
        {
            if (updatingInput || args.RowIndex < 0 || args.ColumnIndex < 0)
                return;

            input[args.ColumnIndex, args.RowIndex].ErrorText = "";
            InvalidateResult("Данные изменены. Нажмите «Рассчитать».");
        };
        LoadSample();
        Shown += async (_, _) => await CalculateAsync();
    }

    private GroupBox BuildInput()
    {
        var group = CreateGroup("Исходные данные", new Padding(0, 0, 7, 0));
        var settings = new TableLayoutPanel { Dock = DockStyle.Top, Height = 62, ColumnCount = 1, RowCount = 2 };
        settings.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
        settings.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        var dimensions = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill, WrapContents = false, Margin = Padding.Empty
        };
        dimensions.Controls.Add(new Label { Text = "Сколько параметров?", AutoSize = true, Margin = new Padding(0, 6, 0, 0) });
        sizeInput.Items.AddRange(Enumerable.Range(LinearSolver.MinSize, LinearSolver.MaxSize - LinearSolver.MinSize + 1).Cast<object>().ToArray());
        sizeInput.SelectedItem = 3;
        dimensions.Controls.Add(sizeInput);
        dimensions.Controls.Add(new Label { Text = "От 2 до 50", ForeColor = Color.DimGray, AutoSize = true, Margin = new Padding(9, 6, 0, 0) });
        settings.Controls.Add(dimensions, 0, 0);
        settings.Controls.Add(CreateLabel("A · X + B = 0", Ink, bold: true, fontSize: 14f), 0, 1);

        input.AccessibleName = "Матрица A и столбец B";
        input.Dock = DockStyle.None;
        input.BorderStyle = BorderStyle.None;
        input.RowHeadersVisible = true;
        input.RowHeadersWidth = 50;
        input.RowHeadersWidthSizeMode = DataGridViewRowHeadersWidthSizeMode.DisableResizing;
        input.RowTemplate.Height = 30;
        input.RowHeadersDefaultCellStyle.BackColor = WindowBackground;
        input.RowHeadersDefaultCellStyle.ForeColor = MatrixAccent;
        inputFrame.Controls.Add(input);
        inputFrame.Resize += (_, _) => LayoutMatrix();
        inputFrame.Paint += (_, args) => PaintMatrixFrame(args.Graphics);
        status.AccessibleRole = AccessibleRole.StatusBar;
        status.Dock = DockStyle.Bottom;
        status.Height = 36;
        group.Controls.Add(inputFrame);
        group.Controls.Add(status);
        group.Controls.Add(settings);
        return group;
    }

    private void LayoutWorkspace()
    {
        int Scale(int value) => (int)Math.Round(value * DeviceDpi / 96d);
        int width = Math.Max(0, workspace.ClientSize.Width - Scale(36));
        int count = Math.Max(2, input.Rows.Count);
        int headerHeight = Math.Max(Scale(36), ExpandedGridFont.Height + Scale(14));
        input.ColumnHeadersHeight = roots.ColumnHeadersHeight = comparison.ColumnHeadersHeight = headerHeight;
        int available = workspace.ClientSize.Height - Scale(222) - 2 * headerHeight;
        int methodHeight = Math.Clamp(available / (count + 3), Scale(30), Scale(68));
        int rowHeight = Math.Clamp((available - 3 * methodHeight) / count, Scale(30), Scale(88));
        bool expandedRows = rowHeight >= Scale(44) && width >= Scale(1050);
        input.Font = expandedRows ? ExpandedGridFont : Font;
        roots.Font = expandedRows ? ExpandedGridFont : Font;
        comparison.Font = expandedRows ? ExpandedGridFont : ComparisonFont;
        SetRowHeight(input, rowHeight);
        SetRowHeight(roots, rowHeight);
        SetRowHeight(comparison, methodHeight);
        comparison.Height = comparison.ColumnHeadersHeight + 3 * methodHeight + 2;

        int resultsHeight = Scale(50) + comparison.ColumnHeadersHeight + 3 * methodHeight;
        int maxHeight = workspace.ClientSize.Height - resultsHeight - Scale(24);
        int desired = Scale(140) + input.ColumnHeadersHeight + count * rowHeight;
        int groupsHeight = Math.Min(Math.Max(Scale(152), maxHeight), desired);
        int gap = Scale(6);
        int height = groupsHeight + resultsHeight + gap;
        int top = Scale(8);
        layout.RowStyles[0].Height = groupsHeight;
        layout.RowStyles[1].Height = resultsHeight + gap;
        layout.GetControlFromPosition(0, 1)!.Margin = new Padding(0, gap + Scale(10), 0, 0);
        layout.SetBounds((workspace.ClientSize.Width - width) / 2, top, width, height);
        LayoutMatrix();
        FitRoots();
    }

    private static void SetRowHeight(DataGridView grid, int height)
    {
        if (grid.RowTemplate.Height == height)
            return;

        grid.RowTemplate.Height = height;
        foreach (DataGridViewRow row in grid.Rows)
            row.Height = height;
    }

    private void LayoutMatrix()
    {
        int width = Math.Max(0, inputFrame.ClientSize.Width - 22);
        int naturalWidth = input.RowHeadersWidth + input.Columns.Cast<DataGridViewColumn>().Sum(column => column.MinimumWidth);
        int horizontalBar = naturalWidth > width ? SystemInformation.HorizontalScrollBarHeight : 0;
        int height = input.ColumnHeadersHeight + input.Rows.GetRowsHeight(DataGridViewElementStates.Visible) + horizontalBar;
        input.SetBounds((inputFrame.ClientSize.Width - width) / 2, 0, width, Math.Min(inputFrame.ClientSize.Height, height));
        inputFrame.Invalidate();
    }

    private void PaintMatrixFrame(Graphics graphics)
    {
        int top = input.ColumnHeadersHeight;
        int bottom = input.Bottom - 1;
        if (input.Controls.OfType<HScrollBar>().FirstOrDefault() is { Visible: true } scroll)
            bottom -= scroll.Height;
        if (bottom <= top + 2 || input.Width < 30)
            return;

        using var pen = new Pen(MatrixAccent, 2);
        int left = input.Left - 8;
        int right = input.Right + 7;
        graphics.DrawLines(pen, [new Point(left + 6, top), new Point(left, top), new Point(left, bottom), new Point(left + 6, bottom)]);
        graphics.DrawLines(pen, [new Point(right - 6, top), new Point(right, top), new Point(right, bottom), new Point(right - 6, bottom)]);
    }

    private GroupBox BuildResults()
    {
        var group = CreateGroup("Результаты расчёта", new Padding(0, 12, 0, 0));
        var content = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
        content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 29));
        content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 71));
        var summary = new Panel { Dock = DockStyle.Fill, Margin = new Padding(2, 0, 14, 0) };
        solutionTitle.Dock = DockStyle.Top;
        void FitTitle() => solutionTitle.Height = Math.Max(solutionTitle.Font.Height + 12,
            TextRenderer.MeasureText(solutionTitle.Text, solutionTitle.Font, new Size(Math.Max(1, summary.Width - 8), int.MaxValue),
                TextFormatFlags.WordBreak).Height + 10);
        summary.Resize += (_, _) => FitTitle();
        solutionTitle.TextChanged += (_, _) => FitTitle();
        solutionNote.TextAlign = ContentAlignment.TopLeft;
        summary.Controls.Add(solutionNote);
        summary.Controls.Add(solutionTitle);
        comparison.AccessibleName = "Время работы и результат каждого метода";
        comparison.ReadOnly = true;
        comparison.BorderStyle = BorderStyle.FixedSingle;
        comparison.Dock = DockStyle.Top;
        comparison.Font = ComparisonFont;
        comparison.ColumnHeadersHeight = 28;
        comparison.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        comparison.MultiSelect = false;
        comparison.Columns.Add(CreateColumn("Метод", 35));
        comparison.Columns.Add(CreateColumn("Время, мс", 22));
        comparison.Columns.Add(CreateColumn("Результат", 43));
        content.Controls.Add(summary, 0, 0);
        content.Controls.Add(comparison, 1, 0);
        group.Controls.Add(content);
        return group;
    }

    private GroupBox BuildRoots()
    {
        var group = CreateGroup("Корни уравнений", new Padding(7, 0, 0, 0));
        var gridFrame = new Panel { Dock = DockStyle.Fill };
        roots.AccessibleName = "Сравнение корней, полученных тремя методами";
        roots.ReadOnly = true;
        roots.Dock = DockStyle.Top;
        roots.BorderStyle = BorderStyle.FixedSingle;
        roots.RowTemplate.Height = 30;
        roots.Columns.Add(CreateColumn("Корень", 15));
        roots.Columns.Add(CreateColumn("Гаусса", 25));
        roots.Columns.Add(CreateColumn("Жордана — Гаусса", 35));
        roots.Columns.Add(CreateColumn("Крамера", 25));
        gridFrame.Resize += (_, _) => FitRoots();
        rootsNote.TextAlign = ContentAlignment.MiddleCenter;
        gridFrame.Controls.Add(rootsNote);
        gridFrame.Controls.Add(roots);
        var heading = CreateLabel("Вектор решения X", Ink, bold: true, fontSize: 14f);
        heading.Dock = DockStyle.Top;
        heading.Height = 62;
        heading.TextAlign = ContentAlignment.BottomLeft;
        heading.Padding = new Padding(0, 0, 0, 4);
        rootsHint.Dock = DockStyle.Bottom;
        rootsHint.Height = 36;
        group.Controls.Add(gridFrame);
        group.Controls.Add(rootsHint);
        group.Controls.Add(heading);
        return group;
    }

    private void FitRoots()
    {
        roots.Height = Math.Min(roots.Parent!.ClientSize.Height,
            roots.ColumnHeadersHeight + roots.Rows.GetRowsHeight(DataGridViewElementStates.Visible) + 2);
        roots.Visible = roots.Rows.Count > 0;
        rootsNote.Visible = roots.Rows.Count == 0;
    }

    private int SizeOfSystem => (int)sizeInput.SelectedItem!;

    private void ResizeInput()
    {
        input.EndEdit();
        int size = SizeOfSystem;
        int oldSize = input.Rows.Count;
        var previous = new object?[size, size + 1];
        int retained = Math.Min(size, oldSize);
        for (int row = 0; row < retained; row++)
        {
            for (int column = 0; column < retained; column++)
                previous[row, column] = input[column, row].Value;
            previous[row, size] = input[oldSize, row].Value;
        }

        updatingInput = true;
        input.SuspendLayout();
        try
        {
            input.Columns.Clear();
            for (int column = 0; column <= size; column++)
            {
                var cell = CreateColumn(column < size ? $"x{column + 1}" : "B", 1);
                cell.MinimumWidth = 63;
                cell.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                if (column == size)
                {
                    cell.DefaultCellStyle.BackColor = Color.FromArgb(232, 243, 252);
                    cell.HeaderCell.Style.BackColor = Color.FromArgb(204, 223, 244);
                    cell.HeaderCell.Style.SelectionBackColor = cell.HeaderCell.Style.BackColor;
                    cell.HeaderCell.ToolTipText = "Свободный член в уравнении A · X + B = 0";
                }
                if (column == size - 1)
                    cell.DividerWidth = 2;
                input.Columns.Add(cell);
            }
            input.Rows.Add(size);
            for (int row = 0; row < size; row++)
            {
                input.Rows[row].HeaderCell.Value = (row + 1).ToString(Russian);
                for (int column = 0; column <= size; column++)
                    input[column, row].Value = previous[row, column];
            }
        }
        finally
        {
            input.ResumeLayout();
            updatingInput = false;
        }

        LayoutWorkspace();
        InvalidateResult($"Введите {size} уравнений с {size} переменными.");
    }

    private void LoadSample()
    {
        decimal[,] sample = { { 0, 2, 1, 3.5m }, { 1, -2, -3, -4 }, { 2, 3, 1, 2.5m } };
        LoadData(sample);
    }

    private void LoadData(decimal[,] values)
    {
        input.CancelEdit();
        sizeInput.SelectedItem = values.GetLength(0);
        if (input.Rows.Count == 0)
            ResizeInput();

        updatingInput = true;
        try
        {
            for (int row = 0; row < SizeOfSystem; row++)
            for (int column = 0; column <= SizeOfSystem; column++)
            {
                input[column, row].ErrorText = "";
                input[column, row].Value = values[row, column].ToString("G29", Russian);
            }
        }
        finally
        {
            updatingInput = false;
        }

        InvalidateResult("Данные готовы. Нажмите «Рассчитать».");
    }

    private void ClearInput()
    {
        input.CancelEdit();
        updatingInput = true;
        try
        {
            foreach (DataGridViewRow row in input.Rows)
            foreach (DataGridViewCell cell in row.Cells)
            {
                cell.Value = null;
                cell.ErrorText = "";
            }
        }
        finally
        {
            updatingInput = false;
        }
        InvalidateResult("Введите данные и нажмите «Рассчитать».");
        input.Focus();
    }

    private async Task CalculateAsync()
    {
        if (!menu.Enabled)
            return;

        int size = SizeOfSystem;
        if (!input.EndEdit())
            return;

        var values = new decimal[size, size + 1];
        for (int row = 0; row < size; row++)
        for (int column = 0; column <= size; column++)
        {
            DataGridViewCell cell = input[column, row];
            if (MatrixInput.TryParseNumber(cell.Value?.ToString(), out values[row, column]))
                continue;

            string name = column == size ? "B" : $"x{column + 1}";
            InvalidateResult($"Уравнение {row + 1}, столбец {name}. Проверьте число и его точность.", Error);
            cell.ErrorText = "Введите число. Дробную часть можно отделить запятой или точкой.";
            input.CurrentCell = cell;
            input.Focus();
            return;
        }

        InvalidateResult("Выполняется расчёт…");
        SetBusy(true);
        try
        {
            MethodResult[] results = await LinearSolver.SolveAsync(values);
            if (!IsDisposed && !Disposing)
                ShowResults(results, values);
        }
        finally
        {
            if (!IsDisposed && !Disposing)
                SetBusy(false);
        }
    }

    private void ShowResults(MethodResult[] results, decimal[,] values)
    {
        int size = values.GetLength(0);
        foreach (MethodResult result in results)
            comparison.Rows.Add(result.Name, result.Elapsed.TotalMilliseconds.ToString("F4", Russian), result.Solution.Kind switch
            {
                SolutionKind.Unique => "Единственное решение",
                SolutionKind.Inconsistent => "Нет решений",
                SolutionKind.Infinite => "Бесконечно много",
                _ => "Неприменим (det A = 0)"
            });
        comparison.ClearSelection();

        status.Text = $"Уравнений: {size}. Переменных: {size}.";
        Solution solution = results[0].Solution;
        if (solution.Kind != SolutionKind.Unique)
        {
            solutionTitle.Text = solution.Kind == SolutionKind.Inconsistent ? "Нет решений" : "Бесконечно много решений";
            solutionNote.Text = "Матрица коэффициентов вырождена.\nМетод Крамера применим при det A ≠ 0.";
            rootsNote.Text = "У системы отсутствует единственный набор корней.";
            return;
        }

        Solution jordan = results[1].Solution;
        Solution cramer = results[2].Solution;
        bool sameRoots = solution.Roots.SequenceEqual(jordan.Roots) && solution.Roots.SequenceEqual(cramer.Roots);
        solutionTitle.Text = sameRoots ? "Корни совпадают" : "Результаты различаются";
        solutionNote.Text = sameRoots ? "Все три метода дали одинаковые значения." : "Сравните значения в таблице корней.";
        rootsHint.Text = "Наведите на ячейку, чтобы увидеть точную дробь.";

        for (int i = 0; i < size; i++)
        {
            DataGridViewRow row = roots.Rows[roots.Rows.Add($"x{i + 1}")];
            for (int method = 0; method < results.Length; method++)
            {
                Fraction[] methodRoots = results[method].Solution.Roots;
                if (i >= methodRoots.Length)
                    continue;

                row.Cells[method + 1].Value = methodRoots[i].Format(Russian);
                row.Cells[method + 1].ToolTipText = methodRoots[i].ToString();
            }
        }
        roots.ClearSelection();
        FitRoots();

        if (sameRoots)
        {
            exportRows = MatrixInput.BuildExport(values, solution.Roots);
            exportMenu.Enabled = true;
        }
    }

    private void InvalidateResult(string message, Color? color = null)
    {
        exportRows = null;
        exportMenu.Enabled = false;
        comparison.Rows.Clear();
        roots.Rows.Clear();
        solutionTitle.Text = "Сравнение методов";
        solutionNote.Text = "";
        rootsHint.Text = "";
        rootsNote.Text = "Нажмите «Рассчитать», чтобы получить корни.";
        FitRoots();
        SetStatus(message, color);
    }

    private void SetStatus(string message, Color? color = null)
    {
        status.Text = message;
        status.ForeColor = color ?? Color.DimGray;
    }

    private void SetBusy(bool busy)
    {
        inputGroup.Enabled = !busy;
        menu.Enabled = !busy;
        UseWaitCursor = busy;
    }

    private static GroupBox CreateGroup(string title, Padding margin) => new()
    {
        Text = title, Dock = DockStyle.Fill, Margin = margin, Padding = new Padding(13, 8, 13, 10)
    };

    private static Label CreateLabel(string text, Color color, bool bold = false, float fontSize = 9.5f) => new()
    {
        Text = text, Dock = DockStyle.Fill, Margin = Padding.Empty,
        ForeColor = color, Font = new Font("Segoe UI", fontSize, bold ? FontStyle.Bold : FontStyle.Regular),
        TextAlign = ContentAlignment.MiddleLeft
    };

    private static DataGridView CreateGrid() => new()
    {
        Dock = DockStyle.Fill, Margin = Padding.Empty,
        BackgroundColor = Color.White, BorderStyle = BorderStyle.None,
        GridColor = Color.FromArgb(217, 225, 234), RowHeadersVisible = false,
        AllowUserToAddRows = false, AllowUserToDeleteRows = false,
        AllowUserToResizeRows = false, EnableHeadersVisualStyles = false,
        ColumnHeadersHeight = 28, ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
        RowTemplate = { Height = 25 },
        ColumnHeadersDefaultCellStyle =
        {
            Alignment = DataGridViewContentAlignment.MiddleLeft, WrapMode = DataGridViewTriState.False,
            BackColor = Color.FromArgb(226, 236, 248), ForeColor = Ink,
            SelectionBackColor = Color.FromArgb(226, 236, 248), SelectionForeColor = Ink
        },
        DefaultCellStyle =
        {
            BackColor = Color.White, ForeColor = Ink,
            SelectionBackColor = Color.FromArgb(199, 223, 247), SelectionForeColor = Ink
        }
    };

    private static DataGridViewTextBoxColumn CreateColumn(string title, float weight) => new()
    {
        HeaderText = title, AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
        FillWeight = weight, SortMode = DataGridViewColumnSortMode.NotSortable
    };
}
