using System.ComponentModel;
using System.Net.Http;
using System.Net.Sockets;
using System.Text.Json;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using Microsoft.VisualBasic;

namespace SlaeSolver;

internal sealed partial class MainForm
{
    private const string ExcelFilter = "Книга Excel (*.xlsx)|*.xlsx";
    private static readonly HttpClient GoogleHttp = new() { Timeout = TimeSpan.FromSeconds(35) };
    private readonly GoogleSheets googleSheets = new(GoogleHttp);
    private GoogleToken? googleToken;
    private string? googleCredentials;
    private string lastGoogleLink = "";

    private async Task ImportExcelAsync()
    {
        using var picker = new OpenFileDialog { Filter = ExcelFilter, Title = "Выберите книгу Excel" };
        if (picker.ShowDialog(this) != DialogResult.OK)
            return;

        string path = picker.FileName;
        await RunTransferAsync("Чтение книги Excel…", async cancellation =>
        {
            string[] names = await Task.Run(() => ExcelSheets.List(path), cancellation);
            if (names.Length == 0)
                throw new InvalidDataException("В книге нет листов с ячейками.");

            string? name = names.Length == 1 ? names[0] : SelectExcelSheet(names);
            if (name is null)
            {
                SetStatus("Импорт отменён.");
                return;
            }

            LoadData(await Task.Run(() => ExcelSheets.Import(path, name), cancellation));
        });
    }

    private async Task ExportExcelAsync()
    {
        if (!input.EndEdit() || exportRows is not { } rows)
            return;

        using var picker = new SaveFileDialog
        {
            Filter = ExcelFilter, DefaultExt = "xlsx", AddExtension = true,
            Title = "Выберите существующую книгу или имя новой",
            FileName = "Решение СЛАУ.xlsx", OverwritePrompt = false
        };
        if (picker.ShowDialog(this) != DialogResult.OK)
            return;

        string path = picker.FileName;
        if (!string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
        {
            SetStatus("Для экспорта выберите книгу с расширением .xlsx.", Error);
            return;
        }

        await RunTransferAsync("Запись книги Excel…", async cancellation =>
        {
            await Task.Run(() => ExcelSheets.Export(path, rows), cancellation);
            SetStatus("Матрица A и векторы B и X сохранены на новом листе Excel.");
        });
    }

    private async Task TransferGoogleAsync(bool export)
    {
        if (export && !input.EndEdit())
            return;
        object[][]? rows = export ? exportRows : null;
        if (export && rows is null)
            return;

        string caption = export ? "Экспорт в Google Таблицы" : "Импорт из Google Таблиц";
        string text = Interaction.InputBox("Вставьте ссылку на таблицу Google.", caption, lastGoogleLink);
        if (string.IsNullOrWhiteSpace(text))
            return;
        if (!GoogleSheetLink.TryParse(text, out GoogleSheetLink? link) || link is null)
        {
            SetStatus("Укажите ссылку вида https://docs.google.com/spreadsheets/d/…", Error);
            return;
        }

        lastGoogleLink = text.Trim();
        await RunTransferAsync("Подключение к Google Таблицам…", async cancellation =>
        {
            if (googleToken?.CanUse != true)
            {
                if (!export && await googleSheets.ReadPublicAsync(link, cancellation) is { } data)
                {
                    LoadData(data);
                    return;
                }
                if (googleCredentials is null)
                {
                    using var picker = new OpenFileDialog
                    {
                        Filter = "JSON OAuth-клиента (*.json)|*.json",
                        Title = "Выберите JSON OAuth-клиента Google с типом Desktop app"
                    };
                    UseWaitCursor = false;
                    if (picker.ShowDialog(this) != DialogResult.OK)
                    {
                        SetStatus("Подключение отменено.");
                        return;
                    }
                    UseWaitCursor = true;
                    googleCredentials = picker.FileName;
                }
                SetStatus("Подтвердите доступ к таблицам в браузере.");
                try
                {
                    googleToken = await googleSheets.AuthorizeAsync(googleCredentials!, cancellation);
                }
                catch
                {
                    googleCredentials = null;
                    throw;
                }
            }

            try
            {
                if (rows is not null)
                {
                    SetStatus("Запись на новый лист Google Таблиц…");
                    await googleSheets.ExportAsync(link, googleToken, rows, cancellation);
                    SetStatus("Матрица A и векторы B и X сохранены на новом листе Google Таблиц.");
                }
                else
                {
                    SetStatus("Чтение листа Google Таблиц…");
                    LoadData(await googleSheets.ImportAsync(link, googleToken, cancellation));
                }
            }
            catch (GoogleSignInExpiredException)
            {
                googleToken = null;
                throw;
            }
        });
    }

    private async Task RunTransferAsync(string message, Func<CancellationToken, Task> work)
    {
        SetBusy(true);
        SetStatus(message);
        using var timeout = new CancellationTokenSource(TimeSpan.FromMinutes(3));
        FormClosedEventHandler cancel = (_, _) => timeout.Cancel();
        FormClosed += cancel;
        try
        {
            await work(timeout.Token);
        }
        catch (OperationCanceledException)
        {
            if (!IsDisposed && !Disposing)
                SetStatus("Истекло время ожидания. Повторите операцию.", Error);
        }
        catch (Exception exception) when (exception is InvalidDataException or GoogleSignInExpiredException)
        {
            if (!IsDisposed && !Disposing)
                SetStatus(exception.Message, Error);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or OpenXmlPackageException
            or XmlException or JsonException or HttpRequestException or SocketException or Win32Exception
            or ArgumentException or InvalidOperationException or KeyNotFoundException or FormatException
            or OverflowException or NotSupportedException or System.IO.FileFormatException)
        {
            if (!IsDisposed && !Disposing)
                SetStatus("Не удалось обработать таблицу. Проверьте формат, доступ и подключение.", Error);
        }
        finally
        {
            FormClosed -= cancel;
            if (!IsDisposed && !Disposing)
                SetBusy(false);
        }
    }

    private string? SelectExcelSheet(string[] names)
    {
        using var dialog = new Form
        {
            Text = "Лист Excel", Font = Font, ForeColor = Ink, BackColor = WindowBackground,
            ClientSize = new Size(380, 112), FormBorderStyle = FormBorderStyle.FixedDialog,
            StartPosition = FormStartPosition.CenterParent, ShowInTaskbar = false, MinimizeBox = false, MaximizeBox = false
        };
        var panel = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(12), ColumnCount = 1, RowCount = 3 };
        panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 23));
        panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
        panel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        panel.Controls.Add(CreateLabel("Выберите лист с матрицей A и столбцом B.", Color.DimGray), 0, 0);
        var sheets = new ComboBox
        {
            Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, AccessibleName = "Лист книги Excel"
        };
        sheets.Items.AddRange(names);
        sheets.SelectedIndex = 0;
        panel.Controls.Add(sheets, 0, 1);
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty, FlowDirection = FlowDirection.RightToLeft };
        var cancel = new Button { Text = "Отмена", DialogResult = DialogResult.Cancel, AutoSize = true };
        var accept = new Button { Text = "Загрузить", DialogResult = DialogResult.OK, AutoSize = true };
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(accept);
        panel.Controls.Add(buttons, 0, 2);
        dialog.Controls.Add(panel);
        dialog.AcceptButton = accept;
        dialog.CancelButton = cancel;
        return dialog.ShowDialog(this) == DialogResult.OK ? (string?)sheets.SelectedItem : null;
    }
}
