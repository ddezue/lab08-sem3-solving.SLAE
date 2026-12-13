using System.Diagnostics;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Web;
using Microsoft.VisualBasic.FileIO;

namespace SlaeSolver;

internal sealed record GoogleSheetLink(string SpreadsheetId, int? SheetId)
{
    public static bool TryParse(string text, out GoogleSheetLink? link)
    {
        link = null;
        if (!Uri.TryCreate(text.Trim(), UriKind.Absolute, out Uri? uri) ||
            uri.Scheme != Uri.UriSchemeHttps || uri.Host != "docs.google.com")
            return false;

        Match path = Regex.Match(uri.AbsolutePath, @"^/spreadsheets/(?:u/\d+/)?d/([A-Za-z0-9_-]+)(?:/|$)");
        if (!path.Success)
            return false;

        string? gid = HttpUtility.ParseQueryString(uri.Fragment.TrimStart('#'))["gid"]
            ?? HttpUtility.ParseQueryString(uri.Query)["gid"];
        int? sheetId = null;
        if (gid is not null)
        {
            if (!int.TryParse(gid, out int id) || id < 0)
                return false;
            sheetId = id;
        }

        link = new GoogleSheetLink(path.Groups[1].Value, sheetId);
        return true;
    }
}

internal sealed record GoogleToken(string AccessToken, DateTimeOffset ExpiresAt)
{
    public bool CanUse => ExpiresAt > DateTimeOffset.UtcNow.AddMinutes(1);
}

internal sealed class GoogleSignInExpiredException() : Exception("Сеанс Google истёк. Повторите вход.");

internal sealed class GoogleSheets(HttpClient http)
{
    public async Task<decimal[,]?> ReadPublicAsync(GoogleSheetLink link, CancellationToken cancellation)
    {
        string url = $"https://docs.google.com/spreadsheets/d/{link.SpreadsheetId}/export?format=csv";
        if (link.SheetId is int gid)
            url += $"&gid={gid}";
        using var response = await http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, cancellation);
        if (response.StatusCode is HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden ||
            response.Content.Headers.ContentType?.MediaType == "text/html")
            return null;

        response.EnsureSuccessStatusCode();
        await response.Content.LoadIntoBufferAsync(2_000_000, cancellation);
        string csv = await response.Content.ReadAsStringAsync(cancellation);
        using var parser = new TextFieldParser(new StringReader(csv));
        parser.SetDelimiters(",");
        var rows = new List<string?[]>();
        try
        {
            while (!parser.EndOfData)
            {
                rows.Add(parser.ReadFields() ?? []);
                if (rows.Count > LinearSolver.MaxSize + 1)
                    throw new InvalidDataException("Слишком много строк. Максимальный размер матрицы — 50×50.");
            }
        }
        catch (MalformedLineException)
        {
            throw new InvalidDataException("Не удалось прочитать строки CSV из Google Таблиц.");
        }
        return MatrixInput.ReadSheet(rows);
    }

    private const string Api = "https://sheets.googleapis.com/v4/spreadsheets/";
    private const string Scope = "https://www.googleapis.com/auth/spreadsheets";

    public async Task<GoogleToken> AuthorizeAsync(string credentialFile, CancellationToken cancellationToken)
    {
        using JsonDocument credentials = JsonDocument.Parse(await File.ReadAllTextAsync(credentialFile, cancellationToken));
        if (credentials.RootElement.ValueKind != JsonValueKind.Object ||
            !credentials.RootElement.TryGetProperty("installed", out var installed) ||
            installed.ValueKind != JsonValueKind.Object ||
            !installed.TryGetProperty("client_id", out var id) || id.ValueKind != JsonValueKind.String ||
            string.IsNullOrWhiteSpace(id.GetString()) ||
            !installed.TryGetProperty("client_secret", out var secret) || secret.ValueKind != JsonValueKind.String ||
            string.IsNullOrWhiteSpace(secret.GetString()))
            throw new InvalidDataException("Выберите JSON OAuth-клиента Google с типом Desktop app.");

        string verifier = Secret();
        string challenge = Base64Url(SHA256.HashData(Encoding.ASCII.GetBytes(verifier)));
        string state = Secret();
        using var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        string redirect = $"http://127.0.0.1:{((IPEndPoint)listener.LocalEndpoint).Port}/oauth2/";

        using var query = new FormUrlEncodedContent(new Dictionary<string, string>
        {
            ["client_id"] = id.GetString()!,
            ["redirect_uri"] = redirect,
            ["response_type"] = "code",
            ["scope"] = Scope,
            ["state"] = state,
            ["code_challenge"] = challenge,
            ["code_challenge_method"] = "S256"
        });
        string signInUrl = "https://accounts.google.com/o/oauth2/v2/auth?" +
            await query.ReadAsStringAsync(cancellationToken);
        using var browser = Process.Start(new ProcessStartInfo(signInUrl) { UseShellExecute = true });
        string code = await ReceiveCodeAsync(listener, state, cancellationToken);

        using var payload = new FormUrlEncodedContent(new Dictionary<string, string>
        {
            ["client_id"] = id.GetString()!,
            ["client_secret"] = secret.GetString()!,
            ["code"] = code,
            ["code_verifier"] = verifier,
            ["redirect_uri"] = redirect,
            ["grant_type"] = "authorization_code"
        });
        using HttpResponseMessage response = await http.PostAsync("https://oauth2.googleapis.com/token", payload, cancellationToken);
        if (!response.IsSuccessStatusCode)
            throw new InvalidDataException("Google не подтвердил авторизацию. Проверьте OAuth-клиент и повторите вход.");

        using JsonDocument token = await ReadJsonAsync(response, cancellationToken);
        var root = token.RootElement;
        return new GoogleToken(root.GetProperty("access_token").GetString()!,
            DateTimeOffset.UtcNow.AddSeconds(root.GetProperty("expires_in").GetInt32()));
    }

    public async Task<decimal[,]> ImportAsync(GoogleSheetLink link, GoogleToken token, CancellationToken cancellationToken)
    {
        string fields = Uri.EscapeDataString("sheets(properties(sheetId,title,sheetType,gridProperties))");
        using JsonDocument metadata = await SendAsync(HttpMethod.Get,
            $"{Api}{link.SpreadsheetId}?fields={fields}", token, null, cancellationToken);
        JsonElement[] sheets = metadata.RootElement.GetProperty("sheets").EnumerateArray()
            .Select(sheet => sheet.GetProperty("properties"))
            .Where(sheet => sheet.GetProperty("sheetType").GetString() == "GRID").ToArray();
        JsonElement sheet = sheets.FirstOrDefault(candidate => link.SheetId is null ||
            candidate.GetProperty("sheetId").GetInt32() == link.SheetId);
        if (sheet.ValueKind == JsonValueKind.Undefined)
            throw new InvalidDataException("По ссылке не найден лист с ячейками.");

        string title = sheet.GetProperty("title").GetString()!.Replace("'", "''");
        JsonElement grid = sheet.GetProperty("gridProperties");
        int height = Math.Min(LinearSolver.MaxSize + 2, grid.GetProperty("rowCount").GetInt32());
        int width = Math.Min(LinearSolver.MaxSize + 3, grid.GetProperty("columnCount").GetInt32());
        string range = Uri.EscapeDataString($"'{title}'!A1:{MatrixInput.ColumnName(width)}{height}");
        using JsonDocument table = await SendAsync(HttpMethod.Get,
            $"{Api}{link.SpreadsheetId}/values/{range}?valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=FORMATTED_STRING",
            token, null, cancellationToken);
        string?[][] rows = table.RootElement.TryGetProperty("values", out JsonElement values)
            ? values.EnumerateArray().Select(row => row.EnumerateArray().Select(ReadCell).ToArray()).ToArray()
            : [];
        return MatrixInput.ReadSheet(rows);
    }

    public async Task<Uri> ExportAsync(
        GoogleSheetLink link, GoogleToken token, object[][] rows, CancellationToken cancellationToken)
    {
        int sheetId = RandomNumberGenerator.GetInt32(1, int.MaxValue);
        string title = "Решение СЛАУ " + Guid.NewGuid().ToString("N")[..8];
        var requests = new object[]
        {
            new
            {
                addSheet = new
                {
                    properties = new { sheetId, title, gridProperties = new { rowCount = rows.Length, columnCount = rows[0].Length, frozenRowCount = 1 } }
                }
            },
            new
            {
                updateCells = new
                {
                    start = new { sheetId, rowIndex = 0, columnIndex = 0 },
                    rows = rows.Select(row => new { values = row.Select(cell => new { userEnteredValue = WriteCell(cell) }) }),
                    fields = "userEnteredValue"
                }
            }
        };
        using JsonDocument result = await SendAsync(HttpMethod.Post, $"{Api}{link.SpreadsheetId}:batchUpdate",
            token, new { requests }, cancellationToken);
        return new Uri($"https://docs.google.com/spreadsheets/d/{link.SpreadsheetId}/edit#gid={sheetId}");
    }

    private async Task<JsonDocument> SendAsync(
        HttpMethod method, string uri, GoogleToken token, object? payload, CancellationToken cancellationToken)
    {
        using var request = new HttpRequestMessage(method, uri);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token.AccessToken);
        if (payload is not null)
            request.Content = JsonContent.Create(payload);

        using HttpResponseMessage response = await http.SendAsync(request, cancellationToken);
        if (response.StatusCode == HttpStatusCode.Unauthorized)
            throw new GoogleSignInExpiredException();
        if (!response.IsSuccessStatusCode)
            throw new InvalidDataException(response.StatusCode switch
            {
                HttpStatusCode.Forbidden => "Google отказал в доступе. Проверьте права на таблицу и включение Google Sheets API.",
                HttpStatusCode.NotFound => "Таблица Google не найдена. Проверьте ссылку и доступ.",
                _ => $"Google Sheets API вернул ошибку ({(int)response.StatusCode}). Проверьте таблицу и повторите операцию."
            });

        return await ReadJsonAsync(response, cancellationToken);
    }

    private static async Task<JsonDocument> ReadJsonAsync(HttpResponseMessage response, CancellationToken cancellationToken)
    {
        await using Stream content = await response.Content.ReadAsStreamAsync(cancellationToken);
        return await JsonDocument.ParseAsync(content, cancellationToken: cancellationToken);
    }

    private static string? ReadCell(JsonElement cell) => cell.ValueKind switch
    {
        JsonValueKind.String => cell.GetString(),
        JsonValueKind.Number => cell.GetRawText(),
        JsonValueKind.Null => null,
        _ => "Недопустимый тип данных"
    };

    private static object WriteCell(object value) => value switch
    {
        decimal number => new { numberValue = number },
        double number => new { numberValue = number },
        string text => new { stringValue = text },
        _ => throw new ArgumentException("Неподдерживаемый тип ячейки.", nameof(value))
    };

    private static string Secret() => Base64Url(RandomNumberGenerator.GetBytes(32));

    private static string Base64Url(byte[] bytes) => Convert.ToBase64String(bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_');

    private static async Task<string> ReceiveCodeAsync(TcpListener listener, string state, CancellationToken cancellationToken)
    {
        while (true)
        {
            using TcpClient connection = await listener.AcceptTcpClientAsync(cancellationToken);
            await using NetworkStream stream = connection.GetStream();
            using var reader = new StreamReader(stream, Encoding.ASCII, leaveOpen: true);
            using var readTimeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            readTimeout.CancelAfter(TimeSpan.FromSeconds(5));
            string? requestLine;
            try
            {
                requestLine = await reader.ReadLineAsync(readTimeout.Token);
            }
            catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
            {
                continue;
            }

            string[] parts = requestLine?.Split(' ') ?? [];
            var query = parts.Length == 3 && parts[0] == "GET" && parts[1].StartsWith("/oauth2/?", StringComparison.Ordinal)
                ? HttpUtility.ParseQueryString(parts[1]["/oauth2/".Length..]) : null;
            bool matches = query?["state"] == state;
            string? code = matches ? query!["code"] : null;
            string message = matches
                ? code is not null ? "Доступ подтверждён. Вернитесь в приложение." : "Доступ не предоставлен. Вернитесь в приложение."
                : "Этот запрос не относится к текущему входу.";
            byte[] body = Encoding.UTF8.GetBytes(message);
            string status = matches ? "200 OK" : "400 Bad Request";
            byte[] headers = Encoding.ASCII.GetBytes($"HTTP/1.1 {status}\r\nContent-Type: text/plain; charset=utf-8\r\nContent-Length: {body.Length}\r\nConnection: close\r\n\r\n");
            try
            {
                await stream.WriteAsync(headers, cancellationToken);
                await stream.WriteAsync(body, cancellationToken);
            }
            catch (IOException) when (!cancellationToken.IsCancellationRequested)
            {
                // Browser closure does not invalidate a code already received.
            }
            if (matches)
                return code ?? throw new InvalidDataException("Доступ к Google Таблицам отменён.");
        }
    }
}
