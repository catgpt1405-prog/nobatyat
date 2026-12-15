using System.Net;
using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace YarBotNobat;

internal sealed class TelegramDesktopRequest
{
    [JsonPropertyName("case_code")] public string CaseCode { get; set; } = "";
    [JsonPropertyName("telegram_id")] public string TelegramId { get; set; } = "";
    [JsonPropertyName("status")] public string Status { get; set; } = "";
    [JsonPropertyName("payment_status")] public string PaymentStatus { get; set; } = "";
    [JsonPropertyName("created_at")] public string CreatedAt { get; set; } = "";
    [JsonPropertyName("updated_at")] public string UpdatedAt { get; set; } = "";
    [JsonPropertyName("has_payment_receipt")] public bool HasPaymentReceipt { get; set; }
    [JsonPropertyName("payload")] public Dictionary<string, JsonElement> Payload { get; set; } = new(StringComparer.OrdinalIgnoreCase);

    public string Get(string key)
    {
        if (!Payload.TryGetValue(key, out JsonElement value)) return "";
        return value.ValueKind switch
        {
            JsonValueKind.String => value.GetString() ?? "",
            JsonValueKind.True => "بله",
            JsonValueKind.False => "خیر",
            JsonValueKind.Number => value.ToString(),
            JsonValueKind.Null or JsonValueKind.Undefined => "",
            _ => value.ToString()
        };
    }
}

internal sealed class TelegramDesktopRequestsResponse
{
    [JsonPropertyName("ok")] public bool Ok { get; set; }
    [JsonPropertyName("requests")] public List<TelegramDesktopRequest> Requests { get; set; } = [];
    [JsonPropertyName("error")] public string Error { get; set; } = "";
}

internal sealed class TelegramDesktopPairResponse
{
    [JsonPropertyName("ok")] public bool Ok { get; set; }
    [JsonPropertyName("token")] public string Token { get; set; } = "";
    [JsonPropertyName("client_id")] public string ClientId { get; set; } = "";
    [JsonPropertyName("error")] public string Error { get; set; } = "";
}

internal sealed class TelegramDesktopPaymentInstructionsResponse
{
    [JsonPropertyName("ok")] public bool Ok { get; set; }
    [JsonPropertyName("value")] public string Value { get; set; } = "";
    [JsonPropertyName("error")] public string Error { get; set; } = "";
}

internal sealed class TelegramDesktopApiException(string message, HttpStatusCode statusCode) : Exception(message)
{
    public HttpStatusCode StatusCode { get; } = statusCode;
}

internal static class TelegramDesktopApi
{
    private static readonly HttpClient Client = new() { Timeout = TimeSpan.FromSeconds(45) };
    private static readonly JsonSerializerOptions JsonOptions = new(JsonSerializerDefaults.Web);

    private static HttpRequestMessage CreateRequest(HttpMethod method, string baseUrl, string token, string path)
    {
        if (!Uri.TryCreate(baseUrl.Trim().TrimEnd('/') + path, UriKind.Absolute, out Uri? uri) ||
            uri.Scheme != Uri.UriSchemeHttps)
            throw new InvalidOperationException("نشانی API باید یک URL معتبر HTTPS باشد.");

        var request = new HttpRequestMessage(method, uri);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
        return request;
    }

    private static async Task EnsureSuccessAsync(HttpResponseMessage response, CancellationToken cancellationToken)
    {
        if (response.IsSuccessStatusCode) return;
        string body = await response.Content.ReadAsStringAsync(cancellationToken);
        string message = "ارتباط با ربات ناموفق بود (" + (int)response.StatusCode + ").";
        try
        {
            using JsonDocument document = JsonDocument.Parse(body);
            if (document.RootElement.TryGetProperty("error", out JsonElement error) && error.ValueKind == JsonValueKind.String)
                message += Environment.NewLine + error.GetString();
        }
        catch (JsonException) { }
        throw new TelegramDesktopApiException(message, response.StatusCode);
    }

    public static async Task<string> PairAsync(string baseUrl, string pairingCode, string clientName, CancellationToken cancellationToken = default)
    {
        if (!Uri.TryCreate(baseUrl.Trim().TrimEnd('/') + "/api/desktop/pair", UriKind.Absolute, out Uri? uri) ||
            uri.Scheme != Uri.UriSchemeHttps)
            throw new InvalidOperationException("نشانی API باید یک URL معتبر HTTPS باشد.");

        using var request = new HttpRequestMessage(HttpMethod.Post, uri)
        {
            Content = JsonContent.Create(new { code = pairingCode.Trim(), client_name = clientName }, options: JsonOptions)
        };
        using HttpResponseMessage response = await Client.SendAsync(request, cancellationToken);
        await EnsureSuccessAsync(response, cancellationToken);
        await using Stream stream = await response.Content.ReadAsStreamAsync(cancellationToken);
        TelegramDesktopPairResponse? result = await JsonSerializer.DeserializeAsync<TelegramDesktopPairResponse>(stream, JsonOptions, cancellationToken);
        if (result?.Ok != true || result.Token.Length < 40)
            throw new InvalidOperationException(result?.Error ?? "پاسخ جفت‌سازی معتبر نیست.");
        return result.Token;
    }

    public static async Task<string> GetPaymentInstructionsAsync(string baseUrl, string token, CancellationToken cancellationToken = default)
    {
        using HttpRequestMessage request = CreateRequest(HttpMethod.Get, baseUrl, token, "/api/desktop/settings/payment-instructions");
        using HttpResponseMessage response = await Client.SendAsync(request, cancellationToken);
        await EnsureSuccessAsync(response, cancellationToken);
        await using Stream stream = await response.Content.ReadAsStreamAsync(cancellationToken);
        TelegramDesktopPaymentInstructionsResponse? result = await JsonSerializer.DeserializeAsync<TelegramDesktopPaymentInstructionsResponse>(stream, JsonOptions, cancellationToken);
        if (result?.Ok != true) throw new InvalidOperationException(result?.Error ?? "پاسخ راهنمای پرداخت معتبر نیست.");
        return result.Value ?? "";
    }

    public static async Task SavePaymentInstructionsAsync(string baseUrl, string token, string value, CancellationToken cancellationToken = default)
    {
        using HttpRequestMessage request = CreateRequest(HttpMethod.Put, baseUrl, token, "/api/desktop/settings/payment-instructions");
        request.Content = JsonContent.Create(new { value }, options: JsonOptions);
        using HttpResponseMessage response = await Client.SendAsync(request, cancellationToken);
        await EnsureSuccessAsync(response, cancellationToken);
    }

    public static async Task<List<TelegramDesktopRequest>> GetRequestsAsync(string baseUrl, string token, CancellationToken cancellationToken = default)
    {
        using HttpRequestMessage request = CreateRequest(HttpMethod.Get, baseUrl, token, "/api/desktop/requests");
        using HttpResponseMessage response = await Client.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, cancellationToken);
        await EnsureSuccessAsync(response, cancellationToken);
        await using Stream stream = await response.Content.ReadAsStreamAsync(cancellationToken);
        TelegramDesktopRequestsResponse? result = await JsonSerializer.DeserializeAsync<TelegramDesktopRequestsResponse>(stream, JsonOptions, cancellationToken);
        if (result?.Ok != true) throw new InvalidOperationException(result?.Error ?? "پاسخ API معتبر نیست.");
        return result.Requests ?? [];
    }

    public static async Task<(byte[] Bytes, string ContentType)> GetPaymentReceiptAsync(string baseUrl, string token, string caseCode, CancellationToken cancellationToken = default)
    {
        using HttpRequestMessage request = CreateRequest(HttpMethod.Get, baseUrl, token, "/api/desktop/cases/" + Uri.EscapeDataString(caseCode) + "/payment-receipt");
        using HttpResponseMessage response = await Client.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, cancellationToken);
        await EnsureSuccessAsync(response, cancellationToken);
        byte[] bytes = await response.Content.ReadAsByteArrayAsync(cancellationToken);
        string contentType = response.Content.Headers.ContentType?.MediaType ?? "application/octet-stream";
        return (bytes, contentType);
    }

    public static async Task<bool> ReviewPaymentAsync(string baseUrl, string token, string caseCode, string decision, string note, CancellationToken cancellationToken = default)
    {
        using HttpRequestMessage request = CreateRequest(HttpMethod.Post, baseUrl, token, "/api/desktop/cases/" + Uri.EscapeDataString(caseCode) + "/payment-review");
        request.Content = JsonContent.Create(new { decision, note }, options: JsonOptions);
        using HttpResponseMessage response = await Client.SendAsync(request, cancellationToken);
        await EnsureSuccessAsync(response, cancellationToken);
        await using Stream stream = await response.Content.ReadAsStreamAsync(cancellationToken);
        using JsonDocument document = await JsonDocument.ParseAsync(stream, cancellationToken: cancellationToken);
        return document.RootElement.TryGetProperty("receipt_returned", out JsonElement sent) && sent.ValueKind == JsonValueKind.True;
    }

    public static async Task SendAppointmentPdfAsync(string baseUrl, string token, string caseCode, string pdfPath, CancellationToken cancellationToken = default)
    {
        if (!File.Exists(pdfPath)) throw new FileNotFoundException("فایل PDF رسید نوبت پیدا نشد.", pdfPath);
        using HttpRequestMessage request = CreateRequest(HttpMethod.Post, baseUrl, token, "/api/desktop/cases/" + Uri.EscapeDataString(caseCode) + "/appointment");
        var content = new ByteArrayContent(await File.ReadAllBytesAsync(pdfPath, cancellationToken));
        content.Headers.ContentType = new MediaTypeHeaderValue("application/pdf");
        request.Content = content;
        using HttpResponseMessage response = await Client.SendAsync(request, cancellationToken);
        await EnsureSuccessAsync(response, cancellationToken);
    }
}
