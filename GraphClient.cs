using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using Microsoft.Identity.Client;

namespace MailStoreFixer;

/// <summary>App-Registrierung in Entra ID mit den Redirect-URIs je Plattform.</summary>
internal sealed record AppReg(string ObjectId, string AppId, string Name,
    List<string> Web, List<string> Spa, List<string> Desktop, bool PublicFlows)
{
    public override string ToString() => $"{Name}  ({AppId})";
}

/// <summary>Regeln für die Redirect-URIs ab MailStore 26.5.</summary>
internal static class UriRules
{
    private const string OldSuffix = "/oidc/signin";
    private const string SpaSuffix = "/app/login";
    private const string WebSuffix = "/app/login/oidc-callback";

    // Längstes Suffix zuerst, damit /app/login/oidc-callback nicht als /app/login erkannt wird.
    private static readonly string[] Suffixes = { WebSuffix, SpaSuffix, OldSuffix };

    public static bool HasKnownSuffix(string uri) =>
        Suffixes.Any(s => uri.TrimEnd('/').EndsWith(s, StringComparison.OrdinalIgnoreCase));

    public static bool IsOld(string uri) => uri.TrimEnd('/').EndsWith(OldSuffix, StringComparison.OrdinalIgnoreCase);

    public static string StripSuffix(string uri)
    {
        uri = uri.Trim().TrimEnd('/');
        foreach (var s in Suffixes)
            if (uri.EndsWith(s, StringComparison.OrdinalIgnoreCase))
                return uri[..^s.Length];
        return uri;
    }

    public static string DesktopUri(string clientId) => $"ms-appx-web://microsoft.aad.brokerplugin/{clientId}";
    public static string SpaUri(string baseUrl) => baseUrl + SpaSuffix;
    public static string WebUri(string baseUrl) => baseUrl + WebSuffix;

    /// <summary>Berechnet die Ziel-Listen. Vorhandene fremde Einträge bleiben erhalten.</summary>
    public static (List<string> Web, List<string> Spa, List<string> Desktop) Plan(AppReg app, IReadOnlyList<string> baseUrls, bool removeOld)
    {
        var desktopUri = DesktopUri(app.AppId);
        // Mehrere Basis-URLs: MailStore ist über die Instanz-ID und über den Alias erreichbar,
        // und die Redirect-URI enthält den Pfad, den der Benutzer aufgerufen hat.
        var cmp = StringComparer.OrdinalIgnoreCase;
        var spaUris = baseUrls.Select(SpaUri).ToHashSet(cmp);
        var webUris = baseUrls.Select(WebUri).ToHashSet(cmp);

        // Entra erlaubt dieselbe URI nicht in zwei Plattformen, daher wird jede
        // Ziel-URI aus den jeweils anderen Plattformen entfernt.
        var desktop = app.Desktop.Where(u => !spaUris.Contains(u) && !webUris.Contains(u)).Append(desktopUri);
        var spa = app.Spa.Where(u => !webUris.Contains(u) && !cmp.Equals(u, desktopUri)).Concat(baseUrls.Select(SpaUri));
        var web = app.Web.Where(u => !spaUris.Contains(u) && !cmp.Equals(u, desktopUri))
                         .Where(u => !(removeOld && IsOld(u))).Concat(baseUrls.Select(WebUri));

        return (web.Distinct(cmp).ToList(), spa.Distinct(cmp).ToList(), desktop.Distinct(cmp).ToList());
    }
}

/// <summary>
/// Prüft ohne Anmeldung, ob eine Redirect-URI in einer App-Registrierung eingetragen ist.
/// Entra leitet eine Anfrage mit prompt=none nur dann zur Redirect-URI weiter (mit
/// error=login_required), wenn die URI registriert ist; sonst kommt eine Fehlerseite.
/// In welcher Plattform (Web/SPA/Desktop) die URI steht, lässt sich so nicht erkennen.
/// </summary>
internal static class EntraProbe
{
    private static readonly HttpClient Http = new(new HttpClientHandler { AllowAutoRedirect = false })
    {
        Timeout = TimeSpan.FromSeconds(20)
    };

    public static async Task<bool> IsRegisteredAsync(string tenant, string clientId, string redirectUri)
    {
        var url = $"https://login.microsoftonline.com/{Uri.EscapeDataString(tenant)}/oauth2/v2.0/authorize"
                  + $"?client_id={Uri.EscapeDataString(clientId)}&response_type=code&scope=openid&prompt=none"
                  + $"&redirect_uri={Uri.EscapeDataString(redirectUri)}";
        using var response = await Http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead);
        var status = (int)response.StatusCode;
        if (status is >= 300 and < 400)
        {
            var location = response.Headers.Location?.OriginalString ?? "";
            return location.StartsWith(redirectUri, StringComparison.OrdinalIgnoreCase);
        }
        if (status == 200) return false;
        throw new InvalidOperationException($"Unerwartete Antwort von Entra (HTTP {status}).");
    }
}

/// <summary>Anmeldung an Microsoft 365 und Zugriff auf die App-Registrierungen über Microsoft Graph.</summary>
internal sealed class GraphClient : IDisposable
{
    // "Microsoft Graph Command Line Tools" – dieselbe öffentliche Client-App, die Connect-MgGraph nutzt.
    private const string GraphCliClientId = "14d82eec-204b-4c2f-b7e8-296a70dab67e";
    private static readonly string[] Scopes = { "https://graph.microsoft.com/Application.ReadWrite.All" };
    private const string Select = "$select=id,appId,displayName,web,spa,publicClient,isFallbackPublicClient";

    private readonly HttpClient _http = new() { BaseAddress = new Uri("https://graph.microsoft.com/v1.0/") };

    public string Account { get; private set; } = "";
    public string TenantId { get; private set; } = "";

    public void Dispose() => _http.Dispose();

    /// <summary>Öffnet den Browser zur Anmeldung. Ohne Token-Cache, damit pro Kunde neu angemeldet wird.</summary>
    public async Task SignInAsync(string? tenant)
    {
        var authorityTenant = string.IsNullOrWhiteSpace(tenant) ? "organizations" : tenant.Trim();
        var pca = PublicClientApplicationBuilder.Create(GraphCliClientId)
            .WithAuthority($"https://login.microsoftonline.com/{authorityTenant}")
            .WithRedirectUri("http://localhost")
            .Build();

        using var cts = new CancellationTokenSource(TimeSpan.FromMinutes(5));
        var result = await pca.AcquireTokenInteractive(Scopes)
            .WithPrompt(Prompt.SelectAccount)
            .WithUseEmbeddedWebView(false)
            .ExecuteAsync(cts.Token);

        _http.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", result.AccessToken);
        Account = result.Account?.Username ?? "";
        TenantId = result.TenantId ?? "";
    }

    public async Task<List<AppReg>> GetApplicationsAsync()
    {
        var apps = new List<AppReg>();
        string? url = $"applications?{Select}&$top=999";
        while (url is not null)
        {
            var root = await SendAsync(HttpMethod.Get, url, null);
            if (Json.Prop(root, "value") is { ValueKind: JsonValueKind.Array } value)
                apps.AddRange(value.EnumerateArray().Select(Parse));
            url = Json.Str(root, "@odata.nextLink");
        }
        return apps.OrderBy(a => a.Name, StringComparer.OrdinalIgnoreCase).ToList();
    }

    public async Task<AppReg> GetApplicationAsync(string objectId) =>
        Parse(await SendAsync(HttpMethod.Get, $"applications/{objectId}?{Select}", null));

    public async Task UpdateRedirectUrisAsync(string objectId, List<string> web, List<string> spa, List<string> desktop, bool enablePublicFlows)
    {
        var body = new Dictionary<string, object>
        {
            ["web"] = new { redirectUris = web },
            ["spa"] = new { redirectUris = spa },
            ["publicClient"] = new { redirectUris = desktop }
        };
        if (enablePublicFlows) body["isFallbackPublicClient"] = true;

        await SendAsync(HttpMethod.Patch, $"applications/{objectId}", JsonSerializer.Serialize(body));
    }

    private static AppReg Parse(JsonElement e)
    {
        List<string> Uris(string platform) =>
            Json.Prop(e, platform) is { ValueKind: JsonValueKind.Object } p ? Json.StrList(p, "redirectUris") : new List<string>();

        return new AppReg(
            Json.Str(e, "id") ?? "",
            Json.Str(e, "appId") ?? "",
            Json.Str(e, "displayName") ?? "(ohne Namen)",
            Uris("web"), Uris("spa"), Uris("publicClient"),
            Json.Prop(e, "isFallbackPublicClient") is { ValueKind: JsonValueKind.True });
    }

    private async Task<JsonElement> SendAsync(HttpMethod method, string url, string? json)
    {
        using var request = new HttpRequestMessage(method, url);
        if (json is not null) request.Content = new StringContent(json, Encoding.UTF8, "application/json");

        using var response = await _http.SendAsync(request);
        var body = await response.Content.ReadAsStringAsync();
        if (!response.IsSuccessStatusCode)
        {
            var message = body;
            try
            {
                using var errDoc = JsonDocument.Parse(body);
                if (Json.Prop(errDoc.RootElement, "error") is { } err)
                    message = $"{Json.Str(err, "code")}: {Json.Str(err, "message")}";
            }
            catch (JsonException) { }
            throw new InvalidOperationException($"Microsoft Graph: HTTP {(int)response.StatusCode} – {message}");
        }

        if (string.IsNullOrWhiteSpace(body)) return default;
        using var doc = JsonDocument.Parse(body);
        return doc.RootElement.Clone();
    }
}
