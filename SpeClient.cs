using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace MailStoreFixer;

/// <summary>Eine Instanz (Kunde) auf dem MailStore SPE.</summary>
internal sealed record SpeInstance(string Id, string? Alias, string Display)
{
    /// <summary>Ergebnis der Vorabprüfung (✔ ⚠ ✘ – ?), leer solange ungeprüft.</summary>
    public string Status { get; set; } = "";

    public override string ToString() => Status.Length > 0 ? $"{Status}  {Display}" : Display;
}

/// <summary>Aus der Verzeichnisdienst-Konfiguration einer Instanz gelesene Werte.</summary>
internal sealed record DirectoryConfig(string? Type, string? TenantId, string? ClientId, string? BaseUrl, string RawJsonMasked);

/// <summary>Minimaler Client für die MailStore SPE Management API (Standard-Port 8474).</summary>
internal sealed class SpeClient : IDisposable
{
    private readonly HttpClient _http;

    public SpeClient(string host, int port, string user, string password, bool ignoreCertErrors)
    {
        host = host.Trim();
        if (host.Contains("://")) host = new Uri(host).Host;

        var handler = new HttpClientHandler();
        if (ignoreCertErrors)
            handler.ServerCertificateCustomValidationCallback = HttpClientHandler.DangerousAcceptAnyServerCertificateValidator;

        _http = new HttpClient(handler)
        {
            BaseAddress = new Uri($"https://{host}:{port}/api/"),
            Timeout = TimeSpan.FromSeconds(60)
        };
        _http.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue(
            "Basic", Convert.ToBase64String(Encoding.UTF8.GetBytes($"{user}:{password}")));
    }

    public void Dispose() => _http.Dispose();

    public async Task<List<SpeInstance>> GetInstancesAsync()
    {
        var result = await InvokeAsync("GetInstances", new() { ["instanceFilter"] = "*" });
        var list = new List<SpeInstance>();
        if (result.ValueKind != JsonValueKind.Array) return list;

        foreach (var e in result.EnumerateArray())
        {
            // Je nach Version liefert die API Objekte oder nur die IDs.
            if (e.ValueKind == JsonValueKind.String)
            {
                list.Add(new SpeInstance(e.GetString()!, null, e.GetString()!));
                continue;
            }
            var id = Json.Str(e, "instanceID");
            if (string.IsNullOrEmpty(id)) continue;
            var name = Json.Str(e, "displayName");
            var status = Json.Str(e, "status");
            var alias = Json.Str(e, "alias");
            // Der Anzeigename beginnt meist schon mit der Instanz-ID ("c12345 Beispiel GmbH").
            var text = !string.IsNullOrWhiteSpace(name) && name.Contains(id, StringComparison.OrdinalIgnoreCase) ? name : id;
            if (!string.IsNullOrWhiteSpace(name) && !name.Contains(id, StringComparison.OrdinalIgnoreCase)) text += "  –  " + name;
            if (!string.IsNullOrWhiteSpace(alias)) text += $"  ({alias})";
            if (!string.IsNullOrWhiteSpace(status)) text += $"  [{status}]";
            list.Add(new SpeInstance(id, string.IsNullOrWhiteSpace(alias) ? null : alias.Trim(), text));
        }
        return list.OrderBy(i => i.Id, StringComparer.OrdinalIgnoreCase).ToList();
    }

    public async Task<DirectoryConfig> GetDirectoryConfigAsync(string instanceId)
    {
        // Der Verzeichnisdienst (type "office365OpenIDConnect") verweist per credentialId
        // auf ein Credential (Type "Office365_Modern") mit Settings.ApplicationId / TenantId.
        var args = new Dictionary<string, string> { ["instanceID"] = instanceId };
        var directory = await InvokeAsync("GetDirectoryServicesConfiguration", args);
        var type = Json.Str(directory, "type");
        var credentialId = Json.Str(directory, "credentialId");

        // GetCredentials (Plural) liefert die Einstellungen ohne das Zertifikat selbst.
        var credentials = await InvokeAsync("GetCredentials", args);
        var list = credentials.ValueKind == JsonValueKind.Array ? credentials.EnumerateArray().ToList() : new List<JsonElement>();
        var credential = list.Where(c => credentialId is not null && Json.Str(c, "ID") == credentialId).Cast<JsonElement?>().FirstOrDefault()
                         ?? list.Where(c => Json.Str(c, "Type") == "Office365_Modern").Cast<JsonElement?>().FirstOrDefault();

        string? clientId = null, tenant = null;
        if (credential is { } cred && Json.Prop(cred, "Settings") is { } settings)
        {
            clientId = Json.Str(settings, "ApplicationId");
            tenant = Json.Str(settings, "TenantId");
        }

        var options = new JsonSerializerOptions { WriteIndented = true };
        var raw = "Verzeichnisdienst: " + JsonSerializer.Serialize(directory, options) + Environment.NewLine
                  + "Credential: " + (credential is { } c2 ? JsonSerializer.Serialize(c2, options) : "(keins gefunden)");
        raw = Regex.Replace(raw, "(\"[^\"]*(secret|password|key|certificate)[^\"]*\"\\s*:\\s*)\"[^\"]*\"", "$1\"***\"", RegexOptions.IgnoreCase);

        // Die Basis-URL steht nicht in MailStore; sie wird aus der App-Registrierung abgeleitet.
        return new DirectoryConfig(type, tenant, clientId, null, raw);
    }

    private async Task<JsonElement> InvokeAsync(string function, Dictionary<string, string> args)
    {
        var root = await PostAsync("invoke/" + function, args);

        // Lang laufende Aufrufe liefern ein Token und müssen abgefragt werden.
        while (string.Equals(Json.Str(root, "statusCode"), "running", StringComparison.OrdinalIgnoreCase))
        {
            root = await PostAsync("status", new()
            {
                ["token"] = Json.Str(root, "token") ?? "",
                ["lastKnownStatusVersion"] = Json.Prop(root, "statusVersion")?.ToString() ?? "0",
                ["millisecondsTimeout"] = "5000"
            });
        }

        var error = Json.Prop(root, "error");
        if (error is { ValueKind: JsonValueKind.Object } err)
            throw new InvalidOperationException($"SPE-API ({function}): {Json.Str(err, "message")} {Json.Str(err, "details")}".Trim());

        var status = Json.Str(root, "statusCode");
        if (!string.Equals(status, "succeeded", StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException($"SPE-API ({function}): Status '{status}'.");

        return Json.Prop(root, "result") ?? default;
    }

    private async Task<JsonElement> PostAsync(string path, Dictionary<string, string> args)
    {
        using var response = await _http.PostAsync(path, new FormUrlEncodedContent(args));
        var body = await response.Content.ReadAsStringAsync();
        if (!response.IsSuccessStatusCode)
        {
            var hint = (int)response.StatusCode == 401 ? " Benutzername/Passwort prüfen." : "";
            throw new InvalidOperationException($"SPE-API: HTTP {(int)response.StatusCode} {response.ReasonPhrase}.{hint} {body}".Trim());
        }
        // Die API schickt ein BOM vor dem JSON.
        using var doc = JsonDocument.Parse(body.TrimStart('﻿'));
        return doc.RootElement.Clone();
    }
}

internal static class Json
{
    public static JsonElement? Prop(JsonElement e, string name)
    {
        if (e.ValueKind != JsonValueKind.Object) return null;
        foreach (var p in e.EnumerateObject())
            if (string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase))
                return p.Value;
        return null;
    }

    public static string? Str(JsonElement e, string name) =>
        Prop(e, name) is { } v && v.ValueKind != JsonValueKind.Null
            ? (v.ValueKind == JsonValueKind.String ? v.GetString() : v.ToString())
            : null;

    public static List<string> StrList(JsonElement e, string name) =>
        Prop(e, name) is { ValueKind: JsonValueKind.Array } a
            ? a.EnumerateArray().Select(x => x.GetString() ?? "").Where(x => x.Length > 0).ToList()
            : new List<string>();

    public static void Flatten(JsonElement e, string key, List<(string, string)> pairs)
    {
        switch (e.ValueKind)
        {
            case JsonValueKind.Object:
                foreach (var p in e.EnumerateObject()) Flatten(p.Value, p.Name, pairs);
                break;
            case JsonValueKind.Array:
                foreach (var item in e.EnumerateArray()) Flatten(item, key, pairs);
                break;
            case JsonValueKind.String:
                pairs.Add((key, e.GetString() ?? ""));
                break;
        }
    }
}
