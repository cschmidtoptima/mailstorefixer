using System.Text;
using System.Text.Json;

namespace MailStoreFixer;

internal sealed class MainForm : Form
{
    private static readonly string SettingsPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "MailStoreFixer", "settings.json");

    private readonly TextBox _host = new() { Dock = DockStyle.Fill };
    private readonly TextBox _port = new() { Dock = DockStyle.Fill, Text = "8474" };
    private readonly TextBox _user = new() { Dock = DockStyle.Fill, Text = "admin" };
    private readonly TextBox _pass = new() { Dock = DockStyle.Fill, UseSystemPasswordChar = true };
    private readonly CheckBox _ignoreCert = new() { Text = "Zertifikatsfehler ignorieren (selbstsigniert)", AutoSize = true };
    private readonly Button _loadInstances = new() { Text = "1. Kunden vom SPE laden", AutoSize = true };

    private readonly TextBox _filter = new() { Dock = DockStyle.Fill, PlaceholderText = "Filter (Instanz-ID, Name oder Status ✔ ⚠ ✘)" };
    private readonly ListBox _instances = new() { Dock = DockStyle.Fill, IntegralHeight = false };
    private readonly Button _loadCustomer = new() { Text = "2. Kunde laden + Microsoft 365 Anmeldung", AutoSize = true };
    private readonly Button _checkAll = new() { Text = "Alle Kunden prüfen (ohne Anmeldung)", AutoSize = true };

    private readonly TextBox _tenant = new() { Dock = DockStyle.Fill };
    private readonly TextBox _clientId = new() { Dock = DockStyle.Fill };
    private readonly TextBox _baseUrl = new() { Dock = DockStyle.Fill, PlaceholderText = "https://<fqdn>/<instanceid>; https://<fqdn>/<alias>" };
    private readonly Button _signIn = new() { Text = "Anmeldung wiederholen", AutoSize = true };
    private readonly ComboBox _apps = new() { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList };

    private readonly CheckBox _removeOld = new() { Text = "Alte URI …/oidc/signin entfernen", AutoSize = true };
    private readonly CheckBox _publicFlows = new() { Text = "„Öffentliche Clientflows zulassen“ aktivieren", AutoSize = true };
    private readonly Label _status = new() { AutoSize = true, Margin = new Padding(3, 6, 3, 6), Font = new Font("Segoe UI", 9f, FontStyle.Bold) };
    private readonly Button _apply = new() { Text = "3. Änderungen anwenden", AutoSize = true, Enabled = false };

    private readonly TextBox _log = new()
    {
        Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Both,
        WordWrap = false, Font = new Font("Consolas", 9f), BackColor = SystemColors.Window
    };

    private readonly TableLayoutPanel _grid = new() { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 4, Padding = new Padding(8) };

    private SpeClient? _spe;
    private GraphClient? _graph;
    private List<SpeInstance> _allInstances = new();
    private string? _instanceId;
    private string? _alias;
    private string _precheckText = "";
    private Color _precheckColor = SystemColors.ControlText;

    public MainForm()
    {
        Text = $"MailStoreFixer {typeof(MainForm).Assembly.GetName().Version?.ToString(3)} – Microsoft 365 Redirect-URIs für MailStore SPE ab 26.5";
        ClientSize = new Size(980, 860);
        MinimumSize = new Size(760, 640);
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Segoe UI", 9f);

        _grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        _grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        _grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        _grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));

        Header("MailStore SPE (Management API)");
        Row(Lbl("Server"), _host, Lbl("Port"), _port);
        Row(Lbl("Benutzer"), _user, Lbl("Passwort"), _pass);
        Row(null, _ignoreCert, null, _loadInstances);

        Header("Kunde (Instanz)");
        Wide(_filter);
        _instances.Height = 170;
        Wide(_instances);
        Row(null, _loadCustomer, null, _checkAll);

        Header("Microsoft 365 (Werte aus MailStore, bei Bedarf korrigieren)");
        Row(Lbl("Tenant"), _tenant, Lbl("Client-ID"), _clientId);
        Row(Lbl("Basis-URLs (mit ; getrennt)"), _baseUrl, null, _signIn);
        _grid.SetColumnSpan(_baseUrl, 1);
        var appLabel = Lbl("MailStore-App");
        _grid.Controls.Add(appLabel);
        _grid.Controls.Add(_apps);
        _grid.SetColumnSpan(_apps, 3);

        Header("Änderungen");
        Wide(_status);
        Row(null, _removeOld, null, _publicFlows);
        Row(null, _apply, null, null);

        Controls.Add(_log);
        Controls.Add(_grid);

        _loadInstances.Click += (_, _) => Run(LoadInstancesAsync);
        _loadCustomer.Click += (_, _) => Run(LoadCustomerAsync);
        _instances.DoubleClick += (_, _) => Run(LoadCustomerAsync);
        _checkAll.Click += (_, _) => Run(CheckAllAsync);
        _signIn.Click += (_, _) => Run(SignInAndLoadAppsAsync);
        _apply.Click += (_, _) => Run(ApplyAsync);
        _filter.TextChanged += (_, _) => FillInstances();
        _baseUrl.TextChanged += (_, _) => UpdateStatus();
        _apps.SelectedIndexChanged += (_, _) => OnAppSelected();
        _pass.KeyDown += (_, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; Run(LoadInstancesAsync); } };

        LoadSettings();
        Log("Ablauf: 1. Kunden laden  →  optional alle Kunden ohne Anmeldung prüfen  →  2. Kunde auswählen und laden (Browser öffnet sich nur, wenn noch etwas fehlt)  →  3. Änderungen anwenden.");
    }

    // ---------- Schritte ----------

    private async Task LoadInstancesAsync()
    {
        if (!int.TryParse(_port.Text.Trim(), out var port)) throw new InvalidOperationException("Port ist ungültig.");
        if (string.IsNullOrWhiteSpace(_host.Text)) throw new InvalidOperationException("Bitte den SPE-Server angeben.");

        _spe?.Dispose();
        _spe = new SpeClient(_host.Text, port, _user.Text.Trim(), _pass.Text, _ignoreCert.Checked);
        _allInstances = await _spe.GetInstancesAsync();
        FillInstances();
        SaveSettings();
        Log($"{_allInstances.Count} Instanzen vom SPE geladen.");
    }

    private async Task LoadCustomerAsync()
    {
        if (_spe is null) throw new InvalidOperationException("Bitte zuerst die Kunden vom SPE laden.");
        if (_instances.SelectedItem is not SpeInstance instance) throw new InvalidOperationException("Bitte einen Kunden in der Liste auswählen.");

        ResetCustomer();
        _instanceId = instance.Id;
        _alias = instance.Alias;
        Log($"──────── {instance.Id} ────────");

        var cfg = await _spe.GetDirectoryConfigAsync(instance.Id);
        Log("Verzeichnisdienst-Konfiguration aus MailStore:" + Environment.NewLine + cfg.RawJsonMasked);

        _tenant.Text = cfg.TenantId ?? "";
        _clientId.Text = cfg.ClientId ?? "";
        _baseUrl.Text = cfg.BaseUrl ?? "";

        if (cfg.ClientId is null)
        {
            Log($"ACHTUNG: Kein Microsoft-365-Credential mit Anwendungs-ID gefunden (Verzeichnisdienst-Typ: {cfg.Type ?? "unbekannt"}). "
                + "Falls ja, Werte oben von Hand eintragen und „Anmeldung wiederholen“ klicken.");
            return;
        }

        // Vorabprüfung ohne Anmeldung: Ist schon alles eingetragen, entfällt die Anmeldung.
        var check = await PrecheckAsync(instance, cfg);
        instance.Status = check.Symbol;
        FillInstances();
        _precheckText = check.Text;
        _precheckColor = check.Color;
        UpdateStatus();
        Log("Vorabprüfung ohne Anmeldung: " + check.Text
            + (check.Missing.Count > 0 ? Environment.NewLine + string.Join(Environment.NewLine, check.Missing.Select(u => "  fehlt: " + u)) : ""));

        if (check.Symbol == "✔")
        {
            Log("Keine Anmeldung nötig. Zum genauen Prüfen der Plattform-Zuordnung „Anmeldung wiederholen“ klicken.");
            return;
        }

        await SignInAndLoadAppsAsync();
    }

    private async Task CheckAllAsync()
    {
        if (_spe is null) throw new InvalidOperationException("Bitte zuerst die Kunden vom SPE laden.");

        Log($"──────── Vorabprüfung aller {_allInstances.Count} Kunden (ohne Anmeldung) ────────");
        foreach (var instance in _allInstances)
        {
            string text;
            try
            {
                var cfg = await _spe.GetDirectoryConfigAsync(instance.Id);
                var check = await PrecheckAsync(instance, cfg);
                instance.Status = check.Symbol;
                text = check.Text;
            }
            catch (Exception ex)
            {
                instance.Status = "?";
                text = "Fehler: " + ex.Message;
            }
            Log($"{instance.Status}  {instance.Id}  {text}");
            FillInstances();
        }

        var summary = _allInstances.GroupBy(i => i.Status).OrderBy(g => g.Key).Select(g => $"{g.Key} {g.Count()}");
        Log("Ergebnis: " + string.Join("   ", summary) + "   (✔ erledigt, ⚠ unvollständig, ✘ offen, – kein Microsoft 365, ? Fehler)");
    }

    /// <summary>Angenommene Adressen einer Instanz: SPE-Host mit Instanz-ID und mit Alias.</summary>
    private List<string> AssumedBaseUrls(SpeInstance instance)
    {
        var host = _host.Text.Trim();
        if (host.Contains("://")) host = new Uri(host).Host;
        var urls = new List<string> { $"https://{host}/{instance.Id}" };
        if (!string.IsNullOrEmpty(instance.Alias)) urls.Add($"https://{host}/{instance.Alias}");
        return urls;
    }

    private async Task<(string Symbol, string Text, Color Color, List<string> Missing)> PrecheckAsync(SpeInstance instance, DirectoryConfig cfg)
    {
        if (string.IsNullOrWhiteSpace(cfg.ClientId) || string.IsNullOrWhiteSpace(cfg.TenantId))
            return ("–", $"Kein Microsoft-365-Credential (Verzeichnisdienst-Typ: {cfg.Type ?? "unbekannt"}).", SystemColors.ControlText, new List<string>());

        var uris = new List<string> { UriRules.DesktopUri(cfg.ClientId) };
        foreach (var baseUrl in AssumedBaseUrls(instance))
        {
            uris.Add(UriRules.SpaUri(baseUrl));
            uris.Add(UriRules.WebUri(baseUrl));
        }

        var results = await Task.WhenAll(uris.Select(u => EntraProbe.IsRegisteredAsync(cfg.TenantId, cfg.ClientId, u)));
        var missing = uris.Where((_, i) => !results[i]).ToList();
        const string note = " Ohne Anmeldung geprüft; die Plattform-Zuordnung ist so nicht erkennbar.";

        if (missing.Count == 0)
            return ("✔", $"✔ Fix bereits angewendet – alle {uris.Count} Redirect-URIs sind eingetragen.{note}", Color.Green, missing);
        if (missing.Count == uris.Count)
            return ("✘", $"✘ Fix noch nicht angewendet – alle {uris.Count} Redirect-URIs fehlen.{note}", Color.Firebrick, missing);
        return ("⚠", $"⚠ Fix unvollständig – {missing.Count} von {uris.Count} Redirect-URIs fehlen.{note}", Color.DarkOrange, missing);
    }

    private async Task SignInAndLoadAppsAsync()
    {
        _apps.Items.Clear();
        _apply.Enabled = false;
        UpdateStatus();
        _graph?.Dispose();
        _graph = new GraphClient();

        Log("Browser wird für die Microsoft-365-Anmeldung geöffnet (Tenant: " +
            (string.IsNullOrWhiteSpace(_tenant.Text) ? "beliebig" : _tenant.Text.Trim()) + ") …");
        await _graph.SignInAsync(_tenant.Text);
        Log($"Angemeldet als {_graph.Account} (Tenant {_graph.TenantId}).");

        var apps = await _graph.GetApplicationsAsync();
        _apps.Items.AddRange(apps.Cast<object>().ToArray());
        Log($"{apps.Count} App-Registrierungen gefunden.");

        var wanted = _clientId.Text.Trim();
        var match = apps.FirstOrDefault(a => string.Equals(a.AppId, wanted, StringComparison.OrdinalIgnoreCase));
        if (match is not null)
        {
            _apps.SelectedItem = match;
            Log($"App aus der MailStore-Konfiguration automatisch gewählt: {match.Name}");
        }
        else
        {
            Log(wanted.Length > 0
                ? $"ACHTUNG: Keine App mit der Client-ID {wanted} in diesem Tenant gefunden. Falscher Tenant? Sonst App von Hand auswählen."
                : "Bitte die MailStore-App von Hand auswählen.");
        }
        Activate();
    }

    private void OnAppSelected()
    {
        if (_apps.SelectedItem is not AppReg app) { _apply.Enabled = false; UpdateStatus(); return; }
        _apply.Enabled = true;

        // Basis-URL notfalls aus den vorhandenen URIs der App ableiten.
        if (string.IsNullOrWhiteSpace(_baseUrl.Text))
        {
            var candidates = app.Web.Concat(app.Spa).Where(UriRules.HasKnownSuffix).ToList();
            var guess = candidates.FirstOrDefault(u => _instanceId is not null
                            && u.Contains("/" + _instanceId + "/", StringComparison.OrdinalIgnoreCase))
                        ?? (candidates.Count == 1 ? candidates[0] : null);
            if (guess is not null)
            {
                _baseUrl.Text = WithAlias(UriRules.StripSuffix(guess));
                Log($"Basis-URLs aus der App-Registrierung abgeleitet (Instanz-ID und Alias): {_baseUrl.Text}");
            }
            else if (_instanceId is not null)
            {
                var host = _host.Text.Trim();
                if (host.Contains("://")) host = new Uri(host).Host;
                _baseUrl.Text = WithAlias($"https://{host}/{_instanceId}");
                Log($"ACHTUNG: In der App steht keine passende bisherige URI. Basis-URL angenommen: {_baseUrl.Text} – bitte prüfen.");
            }
        }

        Log($"Aktuelle Redirect-URIs von „{app.Name}“:" + Environment.NewLine + Describe(app));
        UpdateStatus();
        Log("Status: " + _status.Text);
    }

    private async Task ApplyAsync()
    {
        if (_graph is null || _apps.SelectedItem is not AppReg selected) throw new InvalidOperationException("Bitte zuerst anmelden und eine App auswählen.");

        var baseUrls = ParseBaseUrls();
        if (baseUrls.Count == 0) throw new InvalidOperationException("Bitte mindestens eine Basis-URL angeben.");
        foreach (var u in baseUrls)
            if (!Uri.TryCreate(u, UriKind.Absolute, out var uri) || uri.Scheme != Uri.UriSchemeHttps)
                throw new InvalidOperationException($"Ungültige Basis-URL: {u} – sie muss mit https:// beginnen, z. B. https://mail.example.com/kunde01");

        // Aktuellen Stand frisch lesen, damit nichts überschrieben wird, was inzwischen geändert wurde.
        var app = await _graph.GetApplicationAsync(selected.ObjectId);
        var (web, spa, desktop) = UriRules.Plan(app, baseUrls, _removeOld.Checked);
        var enablePublicFlows = _publicFlows.Checked && !app.PublicFlows;

        var diff = new StringBuilder();
        diff.Append(Diff("Mobilgerät- und Desktopanwendungen", app.Desktop, desktop));
        diff.Append(Diff("Single-Page-Webanwendung", app.Spa, spa));
        diff.Append(Diff("Web", app.Web, web));
        if (enablePublicFlows) diff.AppendLine("+ Öffentliche Clientflows zulassen: Ja");

        var changed = enablePublicFlows || !Same(app.Desktop, desktop) || !Same(app.Spa, spa) || !Same(app.Web, web);
        Log("Geplante Änderungen (+ neu, - entfernt):" + Environment.NewLine + diff);
        if (!changed)
        {
            Log("Nichts zu tun – die App ist bereits korrekt eingerichtet.");
            MessageBox.Show(this, "Die App-Registrierung ist bereits korrekt eingerichtet.", "Nichts zu tun", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var warning = "";
        var expected = _clientId.Text.Trim();
        if (expected.Length > 0 && !string.Equals(expected, app.AppId, StringComparison.OrdinalIgnoreCase))
            warning = $"ACHTUNG: Die gewählte App hat eine andere Client-ID als in MailStore hinterlegt ({expected}).\n\n";
        foreach (var expectedEnd in new[] { _instanceId, _alias }.Where(x => !string.IsNullOrEmpty(x)))
            if (!baseUrls.Any(u => u.EndsWith("/" + expectedEnd, StringComparison.OrdinalIgnoreCase)))
                warning += $"ACHTUNG: Keine Basis-URL endet auf /{expectedEnd}. Anmeldungen über diese Adresse schlagen dann fehl.\n\n";

        var answer = MessageBox.Show(this,
            $"{warning}App: {app.Name}\nTenant: {_graph.TenantId}\n\n{diff}\nJetzt anwenden?",
            "Änderungen anwenden", MessageBoxButtons.YesNo,
            warning.Length > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
        if (answer != DialogResult.Yes) { Log("Abgebrochen – nichts geändert."); return; }

        await _graph.UpdateRedirectUrisAsync(app.ObjectId, web, spa, desktop, enablePublicFlows);

        // Kontrolle: Ergebnis erneut lesen und vergleichen.
        var after = await _graph.GetApplicationAsync(app.ObjectId);
        var ok = Same(after.Web, web) && Same(after.Spa, spa) && Same(after.Desktop, desktop);
        Log((ok ? "ERFOLG: Änderungen gespeichert und geprüft." : "ACHTUNG: Gespeichert, aber der gelesene Stand weicht vom Soll ab!")
            + Environment.NewLine + Describe(after));

        var index = _apps.Items.IndexOf(selected);
        if (index >= 0)
        {
            _apps.Items[index] = after;
            _apps.SelectedIndex = index;
            UpdateStatus();
            if (ok && _allInstances.FirstOrDefault(i => i.Id == _instanceId) is { } done)
            {
                done.Status = "✔";
                FillInstances();
            }
        }
    }

    // ---------- Hilfen ----------

    private static bool Same(List<string> a, List<string> b) =>
        new HashSet<string>(a, StringComparer.OrdinalIgnoreCase).SetEquals(b);

    private static string Diff(string title, List<string> before, List<string> after)
    {
        var cmp = StringComparer.OrdinalIgnoreCase;
        var sb = new StringBuilder().AppendLine(title + ":");
        foreach (var u in before) sb.AppendLine((after.Contains(u, cmp) ? "    " : "  - ") + u);
        foreach (var u in after.Where(u => !before.Contains(u, cmp))) sb.AppendLine("  + " + u);
        if (before.Count == 0 && after.Count == 0) sb.AppendLine("    (leer)");
        return sb.ToString();
    }

    private static string Describe(AppReg app) =>
        Diff("Mobilgerät- und Desktopanwendungen", app.Desktop, app.Desktop)
        + Diff("Single-Page-Webanwendung", app.Spa, app.Spa)
        + Diff("Web", app.Web, app.Web)
        + "Öffentliche Clientflows zulassen: " + (app.PublicFlows ? "Ja" : "Nein");

    private List<string> ParseBaseUrls() =>
        _baseUrl.Text.Split(new[] { ';', ',', ' ' }, StringSplitOptions.RemoveEmptyEntries)
            .Select(u => UriRules.StripSuffix(u))
            .Distinct(StringComparer.OrdinalIgnoreCase).ToList();

    /// <summary>Zeigt an, ob die gewählte App die neuen Redirect-URIs schon enthält.</summary>
    private void UpdateStatus()
    {
        if (_apps.SelectedItem is not AppReg app)
        {
            // Solange keine App geladen ist, gilt das Ergebnis der Vorabprüfung.
            _status.ForeColor = _precheckColor;
            _status.Text = _precheckText;
            return;
        }

        var baseUrls = ParseBaseUrls();
        if (baseUrls.Count == 0 || baseUrls.Any(u => !u.StartsWith("https://", StringComparison.OrdinalIgnoreCase)))
        {
            _status.ForeColor = Color.DarkOrange;
            _status.Text = "Status unbekannt – Basis-URLs fehlen oder sind ungültig.";
            return;
        }

        var cmp = StringComparer.OrdinalIgnoreCase;
        var (web, spa, desktop) = UriRules.Plan(app, baseUrls, removeOld: false);
        var missing = desktop.Except(app.Desktop, cmp).Count() + spa.Except(app.Spa, cmp).Count() + web.Except(app.Web, cmp).Count();
        var total = 1 + 2 * baseUrls.Count;
        var oldLeft = app.Web.Concat(app.Spa).Count(UriRules.IsOld);
        var oldNote = oldLeft > 0 ? $" Alte URI …/oidc/signin ist noch vorhanden ({oldLeft})." : "";

        if (missing == 0)
        {
            _status.ForeColor = Color.Green;
            _status.Text = $"✔ Fix bereits angewendet – alle {total} Redirect-URIs sind vorhanden.{oldNote}";
        }
        else if (missing == total)
        {
            _status.ForeColor = Color.Firebrick;
            _status.Text = $"✘ Fix noch nicht angewendet – alle {total} Redirect-URIs fehlen.{oldNote}";
        }
        else
        {
            _status.ForeColor = Color.DarkOrange;
            _status.Text = $"⚠ Fix unvollständig – {missing} von {total} Redirect-URIs fehlen oder stehen in der falschen Plattform.{oldNote}";
        }
    }

    /// <summary>Ergänzt zur URL mit Instanz-ID (oder Alias) die jeweils andere Variante.</summary>
    private string WithAlias(string baseUrl)
    {
        var urls = new List<string> { baseUrl };
        var slash = baseUrl.LastIndexOf('/');
        if (slash > 8 && !string.IsNullOrEmpty(_instanceId) && !string.IsNullOrEmpty(_alias))
        {
            var last = baseUrl[(slash + 1)..];
            var root = baseUrl[..slash];
            if (last.Equals(_instanceId, StringComparison.OrdinalIgnoreCase)) urls.Add($"{root}/{_alias}");
            else if (last.Equals(_alias, StringComparison.OrdinalIgnoreCase)) urls.Insert(0, $"{root}/{_instanceId}");
        }
        return string.Join("; ", urls.Distinct(StringComparer.OrdinalIgnoreCase));
    }

    private void ResetCustomer()
    {
        _graph?.Dispose();
        _graph = null;
        _instanceId = null;
        _alias = null;
        _apps.Items.Clear();
        _apply.Enabled = false;
        _precheckText = "";
        _status.Text = "";
        _tenant.Clear();
        _clientId.Clear();
        _baseUrl.Clear();
    }

    private void FillInstances()
    {
        var filter = _filter.Text.Trim();
        var selected = _instances.SelectedItem;
        _instances.BeginUpdate();
        _instances.Items.Clear();
        _instances.Items.AddRange(_allInstances
            .Where(i => filter.Length == 0 || i.ToString().Contains(filter, StringComparison.OrdinalIgnoreCase))
            .Cast<object>().ToArray());
        if (selected is not null && _instances.Items.Contains(selected)) _instances.SelectedItem = selected;
        _instances.EndUpdate();
    }

    private async void Run(Func<Task> action)
    {
        if (!_grid.Enabled) return;
        _grid.Enabled = false;
        UseWaitCursor = true;
        try
        {
            await action();
        }
        catch (OperationCanceledException)
        {
            Log("Abgebrochen (Anmeldung nicht abgeschlossen).");
        }
        catch (Exception ex)
        {
            var message = ex.InnerException is null ? ex.Message : $"{ex.Message} ({ex.InnerException.Message})";
            Log("FEHLER: " + message);
            MessageBox.Show(this, message, "Fehler", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            UseWaitCursor = false;
            _grid.Enabled = true;
        }
    }

    private void Log(string text)
    {
        _log.AppendText($"[{DateTime.Now:HH:mm:ss}] {text.Replace("\r\n", "\n").Replace("\n", Environment.NewLine)}{Environment.NewLine}");
    }

    private static Label Lbl(string text) => new() { Text = text, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 6, 6, 3) };

    private void Header(string text)
    {
        var label = new Label
        {
            Text = text, AutoSize = true, Font = new Font(Font, FontStyle.Bold), Margin = new Padding(0, 10, 0, 4)
        };
        _grid.Controls.Add(label);
        _grid.SetColumnSpan(label, 4);
    }

    private void Row(Control? a, Control? b, Control? c, Control? d)
    {
        foreach (var control in new[] { a, b, c, d })
            _grid.Controls.Add(control ?? new Label { AutoSize = true });
    }

    private void Wide(Control control)
    {
        _grid.Controls.Add(control);
        _grid.SetColumnSpan(control, 4);
    }

    private void LoadSettings()
    {
        try
        {
            if (!File.Exists(SettingsPath)) return;
            using var doc = JsonDocument.Parse(File.ReadAllText(SettingsPath));
            var root = doc.RootElement;
            _host.Text = Json.Str(root, "host") ?? "";
            _port.Text = Json.Str(root, "port") ?? "8474";
            _user.Text = Json.Str(root, "user") ?? "admin";
            _ignoreCert.Checked = Json.Prop(root, "ignoreCert") is { ValueKind: JsonValueKind.True };
        }
        catch { /* defekte Einstellungen ignorieren */ }
    }

    private void SaveSettings()
    {
        try
        {
            // Das Passwort wird bewusst nicht gespeichert.
            Directory.CreateDirectory(Path.GetDirectoryName(SettingsPath)!);
            File.WriteAllText(SettingsPath, JsonSerializer.Serialize(new
            {
                host = _host.Text.Trim(), port = _port.Text.Trim(), user = _user.Text.Trim(), ignoreCert = _ignoreCert.Checked
            }));
        }
        catch { /* nicht kritisch */ }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) { _spe?.Dispose(); _graph?.Dispose(); }
        base.Dispose(disposing);
    }
}
