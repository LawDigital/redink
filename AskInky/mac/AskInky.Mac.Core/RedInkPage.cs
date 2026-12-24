// P18 W424: the Microsoft sign-in return page served on 127.0.0.1, in the Red Ink design (port of RedInkPage.vb,
// Ask Inky Windows 2.0.4). No script, no external resource; the logo is an inline data URL.
using System.Net;
using System.Text;

namespace RedInk.AskInky.Mac;

internal static class RedInkPage
{
    const string Dark = "--bg:#0b0f14;--card:#11161d;--fg:#e8eef6;--muted:#9aa8b7;--line:#273241;--redink-red:#cf2e2e;--redink-red-fg:#fff;--ok:#5fbf7f;--shadow:0 18px 48px rgba(0,0,0,.35);color-scheme:dark";
    const string Light = "--bg:#f6f7f9;--card:#ffffff;--fg:#0e1116;--muted:#555d66;--line:#d9dde3;--redink-red:#b4232d;--redink-red-fg:#fff;--ok:#1f7a3f;--shadow:0 16px 42px rgba(26,32,44,.09);color-scheme:light";
    const string Css =
        ":root{" + Dark + "}@media (prefers-color-scheme:light){:root{" + Light + "}}" +
        "*{box-sizing:border-box}html{background:var(--bg)}" +
        "body{margin:0;background:var(--bg);color:var(--fg);font:1rem/1.55 -apple-system,\"Segoe UI\",system-ui,Arial,sans-serif;min-height:100vh;display:grid;place-items:center;padding:16px}" +
        "main{width:100%;max-width:560px;padding:24px;background:var(--card);border:1px solid var(--line);border-radius:18px;box-shadow:var(--shadow);overflow-wrap:anywhere}" +
        ".ri-brand{display:flex;align-items:center;gap:10px;margin:-24px -24px 20px;padding:14px 24px;border-bottom:1px solid var(--line)}" +
        ".ri-brand img{height:30px;width:auto;display:block}.ri-brand span{font-weight:700;font-size:1.1rem}" +
        "h1{font-size:1.45rem;line-height:1.3;margin:0 0 12px}p{margin:12px 0}.muted{color:var(--muted);font-size:.92rem}" +
        ".ri-next{display:flex;align-items:center;gap:12px;margin:18px 0 6px;padding:14px 16px;border-radius:10px;background:var(--redink-red);color:var(--redink-red-fg);font-weight:600}" +
        ".ri-state{display:inline-block;width:12px;height:12px;border-radius:50%;background:var(--ok);margin-right:8px;vertical-align:middle}.ri-state.fail{background:var(--redink-red)}" +
        "@media (max-width:420px){body{padding:8px}main{padding:18px}.ri-brand{margin:-18px -18px 16px;padding:12px 18px}}";

    static readonly Dictionary<string, string[]> T = new()
    {
        ["doneTitle"] = new[] { "Microsoft-Anmeldung erfolgt", "Microsoft sign-in done", "Connexion Microsoft effectuée", "Accesso Microsoft eseguito" },
        ["doneText"] = new[] { "Microsoft hat die Anmeldung bestätigt. Ask Inky schliesst sie jetzt ab.", "Microsoft has confirmed the sign-in. Ask Inky is now completing it.", "Microsoft a confirmé la connexion. Ask Inky la termine maintenant.", "Microsoft ha confermato l'accesso. Ask Inky lo sta completando." },
        ["back"] = new[] { "Wechseln Sie zu Ask Inky. Dort sehen Sie, ob die Anmeldung geklappt hat.", "Switch to Ask Inky. It shows whether the sign-in worked.", "Passez à Ask Inky. Vous y verrez si la connexion a réussi.", "Passi ad Ask Inky. Lì vede se l'accesso è riuscito." },
        ["close"] = new[] { "Dieses Browserfenster können Sie schliessen.", "You can close this browser window.", "Vous pouvez fermer cette fenêtre du navigateur.", "Può chiudere questa finestra del browser." },
        ["failedTitle"] = new[] { "Anmeldung nicht abgeschlossen", "Sign-in not completed", "Connexion non terminée", "Accesso non completato" },
        ["failedText"] = new[] { "Die Anmeldung mit Microsoft ist fehlgeschlagen.", "Sign-in with Microsoft failed.", "La connexion avec Microsoft a échoué.", "L'accesso con Microsoft non è riuscito." },
        ["retry"] = new[] { "Wechseln Sie zu Ask Inky und versuchen Sie es dort erneut.", "Switch to Ask Inky and try again there.", "Revenez à Ask Inky et réessayez.", "Torni ad Ask Inky e riprovi da lì." },
    };

    static string G(string key, string lang) => T[key][Math.Max(0, Array.IndexOf(new[] { "de", "en", "fr", "it" }, Texts.Lang(lang)))];

    static string? logo;

    static string Logo()
    {
        if (logo != null) return logo;
        try
        {
            using var s = typeof(RedInkPage).Assembly.GetManifestResourceStream("AskInky.Logo.png");
            if (s == null) return logo = "";
            using var m = new MemoryStream();
            s.CopyTo(m);
            return logo = "data:image/png;base64," + Convert.ToBase64String(m.ToArray());
        }
        catch (Exception) { return logo = ""; }
    }

    public static string SignInResult(string language, bool success)
    {
        static string E(string s) => WebUtility.HtmlEncode(s);
        var lang = Texts.Lang(language);
        var title = G(success ? "doneTitle" : "failedTitle", lang);
        var b = new StringBuilder();
        b.Append("<h1><span class=\"ri-state").Append(success ? "" : " fail").Append("\" aria-hidden=\"true\"></span>").Append(E(title)).Append("</h1>");
        if (success)
        {
            b.Append("<p>").Append(E(G("doneText", lang))).Append("</p>");
            b.Append("<div class=\"ri-next\" role=\"note\"><span aria-hidden=\"true\">&#8592;</span><span>").Append(E(G("back", lang))).Append("</span></div>");
            b.Append("<p class=\"muted\">").Append(E(G("close", lang))).Append("</p>");
        }
        else
        {
            b.Append("<p>").Append(E(G("failedText", lang))).Append("</p><p class=\"muted\">").Append(E(G("retry", lang))).Append("</p>");
        }
        var l = Logo();
        var header = "<header class=\"ri-brand\">" + (l.Length > 0 ? "<img src=\"" + l + "\" alt=\"\">" : "") + "<span>Ask Inky · Red Ink</span></header>";
        return "<!doctype html><html lang=\"" + lang + "\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">" +
               "<meta name=\"referrer\" content=\"no-referrer\"><meta name=\"color-scheme\" content=\"dark light\"><title>" + E(title) + " – Ask Inky</title>" +
               "<style>" + Css + "</style></head><body><main>" + header + b + "</main></body></html>";
    }
}
