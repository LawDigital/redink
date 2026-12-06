// P18 W424: Markdown answer -> readable plain text for the Mac question window, "Kopieren" and "Ersetzen"
// (Ask Inky Windows renders HTML and copies Unicode text without Markdown control characters; the Mac window shows text).
using System.Text;
using System.Text.RegularExpressions;

namespace RedInk.AskInky.Mac;

public static class PlainText
{
    public static string FromMarkdown(string markdown)
    {
        var lines = (markdown ?? "").Replace("\r\n", "\n").Split('\n');
        var sb = new StringBuilder();
        var inCode = false;
        foreach (var raw in lines)
        {
            var line = raw;
            if (Regex.IsMatch(line, @"^\s*```"))
            {
                inCode = !inCode;
                continue;
            }
            if (inCode) { sb.Append(line).Append('\n'); continue; }
            line = Regex.Replace(line, @"^\s{0,3}#{1,6}\s+", "");                  // headings
            line = Regex.Replace(line, @"^(\s*)[*+-]\s+", "$1• ");                  // bullets
            line = Regex.Replace(line, @"^\s{0,3}>\s?", "");                       // quotes
            if (Regex.IsMatch(line, @"^\s*([-*_]\s*){3,}$")) line = "";            // rules
            if (Regex.IsMatch(line, @"^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)*\|?\s*$")) continue; // table separator
            if (line.TrimStart().StartsWith('|')) line = Regex.Replace(line.Trim().Trim('|').Trim(),@"\s*\|\s*", "\t");
            line = Regex.Replace(line, @"!\[([^\]]*)\]\([^)]*\)", "$1");           // images -> alt text
            line = Regex.Replace(line, @"\[([^\]]+)\]\((https?://[^)\s]+)\)", "$1 ($2)"); // links
            line = Regex.Replace(line, @"(\*\*|__)(.+?)\1", "$2");                  // bold
            line = Regex.Replace(line, @"(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?![\w*])", "$1"); // italic *
            line = Regex.Replace(line, @"(?<![\w_])_(?!\s)(.+?)(?<!\s)_(?![\w_])", "$1");   // italic _
            line = Regex.Replace(line, @"`([^`]+)`", "$1");                        // inline code
            line = Regex.Replace(line, @"~~(.+?)~~", "$1");
            sb.Append(line).Append('\n');
        }
        return sb.ToString().TrimEnd('\n');
    }
}
