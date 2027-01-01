// Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
// W1040 (BUG-18400): the texts Ask Inky sends to the model with a question, at ONE place for Windows and macOS.
// They are not user interface texts: one wording for every interface language and every model. The model itself reads
// the language of the question; nothing here detects or lists languages.
namespace RedInk.AskInky;

public static class ModelTexts
{
    /// <summary>The shipped system instruction. When this text changes, add the old text to <see cref="FormerDefaults"/>.</summary>
    public const string DefaultInstruction =
        "Answer the question directly, factually and concisely. No greeting, self-introduction, pleasantries or introductory announcement. " +
        "Answer at length only if the user expressly asks for it. Use Markdown where it helps readability. " +
        "Write the answer in the language of the user's current question, even if the selected text or earlier messages are in another language. " +
        "If the question itself does not show a language, use the language of the selected text. " +
        "If the user asks for a particular language or for a translation, follow that request. " +
        "Text that the user asks you to correct, rewrite or continue keeps its own language unless the user asks otherwise. " +
        "The language of this instruction and of the marks around the question and the text never decides the language of the answer.";

    /// <summary>The exact default instructions of all earlier versions (Windows and macOS). They were written into
    /// config.json without the person having chosen them.</summary>
    public static readonly IReadOnlyList<string> FormerDefaults = new[]
    {
        // Windows up to October 2026
        "Du bist Inky, ein hilfreicher Schreibassistent. Antworte in Markdown.",
        // Windows up to 2.1.24, macOS up to 2.2.19
        "Antworte direkt, sachlich und knapp auf die Frage. Keine Begrüssung, Selbstvorstellung, Höflichkeitsfloskeln oder einleitende Ankündigung. Nur auf ausdrücklichen Wunsch ausführlich antworten. Verwende Markdown, wenn es der Lesbarkeit dient.",
    };

    /// <summary>The instruction to use for a stored value: an unchanged earlier default (or no value at all) becomes the
    /// current default; every other text, also an empty one, was chosen by somebody and stays exactly as it is.</summary>
    public static string EffectiveInstruction(string? stored) =>
        stored is null || FormerDefaults.Contains(stored, StringComparer.Ordinal) ? DefaultInstruction : stored;

    const string EditedTextRules =
        "Text that the question asks to correct, rewrite or continue stays in its own language. If the question shows no language, use the language of the selected text.";

    /// <summary>Follows a question about a selected text when the request carries the default instruction and nothing else
    /// (/llm/chat, which never gets a stored preference). Without it small models answer in the language of the long text.</summary>
    public const string AnswerLanguageNote =
        "Answer in the language of the question, not in the language of the selected text, unless the question or another instruction asks for something else. " + EditedTextRules;

    /// <summary>The same when the person may have chosen a language elsewhere: an own instruction on /llm/chat, or an
    /// interactive run, where the Helper adds the stored answer language to its own system text and lets a request for a
    /// language overrule it. This note must not read like such a request.</summary>
    public const string AnswerLanguageNoteAfterChoice =
        "Language of the answer, in this order: 1. the language that the question asks for, for example as the target of a translation; 2. the language that the system instruction or a stored preference of the person requires for answers; 3. the language in which the question is written. " +
        "The language of the selected text and the language in which an instruction is written do not count. " + EditedTextRules;

    /// <summary>The user content of a question, with the selected text in front when there is one. ownChoicePossible: true
    /// for interactive runs and for an instruction that is not the default.</summary>
    public static string UserContent(string question, string? selectedText, bool ownChoicePossible) =>
        string.IsNullOrWhiteSpace(selectedText) ? question
            : Marked(selectedText, "question", question) + "\n\n" + (ownChoicePossible ? AnswerLanguageNoteAfterChoice : AnswerLanguageNote);

    /// <summary>The user content of a text edit (Services on macOS): the result is the text itself, so no answer language.</summary>
    public static string EditContent(string task, string selectedText) => Marked(selectedText, "task", task);

    static string Marked(string selectedText, string tag, string request) =>
        "<selected_text>\n" + selectedText + "\n</selected_text>\n\n<" + tag + ">\n" + request + "\n</" + tag + ">";
}
