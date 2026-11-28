// P18 W424 Ask Inky for macOS 2.2.0 - native shell (Swift, AppKit). Copyright (c) LawDigital AG, Switzerland.
//
// This file only draws: the menu-bar item, the Services entries ("Ask Inky: Verbessern" ...), the global shortcut
// Ctrl+Option+K and the question window. Everything that talks to the Red Ink Helper (sign-in, questions, files,
// Lesedienst) runs in "askinky-core" next to this program (Contents/MacOS/askinky-core), called with JSON on
// stdin/stdout. No network code and no credential in this file.
//
// Built by build-mac.sh with: swiftc -O -swift-version 5 -parse-as-library -framework AppKit -framework Carbon -framework ApplicationServices AskInky.swift
// (Xcode Command Line Tools; no Xcode project, no Developer ID).

import AppKit
import ApplicationServices
import Carbon

// MARK: - Texts of the shell (German, English, French, Italian)

enum L {
    static var lang: String = {
        let first = (Locale.preferredLanguages.first ?? "de").lowercased()
        let code = String(first.prefix(2))
        return ["de", "en", "fr", "it"].contains(code) ? code : "de"
    }()

    private static let table: [String: [String]] = [
        "ask": ["Fragen …", "Ask …", "Demander …", "Chiedi …"],
        "ocr": ["Text vom Bildschirm erkennen …", "Recognise text on screen …", "Reconnaître du texte à l'écran …", "Riconosci testo sullo schermo …"],
        "folders": ["Ordner für den Lesedienst …", "Folders for the Lesedienst …", "Dossiers du Lesedienst …", "Cartelle del Lesedienst …"],
        "sharing": ["Zugriff für andere Personen …", "Access for other people …", "Accès pour d'autres personnes …", "Accesso per altre persone …"],
        "signin": ["Anmelden …", "Sign in …", "Se connecter …", "Accedi …"],
        "signout": ["Abmelden", "Sign out", "Se déconnecter", "Esci"],
        "settings": ["Einstellungen …", "Settings …", "Paramètres …", "Impostazioni …"],
        "login": ["Beim Anmelden am Mac starten", "Start when logging in to the Mac", "Démarrer à l'ouverture de session", "Avvia all'accesso al Mac"],
        "access": ["Ersetzen direkt im Programm erlauben …", "Allow replacing directly in the app …", "Autoriser le remplacement direct …", "Consenti sostituzione diretta …"],
        "servicesHelp": ["So nutzen Sie die Dienste …", "How to use the Services …", "Comment utiliser les Services …", "Come usare i Servizi …"],
        "quit": ["Ask Inky beenden", "Quit Ask Inky", "Quitter Ask Inky", "Esci da Ask Inky"],
        "notSignedIn": ["Nicht angemeldet", "Not signed in", "Non connecté", "Non connesso"],
        "signedInAt": ["Angemeldet bei %@", "Signed in at %@", "Connecté à %@", "Connesso a %@"],
        "pending": ["%d Freigabe(n) warten auf Ihre Zustimmung", "%d share(s) waiting for your approval", "%d partage(s) en attente", "%d condivisione/i in attesa"],
        "selection": ["Markierter Text (optional)", "Selected text (optional)", "Texte sélectionné (facultatif)", "Testo selezionato (facoltativo)"],
        "question": ["Ihre Frage oder Anweisung (Eingabetaste sendet, Wahltaste+Eingabe = neue Zeile)", "Your question or instruction (Return sends, Option+Return = new line)", "Votre question (Entrée envoie, Option+Entrée = nouvelle ligne)", "La Sua domanda (Invio invia, Opzione+Invio = nuova riga)"],
        "answer": ["Antwort", "Answer", "Réponse", "Risposta"],
        "send": ["Senden", "Send", "Envoyer", "Invia"],
        "cancel": ["Abbrechen", "Cancel", "Annuler", "Annulla"],
        "copy": ["Kopieren", "Copy", "Copier", "Copia"],
        "replace": ["Ersetzen", "Replace", "Remplacer", "Sostituisci"],
        "new": ["Neu", "New", "Nouveau", "Nuovo"],
        "file": ["Datei …", "File …", "Fichier …", "File …"],
        "web": ["Websuche", "Web search", "Recherche web", "Ricerca web"],
        "modelDefault": ["Standardmodell", "Default model", "Modèle par défaut", "Modello predefinito"],
        "thinkingDefault": ["Denkstufe: Standard", "Thinking: default", "Réflexion : standard", "Ragionamento: standard"],
        "thinking": ["Denkstufe: %@", "Thinking: %@", "Réflexion : %@", "Ragionamento: %@"],
        "working": ["Inky arbeitet … %d s", "Inky is working … %d s", "Inky travaille … %d s", "Inky sta lavorando … %d s"],
        "copied": ["In die Zwischenablage kopiert.", "Copied to the clipboard.", "Copié dans le presse-papiers.", "Copiato negli appunti."],
        "pasteHint": ["In die Zwischenablage kopiert. Im Programm mit Cmd+V einfügen. (Für direktes Ersetzen im Menü «Ersetzen direkt im Programm erlauben» wählen.)", "Copied. Paste with Cmd+V in the app. (For direct replacing choose «Allow replacing directly in the app» in the menu.)", "Copié. Collez avec Cmd+V. (Pour remplacer directement, choisissez « Autoriser le remplacement direct » dans le menu.)", "Copiato. Incollare con Cmd+V. (Per sostituire direttamente scegliere «Consenti sostituzione diretta» nel menu.)"],
        "replaced": ["Ersetzt. Rückgängig mit Cmd+Z im Programm.", "Replaced. Undo with Cmd+Z in the app.", "Remplacé. Annuler avec Cmd+Z.", "Sostituito. Annullare con Cmd+Z."],
        "noSelectionHint": ["Tipp: Markieren Sie Text und wählen Sie im Kontextmenü «Dienste» > «Ask Inky: Fragen …», dann ist er hier schon eingesetzt.", "Tip: select text and choose «Services» > «Ask Inky: Ask …» in the context menu; it then appears here.", "Astuce : sélectionnez du texte puis « Services » > « Ask Inky : Demander … ».", "Suggerimento: selezionare il testo e scegliere «Servizi» > «Ask Inky: Chiedi …»."],
        "servicesText": ["Markieren Sie Text in einem beliebigen Programm (Mail, Pages, Word, Safari-Formular …), klicken Sie mit der rechten Maustaste darauf und wählen Sie «Dienste» > «Ask Inky: Verbessern», «Korrigieren» oder «Übersetzen». Der markierte Text wird durch das Ergebnis ersetzt (rückgängig mit Cmd+Z). «Ask Inky: Fragen …» öffnet das Fragefenster mit dem markierten Text.\n\nTastenkürzel: Ctrl+Option+K öffnet das Fragefenster. Eigene Tastenkürzel für die Dienste legen Sie in Systemeinstellungen > Tastatur > Tastaturkurzbefehle > Dienste > Text fest.\n\nFehlen die Einträge, einmal ab- und wieder anmelden oder den Mac neu starten.", "Select text in any app, right-click it and choose «Services» > «Ask Inky: Improve», «Correct» or «Translate». The selection is replaced by the result (undo with Cmd+Z). «Ask Inky: Ask …» opens the question window with the selected text.\n\nShortcut: Ctrl+Option+K opens the question window. Own shortcuts for the Services: System Settings > Keyboard > Keyboard Shortcuts > Services > Text.\n\nIf the entries are missing, log out and in again or restart the Mac.", "Sélectionnez du texte, clic droit, « Services » > « Ask Inky : Améliorer », « Corriger » ou « Traduire ». La sélection est remplacée (annuler avec Cmd+Z).\n\nRaccourci : Ctrl+Option+K ouvre la fenêtre de question. Raccourcis propres : Réglages Système > Clavier > Raccourcis > Services > Texte.", "Selezionare il testo, clic destro, «Servizi» > «Ask Inky: Migliora», «Correggi» o «Traduci». La selezione viene sostituita (annullare con Cmd+Z).\n\nScorciatoia: Ctrl+Opzione+K apre la finestra delle domande. Scorciatoie proprie: Impostazioni di Sistema > Tastiera > Abbreviazioni > Servizi > Testo."],
        "accessText": ["Für «Ersetzen» im Fragefenster und für den markierten Text beim Tastenkürzel braucht Ask Inky die Erlaubnis «Bedienungshilfen». macOS öffnet jetzt die Einstellung: dort «Ask Inky» einschalten. Ohne diese Erlaubnis funktionieren die Dienste trotzdem, und «Ersetzen» legt die Antwort in die Zwischenablage.", "For «Replace» in the question window and for the selected text with the shortcut, Ask Inky needs the «Accessibility» permission. macOS opens the setting now: switch on «Ask Inky» there. Without it the Services still work and «Replace» puts the answer on the clipboard.", "Pour « Remplacer » et pour le texte sélectionné avec le raccourci, Ask Inky a besoin de l'autorisation « Accessibilité ». Activez « Ask Inky » dans le réglage qui s'ouvre.", "Per «Sostituisci» e per il testo selezionato con la scorciatoia, Ask Inky ha bisogno dell'autorizzazione «Accessibilità». Attivare «Ask Inky» nell'impostazione che si apre."],
        "coreMissing": ["Ask Inky ist unvollständig installiert (askinky-core fehlt). Bitte neu bauen.", "Ask Inky is installed incompletely (askinky-core missing). Please build it again.", "Ask Inky est incomplet (askinky-core manque).", "Ask Inky è incompleto (manca askinky-core)."],
        "error": ["Ask Inky: Fehler", "Ask Inky: error", "Ask Inky : erreur", "Ask Inky: errore"],
    ]

    static func t(_ key: String) -> String {
        let index = ["de", "en", "fr", "it"].firstIndex(of: lang) ?? 0
        return table[key]?[index] ?? key
    }
}

// MARK: - askinky-core (all helper work)

enum Core {
    static var executableURL: URL {
        return Bundle.main.bundleURL.appendingPathComponent("Contents/MacOS/askinky-core")
    }

    static var available: Bool {
        return FileManager.default.isExecutableFile(atPath: executableURL.path)
    }

    /// Runs one command in the background; the completion is called on the main thread. Returns the process so that
    /// the caller can cancel it (terminate = SIGTERM; the core then also cancels the run on the Helper).
    @discardableResult
    static func run(_ command: String, _ input: [String: Any]? = nil, completion: @escaping ([String: Any]) -> Void) -> Process {
        let process = Process()
        process.executableURL = executableURL
        process.arguments = [command]
        var environment = ProcessInfo.processInfo.environment
        environment["ASKINKY_LANG"] = L.lang
        process.environment = environment
        let inPipe = Pipe()
        let outPipe = Pipe()
        process.standardInput = inPipe
        process.standardOutput = outPipe
        process.standardError = FileHandle.nullDevice
        var payload = Data()
        if let input = input, let data = try? JSONSerialization.data(withJSONObject: input, options: []) {
            payload = data
        }
        DispatchQueue.global(qos: .userInitiated).async {
            var answer: [String: Any] = ["ok": false, "code": "coreMissing", "message": L.t("coreMissing")]
            do {
                try process.run()
                if !payload.isEmpty {
                    inPipe.fileHandleForWriting.write(payload)
                }
                try? inPipe.fileHandleForWriting.close()
                let output = outPipe.fileHandleForReading.readDataToEndOfFile()
                process.waitUntilExit()
                if let object = try? JSONSerialization.jsonObject(with: output, options: []) as? [String: Any] {
                    answer = object
                } else {
                    answer = ["ok": false, "code": "cancelled", "message": ""]
                }
            } catch {
                answer["message"] = L.t("coreMissing") + " " + error.localizedDescription
            }
            DispatchQueue.main.async { completion(answer) }
        }
        return process
    }

    /// For the Services (they must answer synchronously): waits while the main run loop keeps the menu bar alive.
    static func runAndWait(_ command: String, _ input: [String: Any]?, timeout: TimeInterval) -> [String: Any] {
        var result: [String: Any]? = nil
        let process = run(command, input) { answer in result = answer }
        let deadline = Date().addingTimeInterval(timeout)
        while result == nil && Date() < deadline {
            _ = RunLoop.current.run(mode: .default, before: Date().addingTimeInterval(0.05))
        }
        if result == nil {
            if process.isRunning { process.terminate() }
            return ["ok": false, "code": "timeout", "message": ""]
        }
        return result!
    }

    static func message(_ answer: [String: Any]) -> String {
        return answer["message"] as? String ?? ""
    }

    static func ok(_ answer: [String: Any]) -> Bool {
        return answer["ok"] as? Bool ?? false
    }
}

// MARK: - Selection and pasting (Accessibility)

enum Selection {
    static var trusted: Bool { return AXIsProcessTrusted() }

    static func askForPermission() {
        let options = [kAXTrustedCheckOptionPrompt.takeUnretainedValue() as String: true] as CFDictionary
        _ = AXIsProcessTrustedWithOptions(options)
    }

    /// The selected text of the focused element of the front app, if Accessibility is allowed and the app exposes it.
    static func selectedText() -> String? {
        guard trusted else { return nil }
        let system = AXUIElementCreateSystemWide()
        var focused: CFTypeRef?
        guard AXUIElementCopyAttributeValue(system, kAXFocusedUIElementAttribute as CFString, &focused) == .success,
              let element = focused else { return nil }
        var value: CFTypeRef?
        // swiftlint:disable:next force_cast
        guard AXUIElementCopyAttributeValue(element as! AXUIElement, kAXSelectedTextAttribute as CFString, &value) == .success else { return nil }
        let text = value as? String
        return (text?.isEmpty ?? true) ? nil : text
    }

    /// Puts the text on the clipboard and, with Accessibility, pastes it into the app that was in front (Cmd+V).
    /// Returns true when it pasted; the previous clipboard text is restored after the paste.
    static func paste(_ text: String, into app: NSRunningApplication?) -> Bool {
        let board = NSPasteboard.general
        let previous = board.string(forType: .string)
        board.clearContents()
        board.setString(text, forType: .string)
        guard trusted, let app = app else { return false }
        app.activate(options: [])
        DispatchQueue.main.asyncAfter(deadline: .now() + 0.35) {
            let source = CGEventSource(stateID: .combinedSessionState)
            let down = CGEvent(keyboardEventSource: source, virtualKey: CGKeyCode(kVK_ANSI_V), keyDown: true)
            down?.flags = .maskCommand
            let up = CGEvent(keyboardEventSource: source, virtualKey: CGKeyCode(kVK_ANSI_V), keyDown: false)
            up?.flags = .maskCommand
            down?.post(tap: .cghidEventTap)
            up?.post(tap: .cghidEventTap)
            DispatchQueue.main.asyncAfter(deadline: .now() + 1.0) {
                if let previous = previous {
                    board.clearContents()
                    board.setString(previous, forType: .string)
                }
            }
        }
        return true
    }
}

// MARK: - Global shortcut Ctrl+Option+K (Carbon hot key; needs no permission)

/// The Carbon callback (a plain C function): hands the key press to the main thread.
private func hotKeyCallback(_ next: EventHandlerCallRef?, _ event: EventRef?, _ data: UnsafeMutableRawPointer?) -> OSStatus {
    Task { @MainActor in HotKey.handler?() }
    return noErr
}

@MainActor
enum HotKey {
    static var reference: EventHotKeyRef?
    static var handler: (() -> Void)?

    static func register(_ action: @escaping () -> Void) {
        handler = action
        var eventType = EventTypeSpec(eventClass: OSType(kEventClassKeyboard), eventKind: UInt32(kEventHotKeyPressed))
        InstallEventHandler(GetApplicationEventTarget(), hotKeyCallback, 1, &eventType, nil, nil)
        let identifier = EventHotKeyID(signature: OSType(0x494E4B59), id: 1) // "INKY"
        RegisterEventHotKey(UInt32(kVK_ANSI_K), UInt32(controlKey | optionKey), identifier, GetApplicationEventTarget(), 0, &reference)
    }
}

// MARK: - Services provider

@MainActor
final class ServicesProvider: NSObject {
    weak var app: AppDelegate?

    @objc func improveText(_ pboard: NSPasteboard, userData: String?, error: AutoreleasingUnsafeMutablePointer<NSString?>) {
        transform("improve", pboard, error)
    }

    @objc func correctText(_ pboard: NSPasteboard, userData: String?, error: AutoreleasingUnsafeMutablePointer<NSString?>) {
        transform("correct", pboard, error)
    }

    @objc func translateText(_ pboard: NSPasteboard, userData: String?, error: AutoreleasingUnsafeMutablePointer<NSString?>) {
        transform("translate", pboard, error)
    }

    @objc func translateToGermanText(_ pboard: NSPasteboard, userData: String?, error: AutoreleasingUnsafeMutablePointer<NSString?>) {
        transform("translate-de", pboard, error)
    }

    @objc func askInky(_ pboard: NSPasteboard, userData: String?, error: AutoreleasingUnsafeMutablePointer<NSString?>) {
        let text = pboard.string(forType: .string) ?? ""
        let front = NSWorkspace.shared.frontmostApplication
        app?.showQuestionWindow(selection: text, from: front)
    }

    private func transform(_ action: String, _ pboard: NSPasteboard, _ error: AutoreleasingUnsafeMutablePointer<NSString?>) {
        let text = pboard.string(forType: .string) ?? ""
        app?.setBusy(true)
        let answer = Core.runAndWait("transform", ["action": action, "text": text], timeout: 170)
        app?.setBusy(false)
        if Core.ok(answer), let result = answer["text"] as? String {
            pboard.clearContents()
            pboard.setString(result, forType: .string)
            return
        }
        let message = Core.message(answer)
        error.pointee = message as NSString
        if !message.isEmpty {
            Task { @MainActor in self.app?.showAlert(L.t("error"), message) }
        }
    }
}

// MARK: - Question window

final class QuestionWindowController: NSWindowController, NSTextViewDelegate, NSWindowDelegate {
    private let selectionView = NSTextView()
    private let questionView = NSTextView()
    private let answerView = NSTextView()
    private let modelPopup = NSPopUpButton()
    private let thinkingPopup = NSPopUpButton()
    private let webCheck = NSButton(checkboxWithTitle: L.t("web"), target: nil, action: nil)
    private let sendButton = NSButton(title: L.t("send"), target: nil, action: nil)
    private let copyButton = NSButton(title: L.t("copy"), target: nil, action: nil)
    private let replaceButton = NSButton(title: L.t("replace"), target: nil, action: nil)
    private let newButton = NSButton(title: L.t("new"), target: nil, action: nil)
    private let fileButton = NSButton(title: L.t("file"), target: nil, action: nil)
    private let statusLabel = NSTextField(labelWithString: "")

    private var models: [[String: Any]] = []
    private var running: Process?
    private var timer: Timer?
    private var started = Date()
    private var threadId = ""
    private var conversationId = ""
    private var answerPlain = ""
    private var targetApp: NSRunningApplication?

    init() {
        let window = NSWindow(contentRect: NSRect(x: 0, y: 0, width: 640, height: 620),
                              styleMask: [.titled, .closable, .resizable, .miniaturizable], backing: .buffered, defer: false)
        window.title = "Ask Inky"
        window.minSize = NSSize(width: 480, height: 460)
        window.isReleasedWhenClosed = false
        window.level = .floating
        super.init(window: window)
        window.delegate = self
        build()
    }

    required init?(coder: NSCoder) { return nil }

    private func scroll(_ view: NSTextView, height: CGFloat, editable: Bool) -> NSScrollView {
        let scrollView = NSScrollView()
        scrollView.hasVerticalScroller = true
        scrollView.borderType = .bezelBorder
        scrollView.translatesAutoresizingMaskIntoConstraints = false
        view.isEditable = editable
        view.isSelectable = true
        view.isRichText = false
        view.allowsUndo = true
        view.font = NSFont.systemFont(ofSize: 13)
        view.textContainerInset = NSSize(width: 4, height: 4)
        view.isVerticallyResizable = true
        view.isHorizontallyResizable = false
        view.autoresizingMask = [.width]
        view.textContainer?.widthTracksTextView = true
        view.isAutomaticQuoteSubstitutionEnabled = false
        view.isAutomaticDashSubstitutionEnabled = false
        view.isAutomaticTextReplacementEnabled = false
        scrollView.documentView = view
        scrollView.heightAnchor.constraint(greaterThanOrEqualToConstant: height).isActive = true
        return scrollView
    }

    private func spacer() -> NSView {
        let view = NSView()
        view.setContentHuggingPriority(NSLayoutConstraint.Priority(1), for: .horizontal)
        view.setContentCompressionResistancePriority(NSLayoutConstraint.Priority(1), for: .horizontal)
        return view
    }

    private func label(_ text: String) -> NSTextField {
        let field = NSTextField(labelWithString: text)
        field.font = NSFont.systemFont(ofSize: 12, weight: .semibold)
        field.textColor = .secondaryLabelColor
        return field
    }

    private func build() {
        guard let content = window?.contentView else { return }
        questionView.delegate = self
        for (button, selector) in [(sendButton, #selector(sendOrCancel)), (copyButton, #selector(copyAnswer)),
                                   (replaceButton, #selector(replaceSelection)), (newButton, #selector(newConversation)),
                                   (fileButton, #selector(addFile))] {
            button.target = self
            button.action = selector
            button.bezelStyle = .rounded
        }
        sendButton.keyEquivalent = "\r"
        sendButton.keyEquivalentModifierMask = [.command]
        modelPopup.target = self
        modelPopup.action = #selector(modelChanged)
        thinkingPopup.target = self
        thinkingPopup.action = #selector(choiceChanged)
        webCheck.target = self
        webCheck.action = #selector(choiceChanged)
        statusLabel.textColor = .secondaryLabelColor
        statusLabel.lineBreakMode = .byTruncatingTail
        statusLabel.setContentCompressionResistancePriority(.defaultLow, for: .horizontal)

        let optionsRow = NSStackView(views: [modelPopup, thinkingPopup, webCheck, spacer(), fileButton, sendButton])
        optionsRow.orientation = .horizontal
        optionsRow.spacing = 8
        optionsRow.distribution = .fill
        let actionsRow = NSStackView(views: [statusLabel, spacer(), newButton, copyButton, replaceButton])
        actionsRow.orientation = .horizontal
        actionsRow.spacing = 8
        actionsRow.distribution = .fill

        let stack = NSStackView(views: [label(L.t("selection")), scroll(selectionView, height: 70, editable: true),
                                        label(L.t("question")), scroll(questionView, height: 60, editable: true),
                                        optionsRow,
                                        label(L.t("answer")), scroll(answerView, height: 180, editable: false),
                                        actionsRow])
        stack.orientation = .vertical
        stack.alignment = .leading
        stack.spacing = 6
        stack.translatesAutoresizingMaskIntoConstraints = false
        content.addSubview(stack)
        NSLayoutConstraint.activate([
            stack.leadingAnchor.constraint(equalTo: content.leadingAnchor, constant: 16),
            stack.trailingAnchor.constraint(equalTo: content.trailingAnchor, constant: -16),
            stack.topAnchor.constraint(equalTo: content.topAnchor, constant: 14),
            stack.bottomAnchor.constraint(equalTo: content.bottomAnchor, constant: -14),
        ])
        for view in stack.arrangedSubviews {
            view.widthAnchor.constraint(equalTo: stack.widthAnchor).isActive = true
        }
        updateButtons()
    }

    // Return sends, Option+Return inserts a new line.
    func textView(_ textView: NSTextView, doCommandBy commandSelector: Selector) -> Bool {
        if textView === questionView && commandSelector == #selector(NSResponder.insertNewline(_:)) {
            if NSEvent.modifierFlags.contains(.option) {
                textView.insertNewlineIgnoringFieldEditor(nil)
            } else {
                sendOrCancel()
            }
            return true
        }
        return false
    }

    func present(selection: String, from app: NSRunningApplication?) {
        targetApp = app
        if !selection.isEmpty {
            selectionView.string = selection
        }
        if selection.isEmpty && selectionView.string.isEmpty {
            statusLabel.stringValue = L.t("noSelectionHint")
        }
        showWindow(nil)
        window?.center()
        NSApp.activate(ignoringOtherApps: true)
        window?.makeKeyAndOrderFront(nil)
        window?.makeFirstResponder(questionView)
        loadCapabilities()
    }

    private func loadCapabilities() {
        Core.run("caps") { [weak self] answer in
            guard let self = self else { return }
            guard Core.ok(answer) else {
                self.statusLabel.stringValue = Core.message(answer)
                return
            }
            self.models = answer["models"] as? [[String: Any]] ?? []
            let chosen = answer["model"] as? String ?? ""
            self.modelPopup.removeAllItems()
            self.modelPopup.addItem(withTitle: L.t("modelDefault"))
            self.modelPopup.lastItem?.representedObject = ""
            for model in self.models {
                let key = model["key"] as? String ?? ""
                let name = model["name"] as? String ?? key
                self.modelPopup.addItem(withTitle: name)
                self.modelPopup.lastItem?.representedObject = key
                if key == chosen { self.modelPopup.select(self.modelPopup.lastItem) }
            }
            let web = answer["web"] as? Bool ?? false
            self.webCheck.isHidden = !web
            self.webCheck.state = (answer["webSearch"] as? Bool ?? false) ? .on : .off
            self.fillThinking(selected: answer["thinkingLevel"] as? String ?? "", defaultModel: answer["defaultModel"] as? String ?? "")
        }
    }

    private func currentModelKey() -> String {
        return modelPopup.selectedItem?.representedObject as? String ?? ""
    }

    private func fillThinking(selected: String, defaultModel: String) {
        let key = currentModelKey().isEmpty ? defaultModel : currentModelKey()
        let model = models.first { ($0["key"] as? String ?? "") == key }
        let levels = model?["thinkingLevels"] as? [String] ?? []
        thinkingPopup.removeAllItems()
        thinkingPopup.addItem(withTitle: L.t("thinkingDefault"))
        thinkingPopup.lastItem?.representedObject = ""
        for level in levels {
            thinkingPopup.addItem(withTitle: String(format: L.t("thinking"), level))
            thinkingPopup.lastItem?.representedObject = level
            if level == selected { thinkingPopup.select(thinkingPopup.lastItem) }
        }
        thinkingPopup.isHidden = levels.isEmpty
    }

    @objc private func modelChanged() {
        fillThinking(selected: "", defaultModel: "")
        choiceChanged()
    }

    @objc private func choiceChanged() {
        let thinking = thinkingPopup.selectedItem?.representedObject as? String ?? ""
        Core.run("save-choice", ["model": currentModelKey(), "thinking": thinking, "web": webCheck.state == .on]) { _ in }
    }

    @objc private func sendOrCancel() {
        if let process = running {
            if process.isRunning { process.terminate() }
            return
        }
        let question = questionView.string.trimmingCharacters(in: .whitespacesAndNewlines)
        if question.isEmpty { return }
        let thinking = thinkingPopup.selectedItem?.representedObject as? String ?? ""
        var input: [String: Any] = ["question": question, "text": selectionView.string, "model": currentModelKey(),
                                    "thinking": thinking, "web": webCheck.state == .on]
        if !threadId.isEmpty { input["threadId"] = threadId }
        if !conversationId.isEmpty { input["conversationId"] = conversationId }
        setRunning(true)
        running = Core.run("ask", input) { [weak self] answer in
            guard let self = self else { return }
            self.setRunning(false)
            if Core.ok(answer) {
                self.answerPlain = answer["plain"] as? String ?? answer["text"] as? String ?? ""
                self.answerView.string = self.answerPlain
                self.threadId = answer["threadId"] as? String ?? self.threadId
                self.conversationId = answer["conversationId"] as? String ?? self.conversationId
                self.questionView.string = ""
                self.statusLabel.stringValue = ""
            } else {
                self.statusLabel.stringValue = Core.message(answer)
            }
            self.updateButtons()
        }
    }

    private func setRunning(_ value: Bool) {
        if value {
            started = Date()
            sendButton.title = L.t("cancel")
            statusLabel.stringValue = String(format: L.t("working"), 0)
            timer = Timer.scheduledTimer(timeInterval: 1, target: self, selector: #selector(tick), userInfo: nil, repeats: true)
        } else {
            running = nil
            timer?.invalidate()
            timer = nil
            sendButton.title = L.t("send")
        }
        for control in [modelPopup, thinkingPopup, fileButton, newButton] as [NSControl] {
            control.isEnabled = !value
        }
        questionView.isEditable = !value
        updateButtons()
    }

    @objc private func tick() {
        statusLabel.stringValue = String(format: L.t("working"), Int(Date().timeIntervalSince(started)))
    }

    private func updateButtons() {
        let hasAnswer = !answerPlain.isEmpty && running == nil
        copyButton.isEnabled = hasAnswer
        replaceButton.isEnabled = hasAnswer
    }

    @objc private func copyAnswer() {
        let board = NSPasteboard.general
        board.clearContents()
        board.setString(answerPlain, forType: .string)
        statusLabel.stringValue = L.t("copied")
    }

    @objc private func replaceSelection() {
        if Selection.paste(answerPlain, into: targetApp) {
            window?.orderOut(nil)
            NotificationHint.show(L.t("replaced"))
        } else {
            statusLabel.stringValue = L.t("pasteHint")
        }
    }

    @objc private func newConversation() {
        threadId = ""
        conversationId = ""
        answerPlain = ""
        answerView.string = ""
        questionView.string = ""
        selectionView.string = ""
        statusLabel.stringValue = ""
        updateButtons()
        window?.makeFirstResponder(questionView)
    }

    @objc private func addFile() {
        let panel = NSOpenPanel()
        panel.canChooseFiles = true
        panel.canChooseDirectories = false
        panel.allowsMultipleSelection = false
        guard panel.runModal() == .OK, let url = panel.url else { return }
        setRunning(true)
        running = Core.run("file-text", ["path": url.path]) { [weak self] answer in
            guard let self = self else { return }
            self.setRunning(false)
            if Core.ok(answer), let text = answer["text"] as? String {
                let name = answer["name"] as? String ?? url.lastPathComponent
                let separator = self.selectionView.string.isEmpty ? "" : "\n\n"
                self.selectionView.string += separator + "[" + name + "]\n" + text
                self.statusLabel.stringValue = ""
            } else {
                self.statusLabel.stringValue = Core.message(answer)
            }
        }
    }

    func windowWillClose(_ notification: Notification) {
        if let process = running, process.isRunning { process.terminate() }
    }
}

@MainActor
enum NotificationHint {
    /// A short hint without the notification permission: a small floating panel that disappears after 3 s.
    static func show(_ text: String) {
        let panel = NSPanel(contentRect: NSRect(x: 0, y: 0, width: 360, height: 54), styleMask: [.titled, .nonactivatingPanel], backing: .buffered, defer: false)
        panel.title = "Ask Inky"
        panel.level = .floating
        let field = NSTextField(wrappingLabelWithString: text)
        field.frame = NSRect(x: 12, y: 8, width: 336, height: 38)
        panel.contentView?.addSubview(field)
        if let screen = NSScreen.main {
            let frame = screen.visibleFrame
            panel.setFrameOrigin(NSPoint(x: frame.maxX - 380, y: frame.maxY - 90))
        }
        panel.orderFrontRegardless()
        Task { @MainActor in
            try? await Task.sleep(nanoseconds: 3_000_000_000)
            panel.orderOut(nil)
        }
    }
}

// MARK: - App (menu-bar item)

@MainActor
final class AppDelegate: NSObject, NSApplicationDelegate, NSMenuDelegate {
    private var statusItem: NSStatusItem!
    private let menu = NSMenu()
    private let provider = ServicesProvider()
    private var questionWindow: QuestionWindowController?
    private var status: [String: Any] = [:]

    func applicationDidFinishLaunching(_ notification: Notification) {
        statusItem = NSStatusBar.system.statusItem(withLength: NSStatusItem.variableLength)
        if let url = Bundle.main.url(forResource: "StatusIcon", withExtension: "png"), let image = NSImage(contentsOf: url) {
            image.size = NSSize(width: 18, height: 18)
            statusItem.button?.image = image
        } else {
            statusItem.button?.title = "Inky"
        }
        statusItem.button?.toolTip = "Ask Inky"
        menu.delegate = self
        statusItem.menu = menu
        provider.app = self
        NSApp.servicesProvider = provider
        NSUpdateDynamicServices()
        HotKey.register { [weak self] in self?.hotKeyPressed() }
        guard Core.available else {
            showAlert(L.t("error"), L.t("coreMissing"))
            return
        }
        Core.run("setup", ["appPath": Bundle.main.bundlePath]) { [weak self] _ in
            self?.refreshStatus { status in
                if !(status["signedIn"] as? Bool ?? false) && !CommandLine.arguments.contains("--login") {
                    self?.runInteractive("signin")
                }
            }
        }
    }

    func applicationShouldHandleReopen(_ sender: NSApplication, hasVisibleWindows flag: Bool) -> Bool {
        // Double-click on the app while it runs: open the question window.
        showQuestionWindow(selection: "", from: nil)
        return true
    }

    private func refreshStatus(_ then: (([String: Any]) -> Void)? = nil) {
        Core.run("status") { [weak self] answer in
            guard let self = self else { return }
            if Core.ok(answer) {
                self.status = answer
                if let lang = answer["language"] as? String, ["de", "en", "fr", "it"].contains(lang) { L.lang = lang }
            }
            then?(answer)
        }
    }

    func menuNeedsUpdate(_ menu: NSMenu) {
        refreshStatus()
        rebuildMenu()
    }

    private func item(_ title: String, _ action: Selector?) -> NSMenuItem {
        let menuItem = NSMenuItem(title: title, action: action, keyEquivalent: "")
        menuItem.target = self
        return menuItem
    }

    private func rebuildMenu() {
        menu.removeAllItems()
        let signedIn = status["signedIn"] as? Bool ?? false
        let header = item(signedIn ? String(format: L.t("signedInAt"), (status["helperUrl"] as? String ?? "")) : L.t("notSignedIn"), nil)
        header.isEnabled = false
        menu.addItem(header)
        let ask = item(L.t("ask"), #selector(openQuestion))
        ask.keyEquivalent = "k"
        ask.keyEquivalentModifierMask = [.control, .option]
        menu.addItem(ask)
        menu.addItem(item(L.t("ocr"), #selector(recognizeScreen)))
        menu.addItem(NSMenuItem.separator())
        menu.addItem(item(L.t("folders"), #selector(openFolders)))
        let lesedienst = status["lesedienst"] as? [String: Any] ?? [:]
        let pending = lesedienst["pending"] as? Int ?? 0
        let sharing = item(L.t("sharing"), #selector(openSharing))
        if pending > 0 {
            sharing.title = L.t("sharing") + "  (" + String(format: L.t("pending"), pending) + ")"
        }
        menu.addItem(sharing)
        menu.addItem(NSMenuItem.separator())
        menu.addItem(signedIn ? item(L.t("signout"), #selector(signOut)) : item(L.t("signin"), #selector(signIn)))
        menu.addItem(item(L.t("settings"), #selector(openSettings)))
        let login = item(L.t("login"), #selector(toggleLogin))
        login.state = (status["startAtLogin"] as? Bool ?? true) ? .on : .off
        menu.addItem(login)
        if !Selection.trusted {
            menu.addItem(item(L.t("access"), #selector(allowAccessibility)))
        }
        menu.addItem(item(L.t("servicesHelp"), #selector(servicesHelp)))
        menu.addItem(NSMenuItem.separator())
        menu.addItem(item(L.t("quit"), #selector(quit)))
    }

    func setBusy(_ busy: Bool) {
        statusItem.button?.appearsDisabled = busy
        statusItem.button?.toolTip = busy ? String(format: L.t("working"), 0) : "Ask Inky"
    }

    func showAlert(_ title: String, _ text: String) {
        let alert = NSAlert()
        alert.messageText = title
        alert.informativeText = text
        NSApp.activate(ignoringOtherApps: true)
        alert.runModal()
    }

    func showQuestionWindow(selection: String, from app: NSRunningApplication?) {
        if questionWindow == nil { questionWindow = QuestionWindowController() }
        questionWindow?.present(selection: selection, from: app)
    }

    private func hotKeyPressed() {
        let front = NSWorkspace.shared.frontmostApplication
        let own = front?.bundleIdentifier == Bundle.main.bundleIdentifier
        let text = own ? "" : (Selection.selectedText() ?? "")
        showQuestionWindow(selection: text, from: own ? nil : front)
    }

    private func runInteractive(_ command: String) {
        NSApp.activate(ignoringOtherApps: true)
        Core.run(command) { [weak self] answer in
            if !Core.ok(answer), let code = answer["code"] as? String, code != "cancelled", !Core.message(answer).isEmpty {
                self?.showAlert(L.t("error"), Core.message(answer))
            } else if let message = answer["message"] as? String, Core.ok(answer), !message.isEmpty {
                NotificationHint.show(message)
            }
            self?.refreshStatus()
        }
    }

    @objc private func openQuestion() { showQuestionWindow(selection: "", from: nil) }
    @objc private func openFolders() { runInteractive("folders") }
    @objc private func openSharing() { runInteractive("sharing") }
    @objc private func signIn() { runInteractive("signin") }
    @objc private func signOut() { runInteractive("signout") }
    @objc private func openSettings() { runInteractive("settings") }

    @objc private func recognizeScreen() {
        Core.run("ocr") { [weak self] answer in
            if Core.ok(answer), let text = answer["text"] as? String {
                self?.showQuestionWindow(selection: text, from: nil)
            } else if (answer["code"] as? String ?? "") != "ocrCancelled" {
                self?.showAlert(L.t("error"), Core.message(answer))
            }
        }
    }

    @objc private func toggleLogin() {
        let enabled = !(status["startAtLogin"] as? Bool ?? true)
        Core.run("autostart", ["enabled": enabled, "appPath": Bundle.main.bundlePath]) { [weak self] _ in self?.refreshStatus() }
    }

    @objc private func allowAccessibility() {
        showAlert("Ask Inky", L.t("accessText"))
        Selection.askForPermission()
    }

    @objc private func servicesHelp() { showAlert("Ask Inky", L.t("servicesText")) }

    @objc private func quit() { NSApp.terminate(nil) }
}

// MARK: - Start

@main
struct AskInkyMain {
    @MainActor
    static func main() {
        let application = NSApplication.shared
        let delegate = AppDelegate()
        application.delegate = delegate
        application.setActivationPolicy(.accessory)
        application.run()
        _ = delegate
    }
}
