// Ask Inky for macOS 2.2.10 - native shell (Swift, AppKit). Copyright (c) LawDigital AG, Switzerland.
// (P18 W424 2.2.0; P18 W626 2.2.3: Services also in the context menu, screen text read locally with Apple Vision,
//  Red Ink logo in the question window, personal set-up link; P18 W628 2.2.4: shortcut Ctrl+Option+O, guided
//  permissions, progress panel for the Services, drop on the menu-bar icon (DARO's Mac agent, reviewed), and the
//  in-app update: "Neue Version verfügbar" -> download, check, swap with rollback, all done by askinky-core.
//  P18 W734 2.2.6: "replaced" only when the whole inserted text is in the field, never on a matching beginning.)
//
// This file only draws: the menu-bar item, the Services entries ("Ask Inky: Verbessern" ...), the global shortcut
// Ctrl+Option+K and the question window. Everything that talks to the Red Ink Helper (sign-in, questions, files,
// Lesedienst) runs in "askinky-core" next to this program (Contents/MacOS/askinky-core), called with JSON on
// stdin/stdout. No network code and no credential in this file.
//
// Built by build-mac.sh with: swiftc -O -swift-version 5 -parse-as-library -framework AppKit -framework Carbon -framework ApplicationServices -framework Vision -weak_framework ScreenCaptureKit AskInky.swift
// (ScreenCaptureKit is weak-linked: it exists from macOS 12.3 and is used only from macOS 14 on.)
// (Xcode Command Line Tools; no Xcode project, no Developer ID).

import AppKit
import ApplicationServices
import Carbon
import Vision
import ScreenCaptureKit

// MARK: - Texts of the shell (German, English, French, Italian)

enum L {
    static var lang: String = {
        let first = (Locale.preferredLanguages.first ?? "de").lowercased()
        let code = String(first.prefix(2))
        return ["de", "en", "fr", "it"].contains(code) ? code : "de"
    }()

    private static let table: [String: [String]] = [
        "ask": ["Fragen …", "Ask …", "Demander …", "Chiedi …"],
        "screenPermission": ["Bitte Ask Inky unter Datenschutz & Sicherheit → Bildschirmaufnahme erlauben. Falls macOS es verlangt, Ask Inky danach neu öffnen.", "Allow Ask Inky in Privacy & Security → Screen Recording. Reopen it if macOS requests it.", "Autorisez Ask Inky dans Confidentialité et sécurité → Enregistrement de l’écran. Relancez si macOS le demande.", "Consenti Ask Inky in Privacy e sicurezza → Registrazione schermo. Riapri se richiesto da macOS."],
        "captureEmpty": ["Kein Bildschirmausschnitt aufgenommen.", "No screen area captured.", "Aucune zone capturée.", "Nessuna area acquisita."],
        "ocrEmpty": ["Im Ausschnitt wurde kein Text erkannt.", "No text recognised in the selection.", "Aucun texte reconnu.", "Nessun testo riconosciuto."],
        "hotKeyUnavailable": ["Tastenkürzel nicht verfügbar", "Shortcut unavailable", "Raccourci indisponible", "Scorciatoia non disponibile"],
        "setupAX": ["Für Ctrl+Option+K in „Datenschutz & Sicherheit“ → „Bedienungshilfen“ den Schalter bei „Ask Inky“ einschalten. Danach hierher zurückkehren.", "For Ctrl+Option+K, open Privacy & Security → Accessibility and turn on Ask Inky. Then return here.", "Pour Ctrl+Option+K, activez Ask Inky dans Confidentialité et sécurité → Accessibilité, puis revenez ici.", "Per Ctrl+Option+K attiva Ask Inky in Privacy e sicurezza → Accessibilità, poi torna qui."],
        "setupScreen": ["Für Ctrl+Option+O die Bildschirmaufnahme für „Ask Inky“ erlauben. Falls macOS fragt, „Beenden und erneut öffnen“ wählen. Für eine Aufnahme beide Tasten loslassen und den Rahmen ziehen.", "Allow screen recording for Ask Inky. If prompted, choose Quit & Reopen. Press Ctrl+Option+O, release the keys, then drag a rectangle.", "Autorisez l’enregistrement de l’écran pour Ask Inky. Si demandé, quittez et rouvrez l’app. Appuyez sur Ctrl+Option+O, relâchez les touches et tracez un rectangle.", "Consenti la registrazione dello schermo per Ask Inky. Se richiesto, chiudi e riapri. Premi Ctrl+Option+O, rilascia i tasti e trascina un rettangolo."],
        "showPrivacy": ["Einstellungen öffnen", "Open Settings", "Ouvrir les réglages", "Apri impostazioni"],
        "later": ["Später", "Later", "Plus tard", "Più tardi"],
        "ocr": ["Text vom Bildschirm erkennen …", "Recognise text on screen …", "Reconnaître du texte à l'écran …", "Riconosci testo sullo schermo …"],
        "folders": ["Ordner für den Lesedienst …", "Folders for the Lesedienst …", "Dossiers du Lesedienst …", "Cartelle del Lesedienst …"],
        "sharing": ["Zugriff für andere Personen …", "Access for other people …", "Accès pour d'autres personnes …", "Accesso per altre persone …"],
        "signin": ["Anmelden …", "Sign in …", "Se connecter …", "Accedi …"],
        "signout": ["Abmelden", "Sign out", "Se déconnecter", "Esci"],
        "settings": ["Einstellungen …", "Settings …", "Paramètres …", "Impostazioni …"],
        "login": ["Beim Anmelden am Mac starten", "Start when logging in to the Mac", "Démarrer à l'ouverture de session", "Avvia all'accesso al Mac"],
        "access": ["Textauswahl und Ersetzen erlauben …", "Allow selection and replacement …", "Autoriser la sélection et le remplacement …", "Consenti selezione e sostituzione …"],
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
        "serviceWorking": ["Inky bearbeitet den Text …", "Inky is processing the text …", "Inky traite le texte …", "Inky sta elaborando il testo …"],
        "working": ["Inky arbeitet … %d s", "Inky is working … %d s", "Inky travaille … %d s", "Inky sta lavorando … %d s"],
        "copied": ["In die Zwischenablage kopiert.", "Copied to the clipboard.", "Copié dans le presse-papiers.", "Copiato negli appunti."],
        "pasteHint": ["In die Zwischenablage kopiert. Im Programm mit Cmd+V einfügen. (Für direktes Ersetzen im Menü «Ersetzen direkt im Programm erlauben» wählen.)", "Copied. Paste with Cmd+V in the app. (For direct replacing choose «Allow replacing directly in the app» in the menu.)", "Copié. Collez avec Cmd+V. (Pour remplacer directement, choisissez « Autoriser le remplacement direct » dans le menu.)", "Copiato. Incollare con Cmd+V. (Per sostituire direttamente scegliere «Consenti sostituzione diretta» nel menu.)"],
        "pasteUnverified": ["Eingefügt. Bitte im Programm prüfen; rückgängig mit Cmd+Z.", "Pasted. Please check it in the app; undo with Cmd+Z.", "Collé. Veuillez vérifier dans l'application; annuler avec Cmd+Z.", "Incollato. Si prega di verificare nell'app; annullare con Cmd+Z."],
        "replaced": ["Ersetzt. Rückgängig mit Cmd+Z im Programm.", "Replaced. Undo with Cmd+Z in the app.", "Remplacé. Annuler avec Cmd+Z.", "Sostituito. Annullare con Cmd+Z."],
        "shortcutNoSelection": ["Die aktive App hat keinen markierten Text übergeben. Kopieren Sie den Text und fügen Sie ihn hier ein.", "The active app supplied no selection. Copy the text and paste it here.", "L’application active n’a fourni aucune sélection. Copiez le texte et collez-le ici.", "L’app attiva non ha fornito alcuna selezione. Copia il testo e incollalo qui."],
        "shortcutNeedsAccess": ["Für Ctrl+Option+K bitte im Ask-Inky-Menü „Textauswahl und Ersetzen erlauben …“ wählen. Alternativ Text mit ⌘V einsetzen.", "For Ctrl+Option+K, choose “Allow selection and replacement …” in the Ask Inky menu. Or paste with ⌘V.", "Pour Ctrl+Option+K, choisissez « Autoriser la sélection et le remplacement … » dans le menu Ask Inky. Ou collez avec ⌘V.", "Per Ctrl+Option+K scegli «Consenti selezione e sostituzione …» nel menu Ask Inky. Oppure incolla con ⌘V."],
        "noSelectionHint": ["Tipp: Markieren Sie Text und wählen Sie im Kontextmenü «Dienste» > «Ask Inky: Fragen …», dann ist er hier schon eingesetzt.", "Tip: select text and choose «Services» > «Ask Inky: Ask …» in the context menu; it then appears here.", "Astuce : sélectionnez du texte puis « Services » > « Ask Inky : Demander … ».", "Suggerimento: selezionare il testo e scegliere «Servizi» > «Ask Inky: Chiedi …»."],
        "servicesText": ["Markieren Sie Text in einem beliebigen Programm (Mail, Pages, Word, Safari-Formular …), klicken Sie mit der rechten Maustaste darauf und wählen Sie «Dienste» > «Ask Inky: Verbessern», «Korrigieren» oder «Übersetzen». Der markierte Text wird durch das Ergebnis ersetzt (rückgängig mit Cmd+Z). «Ask Inky: Fragen …» öffnet das Fragefenster mit dem markierten Text.\n\nTastenkürzel: Ctrl+Option+K öffnet das Fragefenster. Eigene Tastenkürzel für die Dienste legen Sie in Systemeinstellungen > Tastatur > Tastaturkurzbefehle > Dienste > Text fest.\n\nFehlen die Einträge, einmal ab- und wieder anmelden oder den Mac neu starten.", "Select text in any app, right-click it and choose «Services» > «Ask Inky: Improve», «Correct» or «Translate». The selection is replaced by the result (undo with Cmd+Z). «Ask Inky: Ask …» opens the question window with the selected text.\n\nShortcut: Ctrl+Option+K opens the question window. Own shortcuts for the Services: System Settings > Keyboard > Keyboard Shortcuts > Services > Text.\n\nIf the entries are missing, log out and in again or restart the Mac.", "Sélectionnez du texte, clic droit, « Services » > « Ask Inky : Améliorer », « Corriger » ou « Traduire ». La sélection est remplacée (annuler avec Cmd+Z).\n\nRaccourci : Ctrl+Option+K ouvre la fenêtre de question. Raccourcis propres : Réglages Système > Clavier > Raccourcis > Services > Texte.", "Selezionare il testo, clic destro, «Servizi» > «Ask Inky: Migliora», «Correggi» o «Traduci». La selezione viene sostituita (annullare con Cmd+Z).\n\nScorciatoia: Ctrl+Opzione+K apre la finestra delle domande. Scorciatoie proprie: Impostazioni di Sistema > Tastiera > Abbreviazioni > Servizi > Testo."],
        "accessText": ["Für «Ersetzen» im Fragefenster und für den markierten Text beim Tastenkürzel braucht Ask Inky die Erlaubnis «Bedienungshilfen». macOS öffnet jetzt die Einstellung: dort «Ask Inky» einschalten. Ohne diese Erlaubnis funktionieren die Dienste trotzdem, und «Ersetzen» legt die Antwort in die Zwischenablage.", "For «Replace» in the question window and for the selected text with the shortcut, Ask Inky needs the «Accessibility» permission. macOS opens the setting now: switch on «Ask Inky» there. Without it the Services still work and «Replace» puts the answer on the clipboard.", "Pour « Remplacer » et pour le texte sélectionné avec le raccourci, Ask Inky a besoin de l'autorisation « Accessibilité ». Activez « Ask Inky » dans le réglage qui s'ouvre.", "Per «Sostituisci» e per il testo selezionato con la scorciatoia, Ask Inky ha bisogno dell'autorizzazione «Accessibilità». Attivare «Ask Inky» nell'impostazione che si apre."],
        "updateCheck": ["Nach Updates suchen …", "Check for updates …", "Rechercher des mises à jour …", "Cerca aggiornamenti …"],
        "updateTitle": ["Neue Version verfügbar", "New version available", "Nouvelle version disponible", "Nuova versione disponibile"],
        "updateText": ["Ask Inky %@ ist verfügbar (installiert: %@).\n\nAsk Inky lädt die Version von redink.ai, prüft sie und startet danach neu. Die bisherige Version bleibt erhalten, bis die neue läuft.\n\nHinweis: Diese Version ist ohne Apple-Entwicklerzertifikat signiert. macOS kann danach die Erlaubnis für Bedienungshilfen und Bildschirmaufnahme noch einmal verlangen; Ask Inky führt Sie dann durch die Einstellungen.", "Ask Inky %@ is available (installed: %@).\n\nAsk Inky downloads it from redink.ai, checks it and restarts. The current version is kept until the new one runs.\n\nNote: this version is signed without an Apple developer certificate. macOS may ask once more for Accessibility and Screen Recording afterwards; Ask Inky then guides you through the settings.", "Ask Inky %@ est disponible (installé : %@).\n\nAsk Inky la télécharge depuis redink.ai, la vérifie puis redémarre. La version actuelle est conservée jusqu'à ce que la nouvelle fonctionne.\n\nRemarque : cette version est signée sans certificat de développeur Apple. macOS peut redemander ensuite les autorisations Accessibilité et Enregistrement de l'écran ; Ask Inky vous guide alors dans les réglages.", "Ask Inky %@ è disponibile (installato: %@).\n\nAsk Inky la scarica da redink.ai, la verifica e si riavvia. La versione attuale resta finché la nuova funziona.\n\nNota: questa versione è firmata senza certificato sviluppatore Apple. In seguito macOS può chiedere di nuovo i permessi Accessibilità e Registrazione schermo; Ask Inky la guida nelle impostazioni."],
        "updateNow": ["Jetzt aktualisieren", "Update now", "Mettre à jour", "Aggiorna ora"],
        "updateDownloading": ["Neue Version wird geladen …", "Downloading the new version …", "Téléchargement de la nouvelle version …", "Download della nuova versione …"],
        "updateBusy": ["Ask Inky aktualisiert sich, sobald keine Anfrage mehr läuft.", "Ask Inky updates as soon as no request is running.", "Ask Inky se mettra à jour dès qu'aucune demande n'est en cours.", "Ask Inky si aggiornerà appena nessuna richiesta è in corso."],
        "updateDone": ["Ask Inky wurde auf Version %@ aktualisiert.", "Ask Inky was updated to version %@.", "Ask Inky a été mis à jour vers la version %@.", "Ask Inky è stato aggiornato alla versione %@."],
        "updateRolledBack": ["Das Update auf Version %@ hat nicht geklappt. Ask Inky läuft weiter mit Version %@. Ask Inky versucht es später wieder; Sie können auch im Menü «Nach Updates suchen …» wählen.", "The update to version %@ did not work. Ask Inky keeps running with version %@ and tries again later; you can also choose «Check for updates …» in the menu.", "La mise à jour vers la version %@ a échoué. Ask Inky continue avec la version %@ et réessaiera plus tard ; vous pouvez aussi choisir « Rechercher des mises à jour … » dans le menu.", "L'aggiornamento alla versione %@ non è riuscito. Ask Inky continua con la versione %@ e riproverà più tardi; può anche scegliere «Cerca aggiornamenti …» nel menu."],        "coreMissing": ["Ask Inky ist unvollständig installiert (askinky-core fehlt). Bitte neu bauen.", "Ask Inky is installed incompletely (askinky-core missing). Please build it again.", "Ask Inky est incomplet (askinky-core manque).", "Ask Inky è incompleto (manca askinky-core)."],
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

// P18 W626 (2.2.3): screen text is recognised ON THIS MAC with Apple Vision (no network, no Helper call).
// The language is read on the main thread by the caller (L.lang may change there) and passed in (W628: kept for
// both paths of the Mac agent's version, the rectangle and the window picker).
enum ScreenText {
    static func recognize(_ url: URL, lang: String) throws -> String {
        try recognize(VNImageRequestHandler(url: url, options: [:]), lang: lang)
    }

    static func recognize(_ handler: VNImageRequestHandler, lang: String) throws -> String {
        let request = VNRecognizeTextRequest()
        request.recognitionLevel = .accurate
        let supported = try request.supportedRecognitionLanguages()
        let preferred = [lang] + ["de", "en", "fr", "it"].filter { $0 != lang }
        let languages = preferred.compactMap { code in
            supported.first { $0 == code || $0.hasPrefix(code + "-") }
        }
        if !languages.isEmpty { request.recognitionLanguages = languages }
        try handler.perform([request])
        return (request.results ?? []).compactMap { $0.topCandidates(1).first?.string }.joined(separator: "\n")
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

    /// Invoke the native Edit > Copy command, including in Chromium-based text views.
    static func pressCopyMenuItem(pid: pid_t) -> Bool {
        func attribute(_ element: AXUIElement, _ key: CFString) -> CFTypeRef? {
            var value: CFTypeRef?
            guard AXUIElementCopyAttributeValue(element, key, &value) == .success else { return nil }
            return value
        }
        func children(_ element: AXUIElement) -> [AXUIElement] {
            attribute(element, kAXChildrenAttribute as CFString) as? [AXUIElement] ?? []
        }
        let application = AXUIElementCreateApplication(pid)
        guard let bar = attribute(application, kAXMenuBarAttribute as CFString),
              CFGetTypeID(bar) == AXUIElementGetTypeID() else { return false }
        for top in children(bar as! AXUIElement) {
            for menu in children(top) {
                for item in children(menu) {
                    guard (attribute(item, kAXMenuItemCmdCharAttribute as CFString) as? String)?.lowercased() == "c",
                          (attribute(item, kAXMenuItemCmdModifiersAttribute as CFString) as? NSNumber)?.intValue == 0,
                          (attribute(item, kAXEnabledAttribute as CFString) as? Bool) == true else { continue }
                    return AXUIElementPerformAction(item, kAXPressAction as CFString) == .success
                }
            }
        }
        return false
    }

    /// Some apps support Copy but omit AXSelectedText for their focused element.
    @MainActor
    static func copySelectedText(from app: NSRunningApplication) async -> String? {
        let pid = app.processIdentifier
        guard trusted, NSWorkspace.shared.frontmostApplication?.processIdentifier == pid,
              let down = CGEvent(keyboardEventSource: nil, virtualKey: CGKeyCode(kVK_ANSI_C), keyDown: true),
              let up = CGEvent(keyboardEventSource: nil, virtualKey: CGKeyCode(kVK_ANSI_C), keyDown: false) else { return nil }

        // Let the user release the global shortcut before delivering another command.
        for _ in 0..<80 {
            let flags = CGEventSource.flagsState(.combinedSessionState)
            if flags.intersection([.maskControl, .maskAlternate]).isEmpty { break }
            try? await Task.sleep(nanoseconds: 25_000_000)
        }
        guard NSWorkspace.shared.frontmostApplication?.processIdentifier == pid else { return nil }
        let board = NSPasteboard.general
        let originalCount = board.changeCount
        var original: [NSPasteboardItem] = []
        for item in board.pasteboardItems ?? [] {
            let snapshot = NSPasteboardItem()
            for type in item.types {
                guard let data = item.data(forType: type), snapshot.setData(data, forType: type) else { return nil }
            }
            original.append(snapshot)
        }
        guard board.changeCount == originalCount,
              NSWorkspace.shared.frontmostApplication?.processIdentifier == pid else { return nil }

        down.flags = .maskCommand
        up.flags = .maskCommand
        if !pressCopyMenuItem(pid: pid) {
            down.postToPid(pid)
            up.postToPid(pid)
        }

        for _ in 0..<80 {
            try? await Task.sleep(nanoseconds: 25_000_000)
            guard NSWorkspace.shared.frontmostApplication?.processIdentifier == pid else { return nil }
            let copiedCount = board.changeCount
            guard copiedCount != originalCount else { continue }
            guard let copied = board.string(forType: .string), !copied.isEmpty else { continue }
            guard board.changeCount == copiedCount else { return nil }
            board.clearContents()
            if !original.isEmpty { board.writeObjects(original) }
            return copied
        }
        return nil
    }

    enum PasteResult { case replaced, unverified, copiedOnly }

    /// Upper bounds for the after-paste check (characters, UTF-16), so a huge field never blocks the UI.
    static let maxVerifiedPasteLength = 200_000
    static let maxVerifiedFieldLength = 2_000_000

    /// Line endings unified (CRLF, CR, U+2028/2029 -> LF) and trailing whitespace of the whole text removed.
    static func normalisedForCompare(_ s: String) -> String {
        var out = s.replacingOccurrences(of: "\r\n", with: "\n")
        out = out.replacingOccurrences(of: "\r", with: "\n")
        out = out.replacingOccurrences(of: "\u{2028}", with: "\n")
        out = out.replacingOccurrences(of: "\u{2029}", with: "\n")
        while let last = out.last, last.isWhitespace { out.removeLast() }
        return out
    }
    /// Value (or selected text) of the focused element of the given app, when it exposes one.
    static func focusedText(pid: pid_t) -> String? {
        let application = AXUIElementCreateApplication(pid)
        var focused: CFTypeRef?
        guard AXUIElementCopyAttributeValue(application, kAXFocusedUIElementAttribute as CFString, &focused) == .success,
              let element = focused, CFGetTypeID(element) == AXUIElementGetTypeID() else { return nil }
        var value: CFTypeRef?
        // swiftlint:disable:next force_cast
        if AXUIElementCopyAttributeValue(element as! AXUIElement, kAXValueAttribute as CFString, &value) == .success, let text = value as? String {
            return text
        }
        return nil
    }

    /// P30-093: pastes into exactly the app that was in front when the question was asked. The text is put on the
    /// clipboard with a full snapshot of every clipboard item and type; Cmd+V goes only to that process and only while it
    /// is in front. "replaced" is reported only when the app's focused field shows the answer afterwards; otherwise the
    /// result is "unverified" (pasted, please check) or "copiedOnly" (nothing sent; the answer stays on the clipboard
    /// for a conscious Cmd+V). The previous clipboard is restored only if nobody changed the clipboard meanwhile.
    @MainActor
    static func paste(_ text: String, into app: NSRunningApplication?) async -> PasteResult {
        let board = NSPasteboard.general
        var original: [NSPasteboardItem] = []
        var snapshotComplete = true
        for item in board.pasteboardItems ?? [] {
            let snapshot = NSPasteboardItem()
            for type in item.types {
                if let data = item.data(forType: type), snapshot.setData(data, forType: type) { continue }
                snapshotComplete = false
            }
            original.append(snapshot)
        }
        board.clearContents()
        board.setString(text, forType: .string)
        let ownCount = board.changeCount
        guard trusted, let app = app, !app.isTerminated else { return .copiedOnly }
        let pid = app.processIdentifier
        app.activate(options: [])
        var inFront = false
        for _ in 0..<80 {
            if NSWorkspace.shared.frontmostApplication?.processIdentifier == pid { inFront = true; break }
            try? await Task.sleep(nanoseconds: 25_000_000)
        }
        // A focus change to another app (or the user switching) must not receive the text.
        guard inFront, board.changeCount == ownCount else { return .copiedOnly }
        let before = focusedText(pid: pid)
        guard let down = CGEvent(keyboardEventSource: nil, virtualKey: CGKeyCode(kVK_ANSI_V), keyDown: true),
              let up = CGEvent(keyboardEventSource: nil, virtualKey: CGKeyCode(kVK_ANSI_V), keyDown: false) else { return .copiedOnly }
        down.flags = .maskCommand
        up.flags = .maskCommand
        guard NSWorkspace.shared.frontmostApplication?.processIdentifier == pid else { return .copiedOnly }
        down.postToPid(pid)
        up.postToPid(pid)
        var result = PasteResult.unverified
        // BUG-10096: "replaced" only when the whole inserted text is in the field (line endings normalised).
        // A matching beginning is not enough; very long texts are reported as unverified with the hint.
        let expected = normalisedForCompare(text)
        let canVerify = !expected.isEmpty && expected.utf16.count <= maxVerifiedPasteLength
        for _ in 0..<40 {
            try? await Task.sleep(nanoseconds: 25_000_000)
            guard canVerify, let after = focusedText(pid: pid), after != before,
                  after.utf16.count <= maxVerifiedFieldLength else { continue }
            if normalisedForCompare(after).contains(expected) { result = .replaced; break }
        }
        // Give the target app time to read the clipboard, then restore it only if it is still our own content.
        try? await Task.sleep(nanoseconds: 700_000_000)
        if board.changeCount == ownCount, snapshotComplete {
            board.clearContents()
            if !original.isEmpty { board.writeObjects(original) }
        }
        return result
    }
}

// MARK: - Global shortcut Ctrl+Option+K (Carbon hot key; needs no permission)

/// The Carbon callback (a plain C function): hands the key press to the main thread.
private func hotKeyCallback(_ next: EventHandlerCallRef?, _ event: EventRef?, _ data: UnsafeMutableRawPointer?) -> OSStatus {
    guard let event = event else { return OSStatus(eventNotHandledErr) }
    var identifier = EventHotKeyID()
    let result = GetEventParameter(event, EventParamName(kEventParamDirectObject),
                                   EventParamType(typeEventHotKeyID), nil,
                                   MemoryLayout<EventHotKeyID>.size, nil, &identifier)
    guard result == noErr, identifier.signature == 0x494E4B59 else { return OSStatus(eventNotHandledErr) }
    let id = identifier.id
    Task { @MainActor in HotKey.actions[id]?() }
    return noErr
}

@MainActor
enum HotKey {
    static var references: [EventHotKeyRef] = []
    static var actions: [UInt32: () -> Void] = [:]

    static func register(ask: @escaping () -> Void, ocr: @escaping () -> Void) -> [String] {
        var eventType = EventTypeSpec(eventClass: OSType(kEventClassKeyboard), eventKind: UInt32(kEventHotKeyPressed))
        guard InstallEventHandler(GetApplicationEventTarget(), hotKeyCallback, 1, &eventType, nil, nil) == noErr else {
            return ["Ctrl+Option+K", "Ctrl+Option+O"]
        }
        var failed: [String] = []
        for (id, key, label, action) in [(UInt32(1), kVK_ANSI_K, "Ctrl+Option+K", ask),
                                         (UInt32(2), kVK_ANSI_O, "Ctrl+Option+O", ocr)] {
            var reference: EventHotKeyRef?
            let status = RegisterEventHotKey(UInt32(key), UInt32(controlKey | optionKey),
                                             EventHotKeyID(signature: 0x494E4B59, id: id),
                                             GetApplicationEventTarget(), 0, &reference)
            if status == noErr, let reference = reference {
                references.append(reference)
                actions[id] = action
            } else { failed.append(label) }
        }
        return failed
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

        // P18 W626: visible product mark - Red Ink logo (Contents/Resources/Logo.png) left of the title.
        var top: [NSView] = []
        if let url = Bundle.main.url(forResource: "Logo", withExtension: "png"), let image = NSImage(contentsOf: url) {
            let logo = NSImageView(image: image)
            logo.imageScaling = .scaleProportionallyUpOrDown
            logo.translatesAutoresizingMaskIntoConstraints = false
            logo.widthAnchor.constraint(equalToConstant: 28).isActive = true
            logo.heightAnchor.constraint(equalToConstant: 28).isActive = true
            logo.setAccessibilityLabel("Red Ink")
            let title = NSTextField(labelWithString: "Ask Inky")
            title.font = NSFont.systemFont(ofSize: 15, weight: .semibold)
            let header = NSStackView(views: [logo, title, spacer()])
            header.orientation = .horizontal
            header.alignment = .centerY
            header.spacing = 8
            top.append(header)
        }
        let stack = NSStackView(views: top + [label(L.t("selection")), scroll(selectionView, height: 70, editable: true),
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

    func present(selection: String, from app: NSRunningApplication?, selectionHint: String? = nil) {
        targetApp = app
        if !selection.isEmpty || selectionHint != nil {
            selectionView.string = selection
        }
        if let selectionHint = selectionHint, selection.isEmpty {
            statusLabel.stringValue = selectionHint
        } else if selection.isEmpty && selectionView.string.isEmpty {
            statusLabel.stringValue = L.t("noSelectionHint")
        }
        showWindow(nil)
        window?.center()
        NSApp.activate(ignoringOtherApps: true)
        window?.makeKeyAndOrderFront(nil)
        window?.makeFirstResponder(selection.isEmpty && selectionHint != nil ? selectionView : questionView)
        loadCapabilities(preserveStatus: selection.isEmpty && selectionHint != nil)
    }

    private func loadCapabilities(preserveStatus: Bool = false) {
        Core.run("caps") { [weak self] answer in
            guard let self = self else { return }
            guard Core.ok(answer) else {
                if !preserveStatus { self.statusLabel.stringValue = Core.message(answer) }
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
        let text = answerPlain
        let target = targetApp
        replaceButton.isEnabled = false
        Task { @MainActor in
            let result = await Selection.paste(text, into: target)
            updateButtons()
            switch result {
            case .replaced:
                window?.orderOut(nil)
                NotificationHint.show(L.t("replaced"))
            case .unverified:
                window?.orderOut(nil)
                NotificationHint.show(L.t("pasteUnverified"))
            case .copiedOnly:
                statusLabel.stringValue = L.t("pasteHint")
            }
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

    /// P18 W628: no in-app update while a question or a file is being processed.
    var isBusy: Bool { return running != nil }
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

@available(macOS 14.0, *)
final class WindowOCR: NSObject, SCContentSharingPickerObserver {
    private var active = false
    private var completion: ((Result<String, Error>?) -> Void)?
    private var lang = "de"

    @MainActor func selectWindow(completion: @escaping (Result<String, Error>?) -> Void) {
        guard !active else { return }
        active = true
        lang = L.lang
        self.completion = completion
        let picker = SCContentSharingPicker.shared
        var configuration = SCContentSharingPickerConfiguration()
        configuration.allowedPickerModes = [.singleWindow]
        picker.defaultConfiguration = configuration
        picker.add(self)
        picker.isActive = true
        picker.present(using: .window)
    }

    @MainActor private func finish(_ result: Result<String, Error>?) {
        guard active else { return }
        active = false
        SCContentSharingPicker.shared.remove(self)
        SCContentSharingPicker.shared.isActive = false
        let callback = completion
        completion = nil
        callback?(result)
    }

    func contentSharingPicker(_ picker: SCContentSharingPicker, didCancelFor stream: SCStream?) {
        Task { @MainActor in finish(nil) }
    }
    func contentSharingPickerStartDidFailWithError(_ error: Error) {
        Task { @MainActor in finish(.failure(error)) }
    }
    func contentSharingPicker(_ picker: SCContentSharingPicker, didUpdateWith filter: SCContentFilter, for stream: SCStream?) {
        Self.capture(filter, lang: lang) { result in
            Task { @MainActor in self.finish(result) }
        }
    }

    static func capture(_ filter: SCContentFilter, lang: String, completion: @escaping (Result<String, Error>) -> Void) {
        let config = SCStreamConfiguration()
        config.width = max(1, Int(filter.contentRect.width * CGFloat(filter.pointPixelScale)))
        config.height = max(1, Int(filter.contentRect.height * CGFloat(filter.pointPixelScale)))
        config.showsCursor = false
        SCScreenshotManager.captureImage(contentFilter: filter, configuration: config) { image, error in
            if let error = error {
                completion(.failure(error))
            } else if let image = image {
                DispatchQueue.global(qos: .userInitiated).async {
                    let result = Result { try ScreenText.recognize(VNImageRequestHandler(cgImage: image, options: [:]), lang: lang)
                        .trimmingCharacters(in: .whitespacesAndNewlines) }
                    completion(result)
                }
            } else {
                completion(.success(""))
            }
        }
    }
}

/// A drop on the menu-bar icon is an explicit handoff by the source app.
final class StatusTextDrop: NSView {
    var receive: ((String) -> Void)?
    weak var button: NSStatusBarButton?

    init(button: NSStatusBarButton) {
        self.button = button
        super.init(frame: button.bounds)
        autoresizingMask = [.width, .height]
        registerForDraggedTypes([.string, .rtf])
    }
    required init?(coder: NSCoder) { return nil }

    override func mouseDown(with event: NSEvent) { button?.mouseDown(with: event) }
    override func rightMouseDown(with event: NSEvent) { button?.rightMouseDown(with: event) }

    override func draggingEntered(_ sender: NSDraggingInfo) -> NSDragOperation {
        guard sender.draggingSourceOperationMask.contains(.copy),
              sender.draggingPasteboard.availableType(from: [.string, .rtf]) != nil else { return [] }
        return .copy
    }

    func accept(_ board: NSPasteboard) -> Bool {
        let text = board.string(forType: .string) ?? board.data(forType: .rtf).flatMap {
            NSAttributedString(rtf: $0, documentAttributes: nil)?.string
        }
        guard let text = text, !text.isEmpty, let receive = receive else { return false }
        receive(text)
        return true
    }
    override func performDragOperation(_ sender: NSDraggingInfo) -> Bool {
        accept(sender.draggingPasteboard)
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
    // P18 W626c: personal set-up link redink-askinky://setup?helper=..&setup_token=.. (Info.plist CFBundleURLTypes).
    // The core checks it (https only, preview from that server, the server must name the same address) and asks
    // the person once, naming server and account, before it redeems the one-time token.
    private var launched = false
    private var pendingSetupLink: String?

    func applicationWillFinishLaunching(_ notification: Notification) {
        NSAppleEventManager.shared().setEventHandler(self, andSelector: #selector(handleGetURL(_:withReply:)),
                                                     forEventClass: AEEventClass(kInternetEventClass), andEventID: AEEventID(kAEGetURL))
    }

    @objc func handleGetURL(_ event: NSAppleEventDescriptor, withReply reply: NSAppleEventDescriptor) {
        guard let link = event.paramDescriptor(forKeyword: keyDirectObject)?.stringValue,
              link.count <= 2048, link.lowercased().hasPrefix("redink-askinky://setup") else { return }
        if launched { runSetupLink(link) } else { pendingSetupLink = link }
    }

    private func runSetupLink(_ link: String) {
        NSApp.activate(ignoringOtherApps: true)
        Core.run("setup-link", ["url": link]) { [weak self] answer in
            if !Core.ok(answer), let code = answer["code"] as? String, code != "cancelled", !Core.message(answer).isEmpty {
                self?.showAlert(L.t("error"), Core.message(answer))
            }
            // 2.2.9 (BUG-11906/11907, as Windows 2.1.13): signed in -> the question window; still not signed in
            // (declined, expired or used link) -> the sign-in opens by itself.
            let succeeded = Core.ok(answer)
            self?.refreshStatus { status in
                if status["signedIn"] as? Bool ?? false {
                    if succeeded { self?.showQuestionWindow(selection: "", from: nil) }
                } else {
                    self?.runInteractive("signin")
                }
            }
        }
    }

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
        if let button = statusItem.button {
            let drop = StatusTextDrop(button: button)
            drop.receive = { [weak self] text in
                self?.showQuestionWindow(selection: text, from: NSWorkspace.shared.frontmostApplication)
            }
            button.addSubview(drop)
        }
        provider.app = self
        NSApp.servicesProvider = provider
        NSUpdateDynamicServices()
        let unavailable = HotKey.register(ask: { [weak self] in self?.hotKeyPressed() },
                                          ocr: { [weak self] in self?.recognizeScreen() })
        if CommandLine.arguments.contains("--shortcut-diagnostics") {
            let info = "K=\(HotKey.actions[1] != nil) O=\(HotKey.actions[2] != nil) AX=\(Selection.trusted)\n"
            FileHandle.standardOutput.write(Data(info.utf8))
        }
        if !unavailable.isEmpty { showAlert(L.t("hotKeyUnavailable"), unavailable.joined(separator: ", ")) }
        guard Core.available else {
            showAlert(L.t("error"), L.t("coreMissing"))
            return
        }
        // P18 W628: first tell a running update that this version started (the swap script keeps the previous
        // version until then), or learn that an update was rolled back.
        Core.run("update-confirm", ["appPath": Bundle.main.bundlePath]) { [weak self] answer in
            self?.updateResult(answer)
            self?.beginPermissionSetup()
        }
    }

    private var setupPanel: NSPanel?
    private var setupMessage = NSTextField(wrappingLabelWithString: "")
    private var awaitingScreen = false
    private var setupTimer: Timer?

    private func beginPermissionSetup() {
        let preferences = UserDefaults.standard
        let hasAccess = Selection.trusted
        let hasScreen = CGPreflightScreenCaptureAccess()
        let requestAX = !hasAccess && !preferences.bool(forKey: "didOfferSelectionAccess")
        let requestScreen = !hasScreen && !preferences.bool(forKey: "didOfferScreenAccess")
        if CommandLine.arguments.contains("--shortcut-diagnostics") {
            let line = "offerAX=\(requestAX) offerScreen=\(requestScreen) screen=\(hasScreen)\n"
            FileHandle.standardOutput.write(Data(line.utf8))
        }
        guard requestAX || requestScreen else {
            finishPermissionSetup()
            return
        }
        let panel = NSPanel(contentRect: NSRect(x: 0, y: 0, width: 460, height: 145),
                            styleMask: [.titled], backing: .buffered, defer: false)
        panel.title = "Ask Inky"
        panel.hidesOnDeactivate = false
        setupMessage.frame = NSRect(x: 20, y: 65, width: 420, height: 64)
        let settings = NSButton(title: L.t("showPrivacy"), target: self, action: #selector(openSetupSettings))
        let later = NSButton(title: L.t("later"), target: self, action: #selector(finishPermissionSetup))
        let buttons = NSStackView(views: [later, settings])
        buttons.frame = NSRect(x: 20, y: 18, width: 420, height: 32)
        panel.contentView?.addSubview(setupMessage)
        panel.contentView?.addSubview(buttons)
        setupPanel = panel
        panel.center()
        NSApp.activate(ignoringOtherApps: true)
        panel.makeKeyAndOrderFront(nil)
        setupTimer = Timer.scheduledTimer(withTimeInterval: 1, repeats: true) { [weak self] _ in
            Task { @MainActor in self?.checkSetupPermissions() }
        }
        if requestAX {
            preferences.set(true, forKey: "didOfferSelectionAccess")
            setupMessage.stringValue = L.t("setupAX")
            Selection.askForPermission()
            openSetupSettings()
        } else { offerScreenPermission() }
    }

    @objc private func openSetupSettings() {
        let pane = awaitingScreen ? "Privacy_ScreenCapture" : "Privacy_Accessibility"
        if let url = URL(string: "x-apple.systempreferences:com.apple.preference.security?" + pane) {
            NSWorkspace.shared.open(url)
        }
    }

    private func checkSetupPermissions() {
        guard setupPanel != nil, awaitingScreen || Selection.trusted else { return }
        if CGPreflightScreenCaptureAccess() {
            finishPermissionSetup()
        } else if !awaitingScreen { offerScreenPermission() }
    }

    private func offerScreenPermission() {
        guard !UserDefaults.standard.bool(forKey: "didOfferScreenAccess") else {
            finishPermissionSetup()
            return
        }
        UserDefaults.standard.set(true, forKey: "didOfferScreenAccess")
        awaitingScreen = true
        setupMessage.stringValue = L.t("setupScreen")
        if CGRequestScreenCaptureAccess() { finishPermissionSetup() }
        else { openSetupSettings() }
    }

    private var setupFinished = false

    @objc private func finishPermissionSetup() {
        // P18 W628 (BUG-8481): "Später", the 1-s timer and the screen-permission path can each end the set-up; the
        // core set-up and the sign-in dialog must run only once.
        guard !setupFinished else { return }
        setupFinished = true
        if setupPanel != nil {
            UserDefaults.standard.set(true, forKey: "didOfferSelectionAccess")
            UserDefaults.standard.set(true, forKey: "didOfferScreenAccess")
        }
        setupTimer?.invalidate()
        setupTimer = nil
        setupPanel?.orderOut(nil)
        setupPanel = nil
        Core.run("setup", ["appPath": Bundle.main.bundlePath]) { [weak self] _ in
            self?.launched = true
            if let link = self?.pendingSetupLink {
                self?.pendingSetupLink = nil
                self?.runSetupLink(link)
                self?.startUpdateChecks()
                return
            }
            self?.refreshStatus { status in
                if !(status["signedIn"] as? Bool ?? false) && !CommandLine.arguments.contains("--login") {
                    self?.runInteractive("signin")
                }
                self?.startUpdateChecks()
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
        let ocr = item(L.t("ocr"), #selector(recognizeScreen))
        if HotKey.actions[2] != nil {
            ocr.keyEquivalent = "o"
            ocr.keyEquivalentModifierMask = [.control, .option]
        }
        menu.addItem(ocr)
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
        if !CGPreflightScreenCaptureAccess() {
            menu.addItem(item(L.t("showPrivacy") + " … (" + L.t("ocr") + ")", #selector(openScreenPrivacy)))
        }
        menu.addItem(item(L.t("servicesHelp"), #selector(servicesHelp)))
        menu.addItem(item(L.t("updateCheck"), #selector(checkForUpdatesManually)))
        menu.addItem(NSMenuItem.separator())
        menu.addItem(item(L.t("quit"), #selector(quit)))
    }

    private var busyCount = 0
    private var progressPanel: NSPanel?
    private var progressIndicator: NSProgressIndicator?
    private var progressLabel: NSTextField?

    func setBusy(_ busy: Bool, text: String? = nil) {
        busyCount = max(0, busyCount + (busy ? 1 : -1))   // P18 W628: never below zero
        if busyCount == 0 {
            progressIndicator?.stopAnimation(nil)
            progressPanel?.orderOut(nil)
            return
        }
        guard busy && busyCount == 1 else { return }
        if progressPanel == nil {
            let panel = NSPanel(contentRect: NSRect(x: 0, y: 0, width: 265, height: 64),
                                styleMask: [.titled, .nonactivatingPanel], backing: .buffered, defer: false)
            panel.title = "Ask Inky"
            panel.level = .floating
            panel.hidesOnDeactivate = false
            panel.ignoresMouseEvents = true
            panel.collectionBehavior = [.moveToActiveSpace, .fullScreenAuxiliary]
            let spinner = NSProgressIndicator(frame: NSRect(x: 18, y: 19, width: 26, height: 26))
            spinner.style = .spinning
            spinner.isIndeterminate = true
            let label = NSTextField(labelWithString: L.t("serviceWorking"))
            label.frame = NSRect(x: 56, y: 19, width: 200, height: 24)
            label.lineBreakMode = .byTruncatingTail
            panel.contentView?.addSubview(spinner)
            panel.contentView?.addSubview(label)
            progressPanel = panel
            progressIndicator = spinner
            progressLabel = label
        }
        progressLabel?.stringValue = text ?? L.t("serviceWorking")
        progressPanel?.center()
        progressPanel?.orderFrontRegardless()
        progressIndicator?.startAnimation(nil)
        progressPanel?.displayIfNeeded()
    }

    func showAlert(_ title: String, _ text: String) {
        let alert = NSAlert()
        alert.messageText = title
        alert.informativeText = text
        NSApp.activate(ignoringOtherApps: true)
        alert.runModal()
    }

    func showQuestionWindow(selection: String, from app: NSRunningApplication?, selectionHint: String? = nil) {
        if questionWindow == nil { questionWindow = QuestionWindowController() }
        questionWindow?.present(selection: selection, from: app, selectionHint: selectionHint)
    }

    private var readingShortcutSelection = false

    private func hotKeyPressed() {
        guard !readingShortcutSelection else { return }
        guard let front = NSWorkspace.shared.frontmostApplication,
              front.processIdentifier != ProcessInfo.processInfo.processIdentifier else {
            showQuestionWindow(selection: "", from: nil)
            return
        }
        guard Selection.trusted else {
            showQuestionWindow(selection: "", from: front, selectionHint: L.t("shortcutNeedsAccess"))
            return
        }
        if let text = Selection.selectedText() {
            showQuestionWindow(selection: text, from: front)
            return
        }
        readingShortcutSelection = true
        Task { @MainActor in
            defer { readingShortcutSelection = false }
            let text = await Selection.copySelectedText(from: front)
            guard NSWorkspace.shared.frontmostApplication?.processIdentifier == front.processIdentifier else { return }
            showQuestionWindow(selection: text ?? "", from: front, selectionHint: L.t("shortcutNoSelection"))
        }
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

    private var windowPicker: AnyObject?

    @objc private func recognizeScreen() {
        guard CGPreflightScreenCaptureAccess() else {
            if #available(macOS 14.0, *) {
                let picker = windowPicker as? WindowOCR ?? WindowOCR()
                windowPicker = picker
                picker.selectWindow { [weak self] result in
                    switch result {
                    case .success(let text) where !text.isEmpty: self?.showQuestionWindow(selection: text, from: nil)
                    case .success: self?.showAlert(L.t("error"), L.t("ocrEmpty"))
                    case .failure(let error): self?.showAlert(L.t("error"), error.localizedDescription)
                    case nil: break
                    }
                }
            } else { NotificationHint.show(L.t("screenPermission")) }
            return
        }
        // P18 W626: the screenshot lives only in a private temp folder (0700) and is deleted right after reading.
        let lang = L.lang
        DispatchQueue.global(qos: .userInitiated).async {
            let files = FileManager.default
            let directory = files.temporaryDirectory.appendingPathComponent(UUID().uuidString)
            do {
                try files.createDirectory(at: directory, withIntermediateDirectories: false,
                                          attributes: [.posixPermissions: 0o700])
                defer { try? files.removeItem(at: directory) }
                let image = directory.appendingPathComponent("selection.png")
                let capture = Process()
                capture.executableURL = URL(fileURLWithPath: "/usr/sbin/screencapture")
                capture.arguments = ["-i", "-s", "-x", "-t", "png", image.path]
                try capture.run()
                capture.waitUntilExit()
                guard capture.terminationStatus == 0, files.fileExists(atPath: image.path) else {
                    DispatchQueue.main.async { NotificationHint.show(L.t("captureEmpty")) }
                    return
                }
                let text = try ScreenText.recognize(image, lang: lang)
                    .trimmingCharacters(in: .whitespacesAndNewlines)
                DispatchQueue.main.async {
                    if text.isEmpty { self.showAlert(L.t("error"), L.t("ocrEmpty")) }
                    else { self.showQuestionWindow(selection: text, from: nil) }
                }
            } catch {
                DispatchQueue.main.async { self.showAlert(L.t("error"), error.localizedDescription) }
            }
        }
    }

    // MARK: In-app update (P18 W628, DARO UID 1587)
    //
    // The shell only asks the person and shows progress. askinky-core asks the Helper (signed manifest, checked
    // there), downloads, checks SHA-256, bundle id, version, signature and architecture, and starts the swap script.
    // Nothing happens silently: every update needs "Jetzt aktualisieren"; "Später" asks again after 20 h.
    // No update while a question, a file, a Service or the shortcut is being processed.

    private var updateTimer: Timer?
    private var updateRunning = false
    private var updateDialogOpen = false

    private var requestRunning: Bool {
        return busyCount > 0 || (questionWindow?.isBusy ?? false) || readingShortcutSelection
    }

    private func updateResult(_ answer: [String: Any]) {
        if let version = answer["updated"] as? String {
            // A new signature (ad hoc, no Developer ID): macOS may want the permissions once more -> guided set-up again.
            UserDefaults.standard.set(false, forKey: "didOfferSelectionAccess")
            UserDefaults.standard.set(false, forKey: "didOfferScreenAccess")
            NotificationHint.show(String(format: L.t("updateDone"), version))
        } else if let version = answer["rolledBack"] as? String {
            showAlert(L.t("updateTitle"), String(format: L.t("updateRolledBack"), version, answer["current"] as? String ?? ""))
        }
    }

    private func startUpdateChecks() {
        guard updateTimer == nil else { return }
        checkForUpdate(manual: false)
        // The core asks the Helper only when 20 h have passed; the hourly tick is cheap (a local file).
        updateTimer = Timer.scheduledTimer(withTimeInterval: 3600, repeats: true) { [weak self] _ in
            Task { @MainActor in self?.checkForUpdate(manual: false) }
        }
    }

    @objc private func checkForUpdatesManually() { checkForUpdate(manual: true) }

    private func checkForUpdate(manual: Bool) {
        guard !updateRunning, !updateDialogOpen else { return }
        Core.run("update-check", ["manual": manual, "appPath": Bundle.main.bundlePath]) { [weak self] answer in
            guard let self = self else { return }
            guard Core.ok(answer) else {
                if manual { self.showAlert(L.t("error"), Core.message(answer)) }
                return
            }
            guard answer["available"] as? Bool == true, let version = answer["version"] as? String else {
                if manual { self.showAlert(L.t("updateTitle"), Core.message(answer)) }
                return
            }
            guard manual || answer["ask"] as? Bool == true else { return }
            self.offerUpdate(version: version, current: answer["current"] as? String ?? "", manual: manual)
        }
    }

    private func offerUpdate(version: String, current: String, manual: Bool) {
        if requestRunning {
            // Never interrupt a running request: ask again in 5 minutes.
            if manual { NotificationHint.show(L.t("updateBusy")) }
            DispatchQueue.main.asyncAfter(deadline: .now() + 300) { [weak self] in self?.checkForUpdate(manual: false) }
            return
        }
        updateDialogOpen = true
        let alert = NSAlert()
        alert.messageText = L.t("updateTitle")
        alert.informativeText = String(format: L.t("updateText"), version, current)
        alert.addButton(withTitle: L.t("updateNow"))
        alert.addButton(withTitle: L.t("later"))
        NSApp.activate(ignoringOtherApps: true)
        let choice = alert.runModal()
        updateDialogOpen = false
        if choice == .alertFirstButtonReturn {
            installUpdate(version)
        } else {
            Core.run("update-later", ["version": version]) { _ in }
        }
    }

    private func installUpdate(_ version: String) {
        guard !updateRunning else { return }
        updateRunning = true
        setBusy(true, text: L.t("updateDownloading"))
        Core.run("update-install", ["version": version, "appPath": Bundle.main.bundlePath]) { [weak self] answer in
            guard let self = self else { return }
            self.setBusy(false)
            guard Core.ok(answer) else {
                self.updateRunning = false
                self.showAlert(L.t("error"), Core.message(answer))
                return
            }
            self.applyWhenIdle(version, waited: 0)
        }
    }

    /// A Service or a question may have started during the download: wait until it is done (max 10 min).
    private func applyWhenIdle(_ version: String, waited: Int) {
        if requestRunning {
            if waited >= 600 {
                updateRunning = false
                NotificationHint.show(L.t("updateBusy"))
                return
            }
            DispatchQueue.main.asyncAfter(deadline: .now() + 2) { [weak self] in self?.applyWhenIdle(version, waited: waited + 2) }
            return
        }
        Core.run("update-apply", ["version": version, "appPath": Bundle.main.bundlePath,
                                  "pid": Int(ProcessInfo.processInfo.processIdentifier)]) { [weak self] answer in
            guard let self = self else { return }
            guard Core.ok(answer) else {
                self.updateRunning = false
                self.showAlert(L.t("error"), Core.message(answer))
                return
            }
            // The swap script waits until this app has quit, puts the new version in place and starts it.
            NSApp.terminate(nil)
        }
    }

    @objc private func toggleLogin() {        let enabled = !(status["startAtLogin"] as? Bool ?? true)
        Core.run("autostart", ["enabled": enabled, "appPath": Bundle.main.bundlePath]) { [weak self] _ in self?.refreshStatus() }
    }

    @objc private func allowAccessibility() {
        showAlert("Ask Inky", L.t("accessText"))
        Selection.askForPermission()
        if let url = URL(string: "x-apple.systempreferences:com.apple.preference.security?Privacy_Accessibility") { NSWorkspace.shared.open(url) }
    }

    @objc private func openScreenPrivacy() {
        if let url = URL(string: "x-apple.systempreferences:com.apple.preference.security?Privacy_ScreenCapture") {
            NSWorkspace.shared.open(url)
        }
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
