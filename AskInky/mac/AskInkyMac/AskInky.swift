// Ask Inky for macOS 2.2.35 - native shell (Swift, AppKit). Copyright (c) LawDigital AG, Switzerland.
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
        // W911 (2.2.11): dictation from the Inky Prompter phone
        "dictation": ["Diktat vom Telefon empfangen", "Receive dictation from the phone", "Recevoir la dictée du téléphone", "Ricevere la dettatura dal telefono"],
        // 2.2.16 W974 (DARO UID 2369, BUG-16420): "ready" says plainly that the connection stands (green dot).
        "dictationReady": ["Verbunden – wartet auf das Telefon", "Connected – waiting for the phone", "Connecté – attend le téléphone", "Connesso – in attesa del telefono"],
        "dictationConnecting": ["Diktat: verbindet mit dem Helper …", "Dictation: connecting to the Helper …", "Dictée : connexion au Helper …", "Dettatura: connessione al Helper …"],
        "dictationActive": ["Diktat aktiv: tippt beim Cursor", "Dictation active: typing at the cursor", "Dictée active : saisie au curseur", "Dettatura in corso: scrive al cursore"],
        "dictationHelperOff": ["Diktat ist im Helper ausgeschaltet", "Dictation is switched off in the Helper", "La dictée est désactivée dans le Helper", "La dettatura è disattivata nel Helper"],
        "dictationSignIn": ["Diktat wartet: Ask Inky ist nicht angemeldet", "Dictation waiting: Ask Inky is not signed in", "Dictée en attente : Ask Inky n’est pas connectée", "Dettatura in attesa: Ask Inky non ha effettuato l’accesso"],
        // 2.2.14 W945 (DARO UID 2309, BUG-14682): next steps in the dictation panel when not signed in.
        "dictationSignInButton": ["Anmelden", "Sign in", "Se connecter", "Accedi"],
        "dictationSignInTip": ["Öffnet die Anmeldung von Ask Inky.", "Opens the Ask Inky sign-in.", "Ouvre la connexion d’Ask Inky.", "Apre l’accesso di Ask Inky."],
        "dictationGetLink": ["Neuen Link holen", "Get a new link", "Obtenir un nouveau lien", "Ottieni un nuovo link"],
        "dictationGetLinkTip": ["Öffnet die Ask-Inky-Seite Ihres Red-Ink-Servers im Browser. Dort erhalten Sie einen neuen Anmelde-Link.", "Opens the Ask Inky page of your Red Ink server in the browser. There you get a new sign-in link.", "Ouvre la page Ask Inky de votre serveur Red Ink dans le navigateur. Vous y obtenez un nouveau lien de connexion.", "Apre nel browser la pagina Ask Inky del suo server Red Ink. Lì riceve un nuovo link di accesso."],
        "dictationOffline": ["Diktat: Helper nicht erreichbar, versuche erneut", "Dictation: Helper not reachable, trying again", "Dictée : Helper injoignable, nouvel essai", "Dettatura: Helper non raggiungibile, nuovo tentativo"],
        // 2.2.15 W951 (P43-P010, BUG-16042): hint after the rest of a dictated sentence was not typed (window/field change).
        "dictationRestDropped": ["Anderes Fenster oder Feld: Der Rest des Satzes wurde nicht getippt.", "Other window or field: the rest of the sentence was not typed.", "Autre fenêtre ou champ : la fin de la phrase n’a pas été saisie.", "Altra finestra o campo: il resto della frase non è stato digitato."],
        // 2.2.22 W1056 (P44-P040): confirmed text or a step was given up.
        "dictationRestLost": ["Ein Teil des Diktats wurde nicht getippt. Bitte diesen Teil wiederholen.", "Part of the dictation was not typed. Please repeat that part.", "Une partie de la dictée n’a pas été saisie. Veuillez répéter cette partie.", "Una parte del dettato non è stata digitata. Ripeta questa parte."],
        "dictationAccess": ["Diktat: bitte Ask Inky unter Bedienungshilfen erlauben", "Dictation: please allow Ask Inky under Accessibility", "Dictée : autorisez Ask Inky dans Accessibilité", "Dettatura: consentire Ask Inky in Accessibilità"],
        "dictationOff": ["Aus", "Off", "Désactiver", "Spegni"],
        // 2.2.13 W925 (DARO UID 2258, BUG-14482): the Enter switch says what a spoken "Enter" does; the panel line is a switch.
        "dictationEnter": ["Diktat: «Enter» / «neue Zeile» drückt die Eingabetaste", "Dictation: “Enter” / “new line” presses the Return key", "Dictée : « Entrée » / « nouvelle ligne » appuie sur la touche Entrée", "Dettatura: «Invio» / «nuova riga» preme il tasto Invio"],
        "dictationEnterOn": ["«Enter» = neue Zeile", "“Enter” = new line", "« Entrée » = nouvelle ligne", "«Invio» = nuova riga"],
        "dictationEnterOff": ["«Enter» = neue Zeile, wo sicher (sonst Leerzeichen)", "“Enter” = new line where safe (else a space)", "« Entrée » = nouvelle ligne si sûr (sinon espace)", "«Invio» = nuova riga dove sicuro (altrimenti spazio)"],
        "dictationEnterTip": ["Mit Häkchen: Sagen Sie «Enter» oder «neue Zeile», drückt Ask Inky die Eingabetaste (in einem Chat kann das die Nachricht senden). Ohne Häkchen: In Word, Pages, Mail, TextEdit und anderen mehrzeiligen Textfeldern macht Ask Inky eine neue Zeile, ohne zu senden; in Excel einen Zeilenumbruch in der Zelle. In Terminals, einzeiligen Feldern (Suche, Adresszeile) und unbekannten Feldern tippt Ask Inky ein Leerzeichen.", "Ticked: when you say “Enter” or “new line”, Ask Inky presses the Enter key (in a chat this may send the message). Not ticked: in Word, Pages, Mail, TextEdit and other multi-line text fields Ask Inky starts a new line without sending; in Excel a line break inside the cell. In terminals, single-line fields (search, address bar) and unknown fields Ask Inky types a space.", "Coché : si vous dites « Entrée » ou « nouvelle ligne », Ask Inky appuie sur la touche Entrée (dans un chat, cela peut envoyer le message). Non coché : dans Word, Pages, Mail, TextEdit et les autres champs de texte multiligne, Ask Inky crée une nouvelle ligne sans envoyer ; dans Excel, un saut de ligne dans la cellule. Dans les terminaux, les champs d’une seule ligne (recherche, barre d’adresse) et les champs inconnus, Ask Inky tape une espace.", "Con la spunta: se dice «Invio» o «nuova riga», Ask Inky preme il tasto Invio (in una chat può inviare il messaggio). Senza spunta: in Word, Pages, Mail, TextEdit e altri campi di testo su più righe Ask Inky va a capo senza inviare; in Excel va a capo nella cella. Nei terminali, nei campi a una riga (ricerca, barra degli indirizzi) e nei campi sconosciuti Ask Inky digita uno spazio."],
        "notSignedIn": ["Nicht angemeldet", "Not signed in", "Non connecté", "Non connesso"],
        "signedInAt": ["Angemeldet bei %@", "Signed in at %@", "Connecté à %@", "Connesso a %@"],
        "pending": ["%d Freigabe(n) warten auf Ihre Zustimmung", "%d share(s) waiting for your approval", "%d partage(s) en attente", "%d condivisione/i in attesa"],
        "selection": ["Markierter Text (optional)", "Selected text (optional)", "Texte sélectionné (facultatif)", "Testo selezionato (facoltativo)"],
        "question": ["Ihre Frage oder Anweisung (Eingabetaste sendet, Wahltaste+Eingabe = neue Zeile)", "Your question or instruction (Return sends, Option+Return = new line)", "Votre question (Entrée envoie, Option+Entrée = nouvelle ligne)", "La Sua domanda (Invio invia, Opzione+Invio = nuova riga)"],
        "answer": ["Antwort", "Answer", "Réponse", "Risposta"],
        "send": ["Senden", "Send", "Envoyer", "Invia"],
        "cancel": ["Abbrechen", "Cancel", "Annuler", "Annulla"],
        "cancelled": ["Abgebrochen.", "Cancelled.", "Annulé.", "Annullato."],
        "copy": ["Kopieren", "Copy", "Copier", "Copia"],
        "replace": ["Ersetzen", "Replace", "Remplacer", "Sostituisci"],
        "new": ["Neu", "New", "Nouveau", "Nuovo"],
        "file": ["Datei …", "File …", "Fichier …", "File …"],
        "web": ["Websuche", "Web search", "Recherche web", "Ricerca web"],
        "modelDefault": ["Standardmodell", "Default model", "Modèle par défaut", "Modello predefinito"],
        "thinkingDefault": ["Denkstufe: Standard", "Thinking: default", "Réflexion : standard", "Ragionamento: standard"],
        "thinking": ["Denkstufe: %@", "Thinking: %@", "Réflexion : %@", "Ragionamento: %@"],
        "serviceWorking": ["Inky bearbeitet den Text …", "Inky is processing the text …", "Inky traite le texte …", "Inky sta elaborando il testo …"],
        "interrupted": ["Die Verbindung ist unterbrochen. Ask Inky wartet weiter auf die Antwort …", "The connection is interrupted. Ask Inky is still waiting for the answer …", "La connexion est interrompue. Ask Inky attend toujours la réponse …", "La connessione è interrotta. Ask Inky aspetta ancora la risposta …"],
        "working": ["Inky arbeitet … %d s", "Inky is working … %d s", "Inky travaille … %d s", "Inky sta lavorando … %d s"],
        "copied": ["In die Zwischenablage kopiert.", "Copied to the clipboard.", "Copié dans le presse-papiers.", "Copiato negli appunti."],
        "pasteHint": ["In die Zwischenablage kopiert. Im Programm mit Cmd+V einfügen. (Für direktes Ersetzen im Menü «Ersetzen direkt im Programm erlauben» wählen.)", "Copied. Paste with Cmd+V in the app. (For direct replacing choose «Allow replacing directly in the app» in the menu.)", "Copié. Collez avec Cmd+V. (Pour remplacer directement, choisissez « Autoriser le remplacement direct » dans le menu.)", "Copiato. Incollare con Cmd+V. (Per sostituire direttamente scegliere «Consenti sostituzione diretta» nel menu.)"],
        // 2.2.22 W1056 (P44-P001)
        "replaceCells": ["Nicht ersetzt: In einer Tabelle schreibt Ask Inky nur eine einzelne Zeile in eine einzelne markierte Zelle. Die Antwort liegt in der Zwischenablage: Doppelklicken Sie auf die gewünschte Zelle und fügen Sie sie dort ein.", "Not replaced: in a table, Ask Inky only writes a single line into a single selected cell. The answer is on the clipboard: double-click the cell you want and paste it there.", "Pas remplacé : dans un tableau, Ask Inky n’écrit qu’une seule ligne dans une seule cellule sélectionnée. La réponse se trouve dans le presse-papiers : double-cliquez sur la cellule voulue et collez-la.", "Non sostituito: in una tabella Ask Inky scrive solo una singola riga in una singola cella selezionata. La risposta si trova negli appunti: faccia doppio clic sulla cella desiderata e la inserisca lì."],
        // 2.2.24 (check round 8, E5): tooltip of the grey button
        "replaceNoText": ["«Ersetzen» geht nicht: Ask Inky konnte keinen markierten Text lesen.", "“Replace” is not possible: Ask Inky could not read any selected text.", "« Remplacer » n’est pas proposé : Ask Inky n’a pas pu lire de texte sélectionné.", "«Sostituisci» non è disponibile: Ask Inky non ha potuto leggere alcun testo selezionato."],
        "replacePlaceLost": ["«Ersetzen» geht nicht: Ask Inky kennt die markierte Stelle nicht mehr. Bitte kopieren Sie die Antwort.", "“Replace” is not possible: Ask Inky no longer knows the selected place. Please copy the answer.", "« Remplacer » n’est pas proposé : Ask Inky ne connaît plus l’endroit sélectionné. Veuillez copier la réponse.", "«Sostituisci» non è disponibile: Ask Inky non conosce più il punto selezionato. Copi la risposta."],
        "replaceVisited": ["Nicht ersetzt: Ask Inky kann nicht sicher erkennen, ob im anderen Programm noch dieselbe Stelle markiert ist. Die Antwort liegt in der Zwischenablage: Markieren Sie die richtige Stelle und drücken Sie Cmd+V.", "Not replaced: Ask Inky cannot tell for certain whether the same place is still selected in the other app. The answer is on the clipboard: select the right place and press Cmd+V.", "Pas remplacé : Ask Inky ne peut pas savoir avec certitude si le même endroit est toujours sélectionné dans l’autre application. La réponse se trouve dans le presse-papiers : sélectionnez le bon endroit et appuyez sur Cmd+V.", "Non sostituito: Ask Inky non può riconoscere con certezza se nell’altra app è ancora selezionato lo stesso punto. La risposta si trova negli appunti: selezioni il punto giusto e prema Cmd+V."],
        "replaceNotHere": ["«Ersetzen» geht nur, wenn das andere Programm Ask Inky die markierte Stelle nennt. Kopieren Sie die Antwort und fügen Sie sie selbst ein.", "“Replace” only works when the other app tells Ask Inky which place is selected. Copy the answer and paste it yourself.", "« Remplacer » ne fonctionne que si l’autre application indique à Ask Inky l’endroit sélectionné. Copiez la réponse et collez-la vous-même.", "«Sostituisci» funziona solo se l’altra app indica ad Ask Inky il punto selezionato. Copi la risposta e la incolli lei stesso."],
        "updateNotKept": ["Das Update wurde verschoben, weil Ihre Frage und die Antwort nicht gesichert werden konnten. Bitte kopieren Sie, was Sie noch brauchen, und versuchen Sie es erneut.", "The update was postponed because your question and the answer could not be kept. Please copy what you still need and try again.", "La mise à jour a été reportée, car votre question et la réponse n’ont pas pu être conservées. Veuillez copier ce dont vous avez encore besoin, puis réessayez.", "L’aggiornamento è stato rinviato perché la domanda e la risposta non hanno potuto essere conservate. Copi ciò di cui ha ancora bisogno e riprovi."],
        "replaceAsked": ["Das Programm fragt nach, bevor es die Antwort einfügt. Bitte antworten Sie dort. Die Antwort liegt in der Zwischenablage.", "The program asks a question before it inserts the answer. Please reply there. The answer is on the clipboard.", "Le programme pose une question avant d’insérer la réponse. Veuillez y répondre. La réponse se trouve dans le presse-papiers.", "Il programma pone una domanda prima di inserire la risposta. Risponda lì. La risposta si trova negli appunti."],
        "replaceUnproven": ["Nicht ersetzt: Es lässt sich nicht sicher feststellen, ob noch dieselbe Stelle markiert ist. Die Antwort liegt in der Zwischenablage, Sie können sie selbst einfügen.", "Not replaced: it cannot be established for certain that the same place is still selected. The answer is on the clipboard, you can paste it yourself.", "Pas remplacé : il n’est pas possible de vérifier avec certitude que le même endroit est toujours sélectionné. La réponse se trouve dans le presse-papiers, vous pouvez la coller vous-même.", "Non sostituito: non è possibile stabilire con certezza se è ancora selezionato lo stesso punto. La risposta si trova negli appunti, può incollarla lei stesso."],
        "replaceChanged": ["Nicht ersetzt: Das Feld oder die Markierung ist nicht mehr gleich wie vorher. Die Antwort liegt in der Zwischenablage, Sie können sie selbst einfügen.", "Not replaced: the field or the selection is no longer the same as before. The answer is on the clipboard, you can paste it yourself.", "Pas remplacé : le champ ou la sélection n’est plus le même qu’avant. La réponse se trouve dans le presse-papiers, vous pouvez la coller vous-même.", "Non sostituito: il campo o la selezione non è più uguale a prima. La risposta si trova negli appunti, può incollarla lei stesso."],
        "pasteUnverified": ["Ask Inky kann nicht feststellen, ob die Antwort im Programm angekommen ist. Bitte sehen Sie dort nach. Wenn sie dort steht, können Sie das mit Cmd+Z rückgängig machen. Die Antwort liegt auch in der Zwischenablage.", "Ask Inky cannot establish whether the answer arrived in the program. Please check there. If it is there, you can undo it with Cmd+Z. The answer is also on the clipboard.", "Ask Inky ne peut pas établir si la réponse est arrivée dans le programme. Veuillez vérifier. Si elle y figure, vous pouvez annuler avec Cmd+Z. La réponse se trouve aussi dans le presse-papiers.", "Ask Inky non può stabilire se la risposta è arrivata nel programma. Controlli lì. Se la risposta è presente, può annullare con Cmd+Z. La risposta si trova anche negli appunti."],
        "replaced": ["Ersetzt. Rückgängig mit Cmd+Z im Programm.", "Replaced. Undo with Cmd+Z in the app.", "Remplacé. Annuler avec Cmd+Z.", "Sostituito. Annullare con Cmd+Z."],
        "shortcutNoSelection": ["Die aktive App hat keinen markierten Text übergeben. Kopieren Sie den Text und fügen Sie ihn hier ein.", "The active app supplied no selection. Copy the text and paste it here.", "L’application active n’a fourni aucune sélection. Copiez le texte et collez-le ici.", "L’app attiva non ha fornito alcuna selezione. Copia il testo e incollalo qui."],
        "shortcutNeedsAccess": ["Für Ctrl+Option+K bitte im Ask-Inky-Menü „Textauswahl und Ersetzen erlauben …“ wählen. Alternativ Text mit ⌘V einsetzen.", "For Ctrl+Option+K, choose “Allow selection and replacement …” in the Ask Inky menu. Or paste with ⌘V.", "Pour Ctrl+Option+K, choisissez « Autoriser la sélection et le remplacement … » dans le menu Ask Inky. Ou collez avec ⌘V.", "Per Ctrl+Option+K scegli «Consenti selezione e sostituzione …» nel menu Ask Inky. Oppure incolla con ⌘V."],
        "noSelectionHint": ["Tipp: Markieren Sie Text und wählen Sie im Kontextmenü «Dienste» > «Ask Inky: Fragen …», dann ist er hier schon eingesetzt.", "Tip: select text and choose «Services» > «Ask Inky: Ask …» in the context menu; it then appears here.", "Astuce : sélectionnez du texte puis « Services » > « Ask Inky : Demander … ».", "Suggerimento: selezionare il testo e scegliere «Servizi» > «Ask Inky: Chiedi …»."],
        "servicesText": ["Markieren Sie Text in einem beliebigen Programm (Mail, Pages, Word, Safari-Formular …), klicken Sie mit der rechten Maustaste darauf und wählen Sie «Dienste» > «Ask Inky: Verbessern», «Korrigieren» oder «Übersetzen». Der markierte Text wird durch das Ergebnis ersetzt (rückgängig mit Cmd+Z). «Ask Inky: Fragen …» öffnet das Fragefenster mit dem markierten Text.\n\nTastenkürzel: Ctrl+Option+K öffnet das Fragefenster. Eigene Tastenkürzel für die Dienste legen Sie in Systemeinstellungen > Tastatur > Tastaturkurzbefehle > Dienste > Text fest.\n\nFehlen die Einträge, einmal ab- und wieder anmelden oder den Mac neu starten.", "Select text in any app, right-click it and choose «Services» > «Ask Inky: Improve», «Correct» or «Translate». The selection is replaced by the result (undo with Cmd+Z). «Ask Inky: Ask …» opens the question window with the selected text.\n\nShortcut: Ctrl+Option+K opens the question window. Own shortcuts for the Services: System Settings > Keyboard > Keyboard Shortcuts > Services > Text.\n\nIf the entries are missing, log out and in again or restart the Mac.", "Sélectionnez du texte, clic droit, « Services » > « Ask Inky : Améliorer », « Corriger » ou « Traduire ». La sélection est remplacée (annuler avec Cmd+Z).\n\nRaccourci : Ctrl+Option+K ouvre la fenêtre de question. Raccourcis propres : Réglages Système > Clavier > Raccourcis > Services > Texte.", "Selezionare il testo, clic destro, «Servizi» > «Ask Inky: Migliora», «Correggi» o «Traduci». La selezione viene sostituita (annullare con Cmd+Z).\n\nScorciatoia: Ctrl+Opzione+K apre la finestra delle domande. Scorciatoie proprie: Impostazioni di Sistema > Tastiera > Abbreviazioni > Servizi > Testo."],
        "accessText": ["Für «Ersetzen» im Fragefenster und für den markierten Text beim Tastenkürzel braucht Ask Inky die Erlaubnis «Bedienungshilfen». macOS öffnet jetzt die Einstellung: dort «Ask Inky» einschalten. Ohne diese Erlaubnis funktionieren die Dienste trotzdem, und «Ersetzen» legt die Antwort in die Zwischenablage.", "For «Replace» in the question window and for the selected text with the shortcut, Ask Inky needs the «Accessibility» permission. macOS opens the setting now: switch on «Ask Inky» there. Without it the Services still work and «Replace» puts the answer on the clipboard.", "Pour « Remplacer » et pour le texte sélectionné avec le raccourci, Ask Inky a besoin de l'autorisation « Accessibilité ». Activez « Ask Inky » dans le réglage qui s'ouvre.", "Per «Sostituisci» e per il testo selezionato con la scorciatoia, Ask Inky ha bisogno dell'autorizzazione «Accessibilità». Attivare «Ask Inky» nell'impostazione che si apre."],
        "updateCheck": ["Nach Updates suchen …", "Check for updates …", "Rechercher des mises à jour …", "Cerca aggiornamenti …"],
        "updateTitle": ["Neue Version verfügbar", "New version available", "Nouvelle version disponible", "Nuova versione disponibile"],
        "updateText": ["Ask Inky %@ ist verfügbar (installiert: %@).\n\nAsk Inky lädt die Version von redink.ai, prüft sie und startet danach neu. Die bisherige Version bleibt erhalten, bis die neue läuft.\n\nHinweis: Diese Version ist ohne Apple-Entwicklerzertifikat signiert. macOS kann danach die Erlaubnis für Bedienungshilfen und Bildschirmaufnahme noch einmal verlangen; Ask Inky führt Sie dann durch die Einstellungen.", "Ask Inky %@ is available (installed: %@).\n\nAsk Inky downloads it from redink.ai, checks it and restarts. The current version is kept until the new one runs.\n\nNote: this version is signed without an Apple developer certificate. macOS may ask once more for Accessibility and Screen Recording afterwards; Ask Inky then guides you through the settings.", "Ask Inky %@ est disponible (installée : %@).\n\nAsk Inky la télécharge depuis redink.ai, la vérifie puis redémarre. La version actuelle est conservée jusqu'à ce que la nouvelle fonctionne.\n\nRemarque : cette version est signée sans certificat de développeur Apple. macOS peut redemander ensuite les autorisations Accessibilité et Enregistrement de l'écran ; Ask Inky vous guide alors dans les réglages.", "Ask Inky %@ è disponibile (installata: %@).\n\nAsk Inky la scarica da redink.ai, la verifica e si riavvia. La versione attuale resta finché la nuova funziona.\n\nNota: questa versione è firmata senza certificato sviluppatore Apple. In seguito macOS può chiedere di nuovo i permessi Accessibilità e Registrazione schermo; Ask Inky la guida nelle impostazioni."],
        "updateReady": ["Ask Inky %@ steht bereit. Klicken Sie hier oder später im Ask-Inky-Menü.", "Ask Inky %@ is ready. Click here, or later in the Ask Inky menu.", "Ask Inky %@ est prête. Cliquez ici ou plus tard dans le menu Ask Inky.", "Ask Inky %@ è pronta. Faccia clic qui o più tardi nel menu di Ask Inky."],
        "updateReadyMenu": ["Ask Inky %@ steht im Ask-Inky-Menü bereit.", "Ask Inky %@ is ready in the Ask Inky menu.", "Ask Inky %@ est prête dans le menu Ask Inky.", "Ask Inky %@ è pronta nel menu di Ask Inky."],
        "updateMenu": ["Auf Version %@ aktualisieren …", "Update to version %@ …", "Mettre à jour vers la version %@ …", "Aggiorna alla versione %@ …"],
        "updateNow": ["Jetzt aktualisieren", "Update now", "Mettre à jour", "Aggiorna ora"],
        "updateDownloading": ["Neue Version wird geladen …", "Downloading the new version …", "Téléchargement de la nouvelle version …", "Download della nuova versione …"],
        "updateBusy": ["Ask Inky aktualisiert sich, sobald keine Anfrage mehr läuft.", "Ask Inky updates as soon as no request is running.", "Ask Inky se mettra à jour dès qu'aucune demande n'est en cours.", "Ask Inky si aggiornerà appena nessuna richiesta è in corso."],
        "updateDone": ["Ask Inky wurde auf Version %@ aktualisiert.", "Ask Inky was updated to version %@.", "Ask Inky a été mise à jour vers la version %@.", "Ask Inky è stata aggiornata alla versione %@."],
        "updateRolledBack": ["Das Update auf Version %@ hat nicht geklappt. Ask Inky läuft weiter mit Version %@. Ask Inky versucht es später wieder; Sie können auch im Menü «Nach Updates suchen …» wählen.", "The update to version %@ did not work. Ask Inky keeps running with version %@ and tries again later; you can also choose «Check for updates …» in the menu.", "La mise à jour vers la version %@ a échoué. Ask Inky continue avec la version %@ et réessaiera plus tard ; vous pouvez aussi choisir « Rechercher des mises à jour … » dans le menu.", "L'aggiornamento alla versione %@ non è riuscito. Ask Inky continua con la versione %@ e riproverà più tardi; può anche scegliere «Cerca aggiornamenti …» nel menu."],        "coreMissing": ["Ask Inky ist unvollständig installiert (askinky-core fehlt). Bitte neu bauen.", "Ask Inky is installed incompletely (askinky-core missing). Please build it again.", "Ask Inky est incomplète (askinky-core manque).", "Ask Inky è incompleta (manca askinky-core)."],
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
    /// 2.2.34 (BUG-19412): after a stop in the first moment the core may live on for half a minute, until it knows the number of the
    /// run. It says "stopped" before that, and the window goes on at once.
    private final class Once { var done = false }

    /// 2.2.34: questions and text services that still wait for their answer (main thread only).
    private static var waiting: [Process] = []

    /// 2.2.34: Ask Inky ends. Each core lives on by itself until its run is cancelled on the Helper.
    static func stopWaiting() {
        for process in waiting where process.isRunning { process.terminate() }
    }

    @discardableResult
    static func run(_ command: String, _ input: [String: Any]? = nil, notice: ((String) -> Void)? = nil, completion: @escaping ([String: Any]) -> Void) -> Process {
        let process = Process()
        let once = Once()
        let deliver: ([String: Any]) -> Void = { answer in          // on the main thread only
            if once.done { return }
            once.done = true
            waiting.removeAll { $0 === process }
            completion(answer)
        }
        if command == "ask" || command == "transform" { waiting.append(process) }
        process.executableURL = executableURL
        process.arguments = [command]
        var environment = ProcessInfo.processInfo.environment
        environment["ASKINKY_LANG"] = L.lang
        process.environment = environment
        let inPipe = Pipe()
        let outPipe = Pipe()
        process.standardInput = inPipe
        process.standardOutput = outPipe
        if let notice = notice {
            // 2.2.33: what happens while the core waits, one line "askinky:<state>" per change; called on the main thread.
            let states = Pipe()
            process.standardError = states
            states.fileHandleForReading.readabilityHandler = { handle in
                let data = handle.availableData
                if data.isEmpty {
                    handle.readabilityHandler = nil
                    return
                }
                let lines = String(decoding: data, as: UTF8.self).components(separatedBy: "\n")
                if lines.contains("askinky:stopped") {
                    DispatchQueue.main.async { deliver(["ok": false, "code": "cancelled", "message": L.t("cancelled")]) }
                    return
                }
                guard let last = lines.last(where: { $0.hasPrefix("askinky:") }) else { return }
                let state = String(last.dropFirst(8))
                DispatchQueue.main.async { notice(state) }
            }
        } else {
            process.standardError = FileHandle.nullDevice
        }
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
            DispatchQueue.main.async { deliver(answer) }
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

// MARK: - The one decision about "Replace"

/// 2.2.24 (W1040 check round 8). The same rule as on Windows (ReplaceRule.vb):
///  1. "Replace" knows two targets and nothing else.
///     Text: the APP ITSELF names the field and a range in it that is not empty.
///     Cell: a cell of a table calculation has the focus.
///     A selected text that only the copy command knows has no target: the app then says "nothing selected" and always names
///     the same place, whatever the person selected. No selected text = no target.
///  2. Offered: the target is known. Without the Accessibility permission the button stays, because it then copies the answer
///     and names the menu entry for the permission.
///  3. Written: a second reading right before gives the same field, range and text. A cell takes one line and only when exactly
///     one cell was selected (rows can be hidden and a selection can have several parts, which nobody tells).
///  4. In every other case nothing is written, the answer is on the clipboard and the person is told why.
///  Nothing beside the selected text: the reading looks the same for every place in an editor that keeps a hidden copy for the
///  clipboard. So it is written only when nobody can have selected another place since the first reading (SourceVisit).
///  2.2.35: the same when the field does not show the selected text itself (Selection.inDoubt): its range is then one of the hidden copy.
/// Selection.paste does the readings, the last one directly before the paste command.
enum ReplaceRule {
    enum Verdict { case write, changed, unproven, visited, cells }

    /// One reading, without the app's objects.
    struct Reading {
        var field: Bool                  // the app names the field
        var inCell: Bool
        var range: CFRange?
        var text: String                 // in a cell always from the copy command
        var alone = false                // 2.2.27: nothing beside the selected text
    }

    static func holdsOnly(_ selected: String, whole: String?) -> Bool {
        guard let whole = whole else { return false }
        return whole.trimmingCharacters(in: .whitespacesAndNewlines) == selected.trimmingCharacters(in: .whitespacesAndNewlines)
    }

    /// Not told what the field holds: a selection that starts at its beginning may be everything.
    static func standsAlone(_ selected: String, range: CFRange?, whole: String?) -> Bool {
        if whole == nil || selected.isEmpty { return range?.location == 0 }       // no text told: only the copy command knows it
        return holdsOnly(selected, whole: whole)
    }

    /// The sentence that says why the button cannot be used, "" = none. 2.2.28: none when the question was asked without selected
    /// text, because nobody expects "Replace" then. placeLost = the selected text is still in the window, its place is not known.
    static func missingText(_ reading: Reading?, placeLost: Bool = false) -> String {
        guard let reading = reading else { return placeLost ? "replacePlaceLost" : "" }
        if !reading.text.isEmpty { return "replaceNotHere" }
        guard let range = reading.range else { return "" }
        return range.length > 0 ? "replaceNoText" : ""             // the app says that something is selected, but gives no text
    }

    static func known(_ reading: Reading) -> Bool {
        guard reading.field, !reading.text.isEmpty else { return false }
        if reading.inCell { return true }
        guard let range = reading.range else { return false }
        return range.length > 0
    }

    static func offers(_ reading: Reading?, trusted: Bool) -> Bool {
        guard let reading = reading else { return false }
        return !trusted || known(reading)
    }

    static func decide(before: Reading, now: Reading, sameField: Bool, visited: Bool, answer: String) -> Verdict {
        guard known(before) else { return .unproven }
        guard Selection.unifiedLines(before.text) == Selection.unifiedLines(now.text) else { return .changed }
        guard known(now) else { return .unproven }
        guard sameField, before.inCell == now.inCell, sameRange(before.range, now.range) else { return .changed }
        if !before.inCell && (before.alone || now.alone) && visited { return .visited }
        if before.inCell && !(isOneCell(before.text) && isOneLine(answer)) { return .cells }
        return .write
    }

    static func sameRange(_ a: CFRange?, _ b: CFRange?) -> Bool {
        guard let a = a, let b = b else { return a == nil && b == nil }
        return a.location == b.location && a.length == b.length
    }

    /// Text as a table calculation copies it: tab between cells, line break after each row, a cell with own line breaks in
    /// quotation marks (a doubled mark inside).
    static func isOneCell(_ copied: String) -> Bool {
        var cells = Selection.unifiedLines(copied)
        if cells.hasSuffix("\n") { cells.removeLast() }          // the end of the only row
        let inMarks = cells.hasPrefix("\"")
        var quoted = false
        for c in cells {
            if c == "\"" && inMarks { quoted.toggle() }
            if !quoted && (c == "\t" || c == "\n") { return false }
        }
        return true
    }

    static func isOneLine(_ answer: String) -> Bool {
        return !withoutLastBreaks(answer).contains { $0 == "\n" || $0 == "\t" }
    }

    static func breaksAtEnd(_ text: String) -> Int {
        return Selection.unifiedLines(text).reversed().prefix(while: { $0 == "\n" }).count
    }

    static func withoutLastBreaks(_ text: String) -> String {
        var out = Selection.unifiedLines(text)
        while out.hasSuffix("\n") { out.removeLast() }
        return out
    }

    /// The app tells that the selected text ends with line breaks: they are taken out of the selection before the paste,
    /// otherwise the next paragraph moves up in apps that drop the closing line break of a pasted text (Word).
    static func leavesBreaks(_ reading: Reading, told: Bool) -> Bool {
        return told && !reading.inCell && breaksAtEnd(reading.text) > 0
    }

    /// What is pasted after the verdict "write". leaves: the breaks stay in the document, so the answer has none. Otherwise breaks
    /// at the end of the selected text that are missing in the answer are added.
    static func textFor(_ reading: Reading, leaves: Bool, answer: String) -> String {
        if reading.inCell || leaves { return withoutLastBreaks(answer) }
        let missing = breaksAtEnd(reading.text) - breaksAtEnd(answer)
        return missing > 0 ? answer + String(repeating: "\n", count: missing) : answer
    }
}

/// 2.2.30: can the person have selected another place in the app since its text was read? The same proof as on Windows
/// (SourceWatch.vb), one chain from the reading to the paste command:
///  - While Ask Inky reads or writes, the app is in front because of us: nobody pressed a key or a mouse button. macOS tells at any time
///    how long ago the last press was, so a slow reading leaves no gap.
///  - In between: the app was not in front at all. Looks at the app in front show it; a gap in the looks is no proof, and a message of
///    macOS that did not come is none either.
struct FrontChain {
    static let longestGap: TimeInterval = 0.3
    let source: pid_t
    let own: pid_t
    var ourStep = true               // Ask Inky reads or writes
    var writing = false
    var stepBegan: TimeInterval
    var last: TimeInterval
    var broken = false
    var visited = false

    init(source: pid_t, own: pid_t, now: TimeInterval) {
        self.source = source
        self.own = own
        stepBegan = now
        last = now
    }

    /// One look, made between the times before and after. lastPress = when a key or mouse button was pressed last. front nil, or macOS
    /// contradicts itself about Ask Inky: that is no look, so the gap grows.
    mutating func see(_ front: pid_t?, ownActive: Bool, lastPress: TimeInterval, before: TimeInterval, after: TimeInterval) {
        if ourStep {
            if lastPress > stepBegan { visited = true }
            if !writing && ownActive && front == own {           // Ask Inky is in front: from now on the app must stay behind
                ourStep = false
                last = before
            }
            return
        }
        if after - last > FrontChain.longestGap { broken = true }
        guard let front = front, (front == own) == ownActive else { return }
        last = before
        if front == source { visited = true }
    }

    func proves(now: TimeInterval, lastPress: TimeInterval) -> Bool {
        if broken || visited { return false }
        if ourStep { return writing && lastPress <= stepBegan }          // still reading: Ask Inky was never in front
        return now - last <= FrontChain.longestGap
    }

    /// The click on "Replace": Ask Inky brings the app to the front itself.
    mutating func write(now: TimeInterval) {
        ourStep = true
        writing = true
        stepBegan = now
    }

    /// Nothing was written: as after the reading.
    mutating func goOn(now: TimeInterval) {
        ourStep = true
        writing = false
        stepBegan = now
    }
}

final class SourceVisit {
    private var chain: FrontChain
    private var token: NSObjectProtocol?
    private var activity: NSObjectProtocol?
    private var looking = false

    /// Right before the selected text and its place are read.
    init(pid: pid_t) {
        chain = FrontChain(source: pid, own: ProcessInfo.processInfo.processIdentifier, now: ProcessInfo.processInfo.systemUptime)
        // The message of macOS only adds visits.
        token = NSWorkspace.shared.notificationCenter.addObserver(forName: NSWorkspace.didActivateApplicationNotification, object: nil, queue: .main) { [weak self] note in
            guard let self = self, !self.chain.ourStep else { return }
            let app = note.userInfo?[NSWorkspace.applicationUserInfoKey] as? NSRunningApplication
            if app?.processIdentifier == pid { self.chain.visited = true }
        }
    }

    /// The question window was brought to the front. macOS must not slow the looks down while the person works in another app.
    func keepLooking() {
        guard !looking else { return }
        looking = true
        activity = ProcessInfo.processInfo.beginActivity(options: .userInitiatedAllowingIdleSystemSleep, reason: "Ask Inky keeps the place of the selected text")
        lookAgain()
    }

    /// Asked at the click. true = somebody can have selected another place, or it is not proven that nobody did. Otherwise the writing begins.
    var happenedBeforeWriting: Bool {
        if happened { return true }
        chain.write(now: ProcessInfo.processInfo.systemUptime)
        return false
    }

    /// The same, asked once more right before the paste command.
    var happened: Bool {
        look()
        return !chain.proves(now: ProcessInfo.processInfo.systemUptime, lastPress: SourceVisit.lastPress())
    }

    /// written: the paste command was sent, the proof is used up.
    func finish(written: Bool) {
        look()                                       // a press since the last look still counts
        if written { stop() } else { chain.goOn(now: ProcessInfo.processInfo.systemUptime) }
    }

    /// The question window was closed: no more looks.
    func stop() {
        chain.broken = true
        if let activity = activity { ProcessInfo.processInfo.endActivity(activity) }
        activity = nil
    }

    /// When a key or a mouse button was pressed last, in any app. macOS tells only the time, no key and no text; nothing listens to events.
    private static func lastPress() -> TimeInterval {
        let now = ProcessInfo.processInfo.systemUptime
        let key = CGEventSource.secondsSinceLastEventType(.combinedSessionState, eventType: .keyDown)
        let left = CGEventSource.secondsSinceLastEventType(.combinedSessionState, eventType: .leftMouseDown)
        let right = CGEventSource.secondsSinceLastEventType(.combinedSessionState, eventType: .rightMouseDown)
        let other = CGEventSource.secondsSinceLastEventType(.combinedSessionState, eventType: .otherMouseDown)
        return now - min(min(key, left), min(right, other))
    }

    private func look() {
        let before = ProcessInfo.processInfo.systemUptime
        let front = NSWorkspace.shared.frontmostApplication?.processIdentifier
        let ownActive = NSRunningApplication.current.isActive
        chain.see(front, ownActive: ownActive, lastPress: SourceVisit.lastPress(), before: before, after: ProcessInfo.processInfo.systemUptime)
    }

    private func lookAgain() {
        guard !chain.broken, !chain.visited else {
            stop()
            return
        }
        look()
        DispatchQueue.main.asyncAfter(deadline: .now() + 0.1) { [weak self] in self?.lookAgain() }
    }

    deinit {
        if let token = token { NSWorkspace.shared.notificationCenter.removeObserver(token) }
        if let activity = activity { ProcessInfo.processInfo.endActivity(activity) }
    }
}

// MARK: - Selection and pasting (Accessibility)

enum Selection {
    static var trusted: Bool { return AXIsProcessTrusted() }

    static func askForPermission() {
        let options = [kAXTrustedCheckOptionPrompt.takeUnretainedValue() as String: true] as CFDictionary
        _ = AXIsProcessTrustedWithOptions(options)
    }

    /// 2.2.22 W1056 (P44-P001): where the text of a question came from. "Replace" goes only into this field and only over
    /// this selection; before, only the app was compared and the answer could land in another field or document of it.
    struct Source {
        var app: NSRunningApplication
        var field: AXUIElement?          // focused element, nil = the app does not tell
        var window: AXUIElement?
        var text: String                 // selected text
        var range: CFRange? = nil        // its place in the field, nil = the app does not tell
        var inCell = false               // the field is a cell of a table calculation
        var alone = false                // see ReplaceRule.Reading
        var visit: SourceVisit?          // set right before the reading

        var reading: ReplaceRule.Reading { return ReplaceRule.Reading(field: field != nil, inCell: inCell, range: range, text: text, alone: alone) }
    }

    private static func value(_ element: AXUIElement, _ key: String) -> CFTypeRef? {
        var found: CFTypeRef?
        guard AXUIElementCopyAttributeValue(element, key as CFString, &found) == .success else { return nil }
        return found
    }

    private static func asElement(_ value: CFTypeRef?) -> AXUIElement? {
        guard let value = value, CFGetTypeID(value) == AXUIElementGetTypeID() else { return nil }
        // swiftlint:disable:next force_cast
        return (value as! AXUIElement)
    }

    /// Field, window and selection of the app now, as far as Accessibility is allowed and the app tells them.
    static func source(of app: NSRunningApplication) -> Source {
        var found = Source(app: app, field: nil, window: nil, text: "")
        guard trusted else { return found }
        let pid = app.processIdentifier
        let application = AXUIElementCreateApplication(pid)
        AXUIElementSetMessagingTimeout(application, 1.0)
        found.window = asElement(value(application, kAXFocusedWindowAttribute))
        found.field = asElement(value(application, kAXFocusedUIElementAttribute))
        if found.field == nil, let other = asElement(value(AXUIElementCreateSystemWide(), kAXFocusedUIElementAttribute)) {
            var owner: pid_t = 0
            if AXUIElementGetPid(other, &owner) == .success && owner == pid { found.field = other }
        }
        if let field = found.field {
            AXUIElementSetMessagingTimeout(field, 1.0)
            found.text = value(field, kAXSelectedTextAttribute) as? String ?? ""
            found.range = range(of: field)
            found.inCell = value(field, kAXRoleAttribute) as? String == "AXCell"
            if !found.inCell {
                found.alone = ReplaceRule.standsAlone(found.text, range: found.range, whole: value(field, kAXValueAttribute) as? String)
            }
        }
        return found
    }

    /// 2.2.24: takes the line breaks at the end out of the selection. True only when the app then shows exactly the rest.
    private static func leaveLastBreaks(_ source: Source) -> Bool {
        guard let field = source.field, let range = source.range else { return false }
        let rest = String(source.text.reversed().drop(while: { $0.isNewline }).reversed())
        let removed = source.text.utf16.count - rest.utf16.count
        guard !rest.isEmpty, removed > 0, removed < range.length else { return false }
        var shorter = CFRange(location: range.location, length: range.length - removed)
        guard let wanted = AXValueCreate(.cfRange, &shorter),
              AXUIElementSetAttributeValue(field, kAXSelectedTextRangeAttribute as CFString, wanted) == .success else { return false }
        // 2.2.25: a browser changes the selection a moment after the call has returned.
        for _ in 0..<20 {
            let now = value(field, kAXSelectedTextAttribute) as? String ?? ""
            let changed: CFRange? = Selection.range(of: field)
            if now == rest && ReplaceRule.sameRange(changed, shorter) { return true }
            usleep(30_000)
        }
        var old = range                                                 // as it was
        if let back = AXValueCreate(.cfRange, &old) {
            _ = AXUIElementSetAttributeValue(field, kAXSelectedTextRangeAttribute as CFString, back)
        }
        return false
    }

    private static func range(of field: AXUIElement) -> CFRange? {
        guard let raw = value(field, kAXSelectedTextRangeAttribute), CFGetTypeID(raw) == AXValueGetTypeID() else { return nil }
        var range = CFRange(location: 0, length: 0)
        // swiftlint:disable:next force_cast
        guard AXValueGetValue(raw as! AXValue, .cfRange, &range) else { return nil }
        return range
    }

    /// 2.2.35 (W1091): two identical places. The range alone decides later only when the field itself shows the selected text: at the place of
    /// the selection on the screen the field, or a part of it, must be the element. An editor that keeps a hidden input field with a copy
    /// of a few lines fails here. Its range is told, but it is the same for every identical line. Not told = in doubt.
    static func inDoubt(_ source: Source) -> Bool {
        var owner: pid_t = 0
        guard let field = source.field, let range = source.range, range.length > 0, AXUIElementGetPid(field, &owner) == .success else { return true }
        let application = AXUIElementCreateApplication(owner)          // only its own windows count, and no other app can hold this up
        AXUIElementSetMessagingTimeout(application, 1.0)
        for place in [range.location, range.location + range.length - 1] {
            var one = CFRange(location: place, length: 1)
            var told: CFTypeRef?
            guard let asked = AXValueCreate(.cfRange, &one),
                  AXUIElementCopyParameterizedAttributeValue(field, kAXBoundsForRangeParameterizedAttribute as CFString, asked, &told) == .success,
                  let raw = told, CFGetTypeID(raw) == AXValueGetTypeID() else { continue }
            var frame = CGRect.zero
            // swiftlint:disable:next force_cast
            guard AXValueGetValue(raw as! AXValue, .cgRect, &frame), frame.width > 0, frame.height > 0 else { continue }
            var there: AXUIElement?
            guard AXUIElementCopyElementAtPosition(application, Float(frame.midX), Float(frame.midY), &there) == .success else { continue }
            for _ in 0..<40 {
                guard let element = there else { break }
                AXUIElementSetMessagingTimeout(element, 1.0)
                if CFEqual(element, field) { return false }
                there = asElement(value(element, kAXParentAttribute))
            }
        }
        return true
    }

    /// The field in front as the origin of a text that came from another app (Services, drop on the menu-bar icon). nil when
    /// Ask Inky itself is in front or when the selection there is another text: the text then comes from somewhere else.
    static func sourceInFront(of text: String) -> Source? {
        guard let front = NSWorkspace.shared.frontmostApplication,
              front.processIdentifier != ProcessInfo.processInfo.processIdentifier else { return nil }
        let visit = SourceVisit(pid: front.processIdentifier)
        var found = source(of: front)
        found.visit = visit
        if found.text.isEmpty || found.inCell { found.text = text }          // a cell: the given text is the copied one
        if !found.inCell && !found.alone { found.alone = inDoubt(found) }
        return unifiedLines(found.text) == unifiedLines(text) ? found : nil
    }

    static func same(_ a: AXUIElement?, _ b: AXUIElement?) -> Bool {
        guard let a = a, let b = b else { return false }
        return CFEqual(a, b)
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

    enum PasteResult { case replaced, unverified, asked, copiedOnly, changed, unproven, visited, cells }

    /// Upper bounds for the after-paste check (characters, UTF-16), so a huge field never blocks the UI.
    static let maxVerifiedPasteLength = 200_000
    static let maxVerifiedFieldLength = 2_000_000

    /// Line endings unified (CRLF, CR, U+2028/2029 -> LF) and trailing whitespace of the whole text removed.
    static func normalisedForCompare(_ s: String) -> String {
        var out = unifiedLines(s)
        while let last = out.last, last.isWhitespace { out.removeLast() }
        return out
    }
    static func unifiedLines(_ s: String) -> String {
        var out = s.replacingOccurrences(of: "\r\n", with: "\n")
        out = out.replacingOccurrences(of: "\r", with: "\n")
        out = out.replacingOccurrences(of: "\u{2028}", with: "\n")
        return out.replacingOccurrences(of: "\u{2029}", with: "\n")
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

    /// P30-093: pastes into exactly the app that was in front when the question was asked; 2.2.22 (P44-P001): and only into
    /// the same field over the same selection. The text is put on the clipboard with a full snapshot of every clipboard
    /// item and type; Cmd+V goes only to that process and only while it is in front. "replaced" is reported only when the
    /// app's focused field shows the answer afterwards; otherwise the result is "unverified" (pasted, please check),
    /// "changed" (field or selection differ) or "copiedOnly". In the last two nothing is sent and the answer stays on the
    /// clipboard for a conscious Cmd+V. The previous clipboard is restored only if nobody changed it meanwhile.
    @MainActor
    static func paste(_ text: String, into source: Source?) async -> PasteResult {
        let board = NSPasteboard.general
        func keep(_ result: PasteResult) -> PasteResult {
            board.clearContents()
            board.setString(text, forType: .string)
            return result
        }
        guard trusted, let source = source, !source.app.isTerminated else { return keep(.copiedOnly) }
        let app = source.app
        let pid = app.processIdentifier
        // Asked before our own step brings the app to the front. Not known = it was there.
        let visited = source.visit?.happenedBeforeWriting ?? true
        var commandSent = false
        defer { source.visit?.finish(written: commandSent) }
        if source.alone && !source.inCell && visited { return keep(.visited) }
        app.activate(options: [])
        var inFront = false
        for _ in 0..<80 {
            if NSWorkspace.shared.frontmostApplication?.processIdentifier == pid { inFront = true; break }
            try? await Task.sleep(nanoseconds: 25_000_000)
        }
        // A focus change to another app (or the user switching) must not receive the text.
        guard inFront else { return keep(.copiedOnly) }
        // The app needs a moment after it came to the front until it names its field again.
        var now = Selection.source(of: app)
        for _ in 0..<20 where (source.field != nil && now.field == nil) || (source.range != nil && now.range == nil) {
            try? await Task.sleep(nanoseconds: 50_000_000)
            now = Selection.source(of: app)
        }
        let told = !now.text.isEmpty && !now.inCell
        if !told { now.text = await copySelectedText(from: app) ?? "" }      // the same way the text was read before
        func verdict(_ current: Source) -> ReplaceRule.Verdict {
            return ReplaceRule.decide(before: source.reading, now: current.reading, sameField: same(source.field, current.field), visited: visited, answer: text)
        }
        switch verdict(now) {
        case .write: break
        case .changed: return keep(.changed)
        case .unproven: return keep(.unproven)
        case .visited: return keep(.visited)
        case .cells: return keep(.cells)
        }
        let leaves = ReplaceRule.leavesBreaks(now.reading, told: told)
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
        board.setString(ReplaceRule.textFor(now.reading, leaves: leaves, answer: text), forType: .string)
        let ownCount = board.changeCount
        let before = focusedText(pid: pid)
        // Right before the paste once more: still the same field (and selection, when the app tells it)?
        var last = Selection.source(of: app)
        if !told { last.text = now.text }
        switch verdict(last) {
        case .write: break
        case .changed: return .changed
        case .visited: return .visited
        case .unproven, .cells: return .unproven
        }
        if leaves && !leaveLastBreaks(last) { return .unproven }
        guard let down = CGEvent(keyboardEventSource: nil, virtualKey: CGKeyCode(kVK_ANSI_V), keyDown: true),
              let up = CGEvent(keyboardEventSource: nil, virtualKey: CGKeyCode(kVK_ANSI_V), keyDown: false) else { return .copiedOnly }
        down.flags = .maskCommand
        up.flags = .maskCommand
        guard NSWorkspace.shared.frontmostApplication?.processIdentifier == pid, board.changeCount == ownCount else { return .copiedOnly }
        if (source.alone || last.alone) && !source.inCell && (source.visit?.happened ?? true) { return .visited }
        commandSent = true
        down.postToPid(pid)
        up.postToPid(pid)
        var result = PasteResult.unverified
        // BUG-10096: "replaced" only when the whole inserted text is in the field (line endings normalised).
        // A matching beginning is not enough; very long texts are reported as unverified with the hint.
        let expected = normalisedForCompare(text)
        let canVerify = !expected.isEmpty && expected.utf16.count <= maxVerifiedPasteLength
        for _ in 0..<40 {
            try? await Task.sleep(nanoseconds: 25_000_000)
            // A cell keeps a value in its own form (45% as 0.45): the same cell with another content than before took it.
            if now.inCell, let old = before, !old.isEmpty, let cell = focusedText(pid: pid), !cell.isEmpty, cell != old,
               same(source.field, Selection.source(of: app).field) { result = .replaced; break }
            guard canVerify, let after = focusedText(pid: pid), after != before,
                  after.utf16.count <= maxVerifiedFieldLength else { continue }
            if normalisedForCompare(after).contains(expected) { result = .replaced; break }
        }
        // Give the target app time to read the clipboard, then restore it only if it is still our own content.
        try? await Task.sleep(nanoseconds: 700_000_000)
        // 2.2.24: only a proven paste gives the old clipboard back. An app that shows a question of its own ("not the same size") or
        // is slow reads the clipboard later.
        if let window = source.window, let front = Selection.source(of: app).window, !same(window, front) { return .asked }
        guard result == .replaced else { return result }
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
        // 2.2.22 W1056 (P44-P001): the field is read after this call returned; until then the calling app does not answer.
        Task { @MainActor in
            self.app?.showQuestionWindow(selection: text, from: Selection.sourceInFront(of: text))
        }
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
    private let reasonLabel = NSTextField(wrappingLabelWithString: "")      // 2.2.27: why "Replace" cannot be used

    private var models: [[String: Any]] = []
    private var running: Process?
    private var accountChanges = 0      // O3: an answer or a file that was asked for before an account change is dropped
    private var timer: Timer?
    private var started = Date()
    private var threadId = ""
    private var conversationId = ""
    private var keptRun: KeptRun?       // 2.2.33: accepted question without its answer
    private var interrupted = false
    private var askNumber = 0
    private var answerPlain = ""
    // 2.2.22 W1056 (P44-P001): an answer belongs to the field its question was asked from. A shortcut pressed meanwhile in
    // another field changes "source", not the place of the answer that is shown.
    private var source: Selection.Source?
    private var answerSource: Selection.Source?
    private var placeLost = false       // 2.2.28: the text in the window was selected in an app, "source" is not known any more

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

        reasonLabel.textColor = .secondaryLabelColor
        reasonLabel.font = NSFont.systemFont(ofSize: 11)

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
                                        actionsRow, reasonLabel])
        stack.orientation = .vertical
        stack.alignment = .leading
        stack.spacing = 6
        stack.detachesHiddenViews = false       // 2.2.28: a detached reasonLabel would lose its width and could widen the window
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

    func present(selection: String, from origin: Selection.Source?, selectionHint: String? = nil) {
        placeLost = origin == nil && selection.isEmpty && !selectionView.string.isEmpty && (placeLost || !(source?.text ?? "").isEmpty)
        source = origin
        if let origin = origin, !(origin.alone && !origin.inCell) { source?.visit = nil }          // the place itself decides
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
        DictationKeys.pauseTyping(2); NSApp.activate(ignoringOtherApps: true)
        window?.makeKeyAndOrderFront(nil)
        window?.makeFirstResponder(selection.isEmpty && selectionHint != nil ? selectionView : questionView)
        source?.visit?.keepLooking()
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
        let text = selectionView.string
        let choice = [currentModelKey(), thinking, webCheck.state == .on ? "web" : "", threadId, conversationId].joined(separator: "|")
        // BUG-19211: the same question was accepted before and its answer did not arrive: the core fetches it instead of asking twice.
        if let kept = keptRun, kept.fits(question: question, text: text, choice: choice) {
            input["runId"] = kept.runId
            input["runThreadId"] = kept.threadId
            input["runConversationId"] = kept.conversationId
        }
        keptRun = nil
        let asked = source
        let askedBy = accountChanges
        setRunning(true)
        askNumber += 1
        let number = askNumber
        running = Core.run("ask", input, notice: { [weak self] state in
            guard let self = self, self.running != nil, self.askNumber == number else { return }
            self.interrupted = state == "interrupted"
            self.tick()
        }) { [weak self] answer in
            guard let self = self else { return }
            self.setRunning(false)
            guard askedBy == self.accountChanges else {
                self.statusLabel.stringValue = ""
                return
            }
            if Core.ok(answer) {
                self.answerSource = asked
                self.answerPlain = answer["plain"] as? String ?? answer["text"] as? String ?? ""
                self.answerView.string = self.answerPlain
                self.threadId = answer["threadId"] as? String ?? self.threadId
                self.conversationId = answer["conversationId"] as? String ?? self.conversationId
                self.questionView.string = ""
                self.statusLabel.stringValue = ""
            } else {
                if let runId = answer["runId"] as? String {
                    self.keptRun = KeptRun(question: question, text: text, choice: choice, runId: runId,
                                           threadId: answer["runThreadId"] as? String ?? "", conversationId: answer["runConversationId"] as? String ?? "")
                }
                self.statusLabel.stringValue = Core.message(answer)
            }
            self.updateButtons()
            self.window?.makeFirstResponder(self.questionView)      // 2.2.22: the next question can be typed at once
        }
    }

    private func setRunning(_ value: Bool) {
        if value {
            started = Date()
            interrupted = false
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
        statusLabel.stringValue = interrupted ? L.t("interrupted") : String(format: L.t("working"), Int(Date().timeIntervalSince(started)))
    }

    private func updateButtons() {
        let hasAnswer = !answerPlain.isEmpty && running == nil
        copyButton.isEnabled = hasAnswer
        let offered = ReplaceRule.offers(answerSource?.reading, trusted: Selection.trusted)
        replaceButton.isEnabled = hasAnswer && offered
        let cause = hasAnswer && !offered ? ReplaceRule.missingText(answerSource?.reading, placeLost: placeLost) : ""       // E5: the grey button says why
        let reason = cause.isEmpty ? "" : L.t(cause)
        replaceButton.toolTip = reason.isEmpty ? nil : reason
        reasonLabel.stringValue = reason
        reasonLabel.isHidden = reason.isEmpty
    }

    @objc private func copyAnswer() {
        let board = NSPasteboard.general
        board.clearContents()
        board.setString(answerPlain, forType: .string)
        statusLabel.stringValue = L.t("copied")
    }

    @objc private func replaceSelection() {
        let text = answerPlain
        let target = answerSource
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
                NotificationHint.show(L.t("pasteUnverified"), actionNeeded: true)
            case .asked:
                window?.orderOut(nil)                       // the question of the app must be visible
                NotificationHint.show(L.t("replaceAsked"), actionNeeded: true)
            case .copiedOnly:
                statusLabel.stringValue = L.t("pasteHint")
                NotificationHint.show(L.t("pasteHint"), actionNeeded: true)          // this window may be behind the other app
            case .changed:
                statusLabel.stringValue = L.t("replaceChanged")
                NotificationHint.show(L.t("replaceChanged"), actionNeeded: true)
            case .unproven:
                statusLabel.stringValue = L.t("replaceUnproven")
                NotificationHint.show(L.t("replaceUnproven"), actionNeeded: true)
            case .visited:
                statusLabel.stringValue = L.t("replaceVisited")
                NotificationHint.show(L.t("replaceVisited"), actionNeeded: true)
            case .cells:
                statusLabel.stringValue = L.t("replaceCells")
                NotificationHint.show(L.t("replaceCells"), actionNeeded: true)
            }
        }
    }

    /// W1040 round 6, N1: signed out or another account; an answer that is still on its way is stopped.
    func forgetConversation() {
        accountChanges += 1
        if let process = running, process.isRunning { process.terminate() }
        newConversation()
    }

    @objc private func newConversation() {
        threadId = ""
        conversationId = ""
        keptRun = nil
        source = nil
        answerSource = nil
        placeLost = false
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
        let askedBy = accountChanges
        setRunning(true)
        running = Core.run("file-text", ["path": url.path]) { [weak self] answer in
            guard let self = self else { return }
            self.setRunning(false)
            guard askedBy == self.accountChanges else {
                self.statusLabel.stringValue = ""
                return
            }
            if Core.ok(answer), let text = answer["text"] as? String {
                let name = answer["name"] as? String ?? url.lastPathComponent
                if self.selectionView.string.isEmpty { self.source = nil }     // the text comes from a file, not from a field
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
        source?.visit?.stop()
        answerSource?.visit?.stop()
    }

    /// P18 W628: no in-app update while a question or a file is being processed.
    var isBusy: Bool { return running != nil }

    /// W1040 round 5, U1: question, answer and conversation go on after an update. The file is readable for this person only and
    /// lives for the few seconds between the two versions. false = could not be written, then there is no update.
    func keepForRestart() -> Bool {
        var content: [String: String] = ["selection": selectionView.string, "question": questionView.string, "answer": answerPlain,
                                         "threadId": threadId, "conversationId": conversationId,
                                         "open": window?.isVisible == true || window?.isMiniaturized == true ? "yes" : ""]
        if let kept = keptRun { for (key, value) in kept.stored { content[key] = value } }
        return KeptSession.save(content, to: KeptSession.url)
    }

    /// The field the text came from is not kept: "Replace" is then not offered, "Copy" is.
    func restore(_ content: [String: String]) {
        selectionView.string = content["selection"] ?? ""
        questionView.string = content["question"] ?? ""
        answerPlain = content["answer"] ?? ""
        answerView.string = answerPlain
        placeLost = !selectionView.string.isEmpty
        threadId = content["threadId"] ?? ""
        conversationId = content["conversationId"] ?? ""
        keptRun = KeptRun(stored: content)
        updateButtons()
        // 2.2.24 (N4): the window was open before the update -> it is open again, without taking the keyboard from another app.
        if content["open"] == "yes" {
            window?.center()
            window?.orderFrontRegardless()
            loadCapabilities(preserveStatus: true)
        }
    }
}

/// 2.2.33 (BUG-19211): a question the Helper has accepted and whose answer has not arrived yet. Sending the same question again
/// (same text, model, thinking level, web search and conversation) fetches this answer; everything else is a new question.
struct KeptRun {
    let question: String
    let text: String
    let choice: String
    let runId: String
    let threadId: String
    let conversationId: String

    init(question: String, text: String, choice: String, runId: String, threadId: String, conversationId: String) {
        self.question = question
        self.text = text
        self.choice = choice
        self.runId = runId
        self.threadId = threadId
        self.conversationId = conversationId
    }

    init?(stored: [String: String]) {
        guard let id = stored["runId"], !id.isEmpty else { return nil }
        self.init(question: stored["runQuestion"] ?? "", text: stored["runText"] ?? "", choice: stored["runChoice"] ?? "", runId: id,
                  threadId: stored["runThreadId"] ?? "", conversationId: stored["runConversationId"] ?? "")
    }

    var stored: [String: String] {
        return ["runId": runId, "runQuestion": question, "runText": text, "runChoice": choice, "runThreadId": threadId, "runConversationId": conversationId]
    }

    func fits(question: String, text: String, choice: String) -> Bool {
        return self.question == question && self.text == text && self.choice == choice
    }
}

enum KeptSession {
    static var url: URL {
        let base = FileManager.default.homeDirectoryForCurrentUser.appendingPathComponent("Library/Application Support/Red Ink/AskInky", isDirectory: true)
        return base.appendingPathComponent("session.json", isDirectory: false)
    }

    // Why no keychain: the kit is signed ad hoc, so every version has another signature and macOS would ask for the password
    // after each update. The device token is stored the same way (see Settings.cs). The file is 0600, in the person's own
    // Library, and lives from right before the swap to the next start.
    /// Written beside the old file and then put in its place: when it fails, the old one stays.
    static func save(_ content: [String: String], to file: URL) -> Bool {
        let useful = ["selection", "question", "answer"].contains { !(content[$0] ?? "").isEmpty }
        guard useful else {                                   // nothing to keep
            remove(file)
            return true
        }
        guard let data = try? JSONSerialization.data(withJSONObject: content, options: []) else { return false }
        let folder = file.deletingLastPathComponent()
        try? FileManager.default.createDirectory(at: folder, withIntermediateDirectories: true, attributes: nil)
        let part = folder.appendingPathComponent(file.lastPathComponent + ".part", isDirectory: false)
        remove(part)
        let written = FileManager.default.createFile(atPath: part.path, contents: data, attributes: [.posixPermissions: 0o600])
        if written && rename(part.path, file.path) == 0 { return true }
        remove(part)
        return false
    }

    /// The content, nil = none, damaged or older than one day. The file is gone afterwards.
    static func take(_ file: URL) -> [String: String]? {
        guard let data = try? Data(contentsOf: file) else { return nil }
        let attributes = try? FileManager.default.attributesOfItem(atPath: file.path)
        let written = attributes?[.modificationDate] as? Date ?? Date.distantPast
        remove(file)
        guard abs(Date().timeIntervalSince(written)) < 86400 else { return nil }
        return (try? JSONSerialization.jsonObject(with: data, options: [])) as? [String: String]
    }

    static func remove(_ file: URL) {
        try? FileManager.default.removeItem(at: file)
    }
}

@MainActor
enum NotificationHint {
    /// 2.2.18 W985 (DARO UID 2390): while the dictation runs, INFO hints go to the dictation panel line instead.
    /// A hint that needs an action of the person (actionNeeded, e.g. screen permission) always floats (W985 check S3-2).
    static var redirect: ((String) -> Bool)?

    /// A short hint without the notification permission: a small floating panel that disappears after 3 s.
    /// onClick (DARO UID 2550): the whole hint can be clicked; it then stays longer.
    static func show(_ text: String, actionNeeded: Bool = false, onClick: (() -> Void)? = nil) {
        if !actionNeeded, let redirect = redirect, redirect(text) { return }
        // 2.2.22: as high as the text needs (longer hints were cut after two lines) and shown longer.
        let field = NSTextField(wrappingLabelWithString: text)
        field.preferredMaxLayoutWidth = 336
        let height = max(38, field.fittingSize.height)
        let seconds: UInt64 = onClick != nil ? 15 : text.count > 90 ? 8 : 3
        let panel = NSPanel(contentRect: NSRect(x: 0, y: 0, width: 360, height: height + 16), styleMask: [.titled, .nonactivatingPanel], backing: .buffered, defer: false)
        panel.title = "Ask Inky"
        panel.level = .floating
        field.frame = NSRect(x: 12, y: 8, width: 336, height: height)
        panel.contentView?.addSubview(field)
        if let onClick = onClick {
            let area = HintClickView(frame: NSRect(x: 0, y: 0, width: 360, height: height + 16))
            area.setAccessibilityElement(true)
            area.setAccessibilityRole(.button)
            area.setAccessibilityLabel(text)
            area.clicked = { [weak panel] in
                panel?.orderOut(nil)
                onClick()
            }
            panel.contentView?.addSubview(area)       // on top of the text, nothing drawn
        }
        if let screen = NSScreen.main {
            let frame = screen.visibleFrame
            panel.setFrameOrigin(NSPoint(x: frame.maxX - 380, y: frame.maxY - 52 - height))
        }
        panel.orderFrontRegardless()
        Task { @MainActor in
            try? await Task.sleep(nanoseconds: seconds * 1_000_000_000)
            panel.orderOut(nil)
        }
    }
}

/// Takes the click on a hint, also while another app is in front.
final class HintClickView: NSView {
    var clicked: (() -> Void)?
    override func acceptsFirstMouse(for event: NSEvent?) -> Bool { return true }
    override func mouseDown(with event: NSEvent) { clicked?() }
    override func accessibilityPerformPress() -> Bool {
        clicked?()
        return true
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

// MARK: - W911 (2.2.11, DARO UID 2225/2226): dictation from the person's own Inky Prompter phone
//
// "Diktat vom Telefon empfangen" in the menu (off by default). While on, askinky-core --dictation keeps the Helper
// connection (the device token stays in the core) and sends one JSON line per event; this shell types the text with
// CGEvent keystrokes (keyboardSetUnicodeString) where the cursor is. macOS asks once for "Bedienungshilfen"
// (Accessibility) - without it no keystroke is sent. Rules as on Windows: text only as Unicode keystrokes, Return only
// for a dictated new line and only with the option on, Delete only for this typer's own not yet final characters in the same front app, a final
// segment is never touched again, no clipboard. The dictated text is never written anywhere.

// Round 2 (check docs\p18\W911\check.md): Return only with the option "Zeilenumbruch als Eingabetaste senden" (default
// off: a line break is a space, S2-1); control/format characters filtered here too (S3-1); Delete only while the same
// focused element has the focus and the person did not click since our last keystroke (S3-2); modifier, "Aus" and focus
// checked before every chunk (S3-3, S3-4); limit counted in code points like the Helper (S3-5).
struct DictationPlan {
    var seg: Int = -1
    var session: String = ""
    var backspaces: Int = 0
    var text: [UInt16] = []
    var enter: Bool = false
    var typed: [UInt16] = []
    var keep: Int = 0
    var nextTyped: [UInt16] = []
    var nextBase: Int = 0
    var nextWindow: String = ""
    var nextSeparator: [UInt16]? = nil
    var nextFinal: Bool = false
    var previousTyped: Bool = false
    var previousEndsSpace: Bool = false   // 2.2.13 W925 (BUG-14486): last typed character of the previous segment was a space/line break
    var dropped: Bool = false             // 2.2.15 W951 (P43-P010): the field changed mid-segment -> its rest is not typed
    var chords: [String] = []             // 2.2.17 W978 (ops-v1): fixed key chords after the deletes, before the text
}

struct DictationPostResult {
    var complete = false
    var backspacesDone = 0
    var chordsDone = 0                    // 2.2.22 (P44-P040)
    var unitsDone = 0
    var reason = ""
}

struct DictationTyper {
    static let maxCodePoints = 2000
    static let maxBackspaces = maxCodePoints + 1      // 2.2.22 (P44-P031): an own text of any allowed length + its space
    private var session = ""
    private var curSeg = 0
    private var curTyped: [UInt16] = []
    private var curBase = 0
    private var curWindow = ""
    private var curSeparator: [UInt16]? = nil
    private var curFinal = false
    private var curDropped = false        // 2.2.15 W951: rest of the current segment dropped after a field change
    private var anyTyped = false
    private var curEndsSpace = false

    mutating func reset() { self = DictationTyper() }

    /// Drops C0 (except line break), DEL, C1 and format characters (bidi controls, LRM/RLM, ZWSP, BOM, tags) except
    /// ZWJ/ZWNJ; tab = space; without Enter a run of line breaks becomes one space (none at the start or after a space).
    static func sanitize(_ raw: String, enter: Bool) -> [UInt16] {
        var out = String.UnicodeScalarView()
        for scalar in raw.replacingOccurrences(of: "\r\n", with: "\n").unicodeScalars {
            let v = scalar.value
            if v == 10 || v == 13 || v == 0x2028 || v == 0x2029 {
                if enter { out.append(Unicode.Scalar(UInt8(10))) }
                else if let last = out.last, !CharacterSet.whitespacesAndNewlines.contains(last) { out.append(Unicode.Scalar(UInt8(32))) }
                continue
            }
            if v == 9 { out.append(Unicode.Scalar(UInt8(32))); continue }
            if v < 0x20 || (v >= 0x7F && v <= 0x9F) { continue }
            if scalar.properties.generalCategory == .format && v != 0x200D && v != 0x200C { continue }
            out.append(scalar)
        }
        return Array(String(out).utf16)
    }

    static func separator(_ previousTyped: Bool, _ text: [UInt16]) -> [UInt16] {
        guard previousTyped, let first = text.first else { return [] }
        if let scalar = Unicode.Scalar(first), CharacterSet.whitespacesAndNewlines.contains(scalar) || ".,;:!?)".unicodeScalars.contains(scalar) {
            return []
        }
        return [32]
    }

    static func commonPrefix(_ a: [UInt16], _ b: [UInt16]) -> Int {
        var i = 0
        while i < min(a.count, b.count) && a[i] == b[i] { i += 1 }
        if i > 0 && i < a.count && UTF16.isLeadSurrogate(a[i - 1]) { i -= 1 }
        return i
    }

    /// 2.2.22 (P44-P031): more than 2000 characters? Unit = code points of the composed text, line breaks do not count.
    static func tooLong(_ composed: String) -> Bool {
        return composed.unicodeScalars.filter { ![10, 13, 0x2028, 0x2029].contains($0.value) }.count > maxCodePoints
    }

    static func codePoints(_ units: ArraySlice<UInt16>) -> Int {
        return units.filter { !UTF16.isTrailSurrogate($0) }.count
    }

    func plan(session tag: String, seg: Int, text raw: String, isFinal: Bool, window front: String, enter: Bool) -> DictationPlan {
        var p = DictationPlan()
        p.session = tag
        p.seg = seg
        p.enter = enter
        var typed = curTyped, base = curBase, window = curWindow, separator = curSeparator
        var closed = curFinal, current = curSeg, previousTyped = anyTyped, previousSpace = curEndsSpace
        var dropped = curDropped
        if tag != session {
            typed = []; base = 0; window = ""; separator = nil; closed = false; current = 0; previousTyped = false; previousSpace = false
            dropped = false
        }
        if seg < current || (seg == current && (closed || dropped)) { p.seg = -1; return p }
        if seg > current {
            previousTyped = previousTyped || !typed.isEmpty
            // 2.2.15 W951 round 2 (F4, BUG-16049): a new segment in another field than the previous one gets no separator space.
            if !window.isEmpty && !DictationKeys.sameField(window, front) { previousTyped = false }
            // 2.2.13 W925 (BUG-14486): after a dictated line break the next segment starts without a space
            if let last = typed.last { previousSpace = Unicode.Scalar(last).map { CharacterSet.whitespacesAndNewlines.contains($0) } ?? false }
            typed = []; base = 0; window = front; separator = nil; closed = false; dropped = false
        }
        let text = DictationTyper.sanitize(raw, enter: enter)
        if separator == nil && !text.isEmpty { separator = DictationTyper.separator(previousTyped && !previousSpace, text) }
        let desired = (separator ?? []) + text
        if window != front {
            // 2.2.15 W951 (P43-P010, DARO decision 1): another field has the focus while this segment already typed
            // text in the old one -> the rest of THIS segment is dropped (never typed into the new field); the next
            // segment starts where the cursor is then. Same field, only a click of the person -> nothing typed before
            // may be deleted, the rest follows (unchanged).
            if !typed.isEmpty && !DictationKeys.sameField(window, front) {
                p.dropped = true
                p.typed = typed
                p.keep = typed.count
                p.nextTyped = typed
                p.nextBase = typed.count
                p.nextWindow = window
                p.nextSeparator = separator
                p.nextFinal = isFinal
                p.previousTyped = previousTyped
                p.previousEndsSpace = previousSpace
                return p                      // backspaces 0, text empty: nothing is posted
            }
            base = typed.count; window = front
        }
        let prefix = DictationTyper.commonPrefix(typed, desired)
        var keep = max(prefix, base)
        if DictationTyper.codePoints(typed[keep...]) > DictationTyper.maxBackspaces { base = typed.count; keep = typed.count }
        // 2.2.15 W951 round 2 (F2, BUG-16047): the new text differs inside the protected part -> nothing is typed for this
        // update (before: the misaligned tail was appended, 'Hello word' -> 'Hello wordd').
        if keep > prefix { keep = typed.count }
        p.typed = typed
        p.keep = keep
        p.backspaces = DictationTyper.codePoints(typed[keep...])
        p.text = (keep <= prefix && keep < desired.count) ? Array(desired[keep...]) : []
        p.nextTyped = Array(typed[..<keep]) + p.text
        p.nextBase = min(base, p.nextTyped.count)
        p.nextWindow = window
        p.nextSeparator = separator
        p.nextFinal = isFinal
        p.previousTyped = previousTyped
        p.previousEndsSpace = previousSpace
        return p
    }

    mutating func commit(_ p: DictationPlan) {
        guard p.seg >= 0 else { return }
        session = p.session
        anyTyped = p.previousTyped
        curEndsSpace = p.previousEndsSpace
        curSeg = p.seg
        curTyped = p.nextTyped
        curBase = p.nextBase
        curWindow = p.nextWindow
        curSeparator = p.nextSeparator
        curFinal = p.nextFinal
        curDropped = p.dropped                // 2.2.15 W951: a dropped plan closes the rest of its segment
    }

    /// Only part of the plan reached the app: keep exactly what was typed and never delete it later.
    /// 2.2.15 W951: dropRest = the field changed -> the rest of this segment is closed (later updates are skipped).
    /// 2.2.15 W951 round 2 (F3, BUG-16048): protectAll only after a click of the person ('input') or a field change; after a
    /// stop without it (modifier, Ask Inky in front) the old protection stays, so the retry finishes a correction exactly.
    mutating func commitPartial(_ p: DictationPlan, backspacesDone: Int, unitsDone: Int, dropRest: Bool = false, protectAll: Bool = true) {
        guard p.seg >= 0, dropRest || backspacesDone > 0 || unitsDone > 0 else { return }
        var now: [UInt16]
        if backspacesDone < p.backspaces {
            now = p.typed
            var left = backspacesDone
            while left > 0 && !now.isEmpty {
                let last = now.removeLast()
                if UTF16.isTrailSurrogate(last), let prev = now.last, UTF16.isLeadSurrogate(prev) { now.removeLast() }
                left -= 1
            }
        } else {
            now = Array(p.typed[..<p.keep]) + Array(p.text.prefix(unitsDone))
        }
        session = p.session
        anyTyped = p.previousTyped
        curEndsSpace = p.previousEndsSpace
        curSeg = p.seg
        curTyped = now
        curBase = (protectAll || dropRest) ? now.count : min(p.nextBase, now.count)
        curWindow = p.nextWindow
        curSeparator = p.nextSeparator
        curFinal = false
        curDropped = dropRest
    }

    /// 2.2.17 W978: an older or already final segment of this dictation (never executed twice).
    func isClosed(session tag: String, seg: Int) -> Bool {
        guard tag == session else { return false }
        return seg < curSeg || (seg == curSeg && (curFinal || curDropped))
    }

    /// 2.2.17 W978: does a text step need a separator space in front of it (same rule as a new segment in plan())?
    func previousNeedsSpace(session tag: String, window front: String) -> Bool {
        guard tag == session else { return false }
        if !curWindow.isEmpty && !DictationKeys.sameField(curWindow, front) { return false }
        if let last = curTyped.last { return !DictationOps.isWhite(last) }
        return anyTyped && !curEndsSpace
    }

    /// 2.2.17 W978: a step segment was executed outside plan(); record it as the current, final segment. tail = our text
    /// in this field now (empty = unknown, e.g. the cursor stayed inside the text).
    mutating func commitExternal(session tag: String, seg: Int, tail: [UInt16], window front: String) {
        if tag != session { anyTyped = false; curEndsSpace = false }
        session = tag
        if seg > curSeg { curSeg = seg }
        anyTyped = !tail.isEmpty
        curEndsSpace = tail.last.map { DictationOps.isWhite($0) } ?? false
        curTyped = tail.last.map { [$0] } ?? []
        curBase = curTyped.count
        curWindow = front
        curSeparator = []
        curFinal = true
        curDropped = false
    }
    /// 2.2.15 W951: the waiting rest of a segment was not typed because another field has the focus now: later
    /// updates of that segment are skipped too (only when it is the current segment of this typer).
    mutating func markDropped(session tag: String, seg: Int) {
        if tag == session && seg == curSeg { curDropped = true }
    }
}

enum DictationKeys {
    /// Command, Control or Option held by the person: typing now would turn into a shortcut.
    static func modifierHeld() -> Bool {
        let flags = CGEventSource.flagsState(.combinedSessionState)
        return flags.contains(.maskCommand) || flags.contains(.maskControl) || flags.contains(.maskAlternate)
    }

    // 2.2.12 (W911 check-2116 S3-1, parity with Windows 2.1.16): Ask Inky never types into its own windows (e.g. the
    // set-up question). Ask Inky in front, or about to come to the front (pauseTyping before NSApp.activate) = pause,
    // like a held modifier.
    private static let holdLock = NSLock()
    private static var holdUntil = Date.distantPast

    static func pauseTyping(_ seconds: TimeInterval) {
        holdLock.lock()
        holdUntil = Date().addingTimeInterval(seconds)
        holdLock.unlock()
    }

    static func typingHeld() -> Bool {
        holdLock.lock()
        defer { holdLock.unlock() }
        return Date() < holdUntil
    }

    static func ownAppInFront() -> Bool {
        return NSWorkspace.shared.frontmostApplication?.processIdentifier == ProcessInfo.processInfo.processIdentifier
    }

    /// "" = may type; else the reason for the pause (modifier | ownwindow).
    static func pauseReason() -> String {
        if modifierHeld() { return "modifier" }
        if typingHeld() || ownAppInFront() { return "ownwindow" }
        return ""
    }

    static func paused() -> Bool { return !pauseReason().isEmpty }

    /// The field without the click counter: front app + focused element.
    static func fieldOf(_ key: String) -> String {
        let parts = key.split(separator: ":", omittingEmptySubsequences: false)
        return parts.count >= 2 ? "\(parts[0]):\(parts[1])" : key
    }

    /// 2.2.22 W1056 (P44-P003): is this still the same field? A field the app does not name ("0") is the same only while the
    /// person did nothing (same input counter); before, two unnamed fields of one app counted as unchanged.
    static func sameField(_ a: String, _ b: String) -> Bool {
        if a == b { return true }
        let x = a.split(separator: ":", omittingEmptySubsequences: false), y = b.split(separator: ":", omittingEmptySubsequences: false)
        guard x.count >= 2, y.count >= 2 else { return false }
        return x[0] == y[0] && x[1] == y[1] && x[1] != "0"
    }

    private static func key(_ code: Int, _ source: CGEventSource?) {
        guard let down = CGEvent(keyboardEventSource: source, virtualKey: CGKeyCode(code), keyDown: true),
              let up = CGEvent(keyboardEventSource: source, virtualKey: CGKeyCode(code), keyDown: false) else { return }
        down.flags = []
        up.flags = []
        down.post(tap: .cghidEventTap)
        up.post(tap: .cghidEventTap)
    }

    private static func unicode(_ units: [UInt16], _ source: CGEventSource?) {
        guard !units.isEmpty,
              let down = CGEvent(keyboardEventSource: source, virtualKey: 0, keyDown: true),
              let up = CGEvent(keyboardEventSource: source, virtualKey: 0, keyDown: false) else { return }
        var chars = units
        down.flags = []
        up.flags = []
        down.keyboardSetUnicodeString(stringLength: chars.count, unicodeString: &chars)
        up.keyboardSetUnicodeString(stringLength: chars.count, unicodeString: &chars)
        down.post(tap: .cghidEventTap)
        up.post(tap: .cghidEventTap)
    }

    /// 2.2.17 W978 (ops-v1, contract section 5.1): the ONLY keys an op can produce, fixed here (parity with Windows
    /// DictationKeys.ChordKeys). Nothing from the Helper or the model becomes a key code. Arrow keys carry the flags macOS
    /// sets for them itself (numeric pad + fn).
    static func chordSpec(_ name: String) -> (code: Int, flags: CGEventFlags)? {
        let arrow: CGEventFlags = [.maskNumericPad, .maskSecondaryFn]
        switch name {
        case "enter": return (kVK_Return, [])
        case "softBreak": return (kVK_Return, [.maskShift])
        case "cellBreak": return (kVK_Return, [.maskControl, .maskAlternate])   // W978 r2: line break in an Excel cell
        case "wordLeft": return (kVK_LeftArrow, arrow.union(.maskAlternate))
        case "wordRight": return (kVK_RightArrow, arrow.union(.maskAlternate))
        case "lineStart": return (kVK_LeftArrow, arrow.union(.maskCommand))
        case "lineEnd": return (kVK_RightArrow, arrow.union(.maskCommand))
        case "left": return (kVK_LeftArrow, arrow)
        case "right": return (kVK_RightArrow, arrow)
        case "selectLeft": return (kVK_LeftArrow, arrow.union(.maskShift))
        default: return nil
        }
    }

    /// 2.2.17 W978 round 2 (S2-1, decision main): which line break the focused field takes safely when "Enter sends" is
    /// off. Shift+Return submits or executes in terminals, single-line fields, search and address fields. Excel -> a line
    /// break in the cell (Control+Option+Return); multi-line text (AXTextArea, editable web document AXWebArea) ->
    /// Shift+Return; everything else (AXTextField, AXSearchField, AXComboBox, terminals, unknown) -> a space.
    static let terminalBundles: Set<String> = ["com.apple.Terminal", "com.googlecode.iterm2", "dev.warp.Warp-Stable", "co.zeit.hyper",
                                              "com.github.wez.wezterm", "net.kovidgoyal.kitty", "io.alacritty", "com.mitchellh.ghostty"]

    static func lineBreakKind(bundle: String, role: String) -> String {
        if terminalBundles.contains(bundle) { return DictationOps.lineSpace }
        if bundle == "com.microsoft.Excel" { return DictationOps.lineCell }
        if role == "AXTextArea" || role == "AXWebArea" { return DictationOps.lineSoft }
        return DictationOps.lineSpace
    }

    static func lineBreakKind() -> String {
        guard let app = NSWorkspace.shared.frontmostApplication else { return DictationOps.lineSpace }
        let bundle = app.bundleIdentifier ?? ""
        var role = ""
        if AXIsProcessTrusted() {
            let element = AXUIElementCreateApplication(app.processIdentifier)
            var focused: CFTypeRef?
            if AXUIElementCopyAttributeValue(element, kAXFocusedUIElementAttribute as CFString, &focused) == .success, let f = focused,
               CFGetTypeID(f) == AXUIElementGetTypeID() {
                var value: CFTypeRef?
                if AXUIElementCopyAttributeValue(f as! AXUIElement, kAXRoleAttribute as CFString, &value) == .success {
                    role = value as? String ?? ""
                }
            }
        }
        return lineBreakKind(bundle: bundle, role: role)
    }

    fileprivate static func chord(_ name: String, _ source: CGEventSource?) {
        guard let spec = chordSpec(name),
              let down = CGEvent(keyboardEventSource: source, virtualKey: CGKeyCode(spec.code), keyDown: true),
              let up = CGEvent(keyboardEventSource: source, virtualKey: CGKeyCode(spec.code), keyDown: false) else { return }
        down.flags = spec.flags
        up.flags = spec.flags
        down.post(tap: .cghidEventTap)
        up.post(tap: .cghidEventTap)
    }
    private static var lastPost = Date.distantPast
    private static var clickGeneration = 0

    private static var lastElementPid: pid_t = 0
    private static var lastElement = "0"
    private static var lastElementWindow = 0
    private static var lastElementAt = Date.distantPast

    /// 2.2.15 W951 round 3 (N1, BUG-16052): a failed Accessibility read ("0") reuses the last element ONLY when the same
    /// app and the same front window are in front, the person did not click or press a key since that good read and
    /// it is less than 1 s old. Otherwise "0" stays (fail-closed: it differs from the element the segment started in,
    /// so the rest of the sentence is dropped with the hint instead of going into a possibly new field).
    static func reuseLastElement(samePid: Bool, sameWindow: Bool, personInputSinceGood: Bool, ageOfGood: TimeInterval) -> Bool {
        return samePid && sameWindow && !personInputSinceGood && ageOfGood >= 0 && ageOfGood < 1.0
    }

    static func stableElement(pid: pid_t, element: String, window: Int, now: Date, personInputSinceGood: Bool) -> String {
        if element != "0" {
            lastElementPid = pid
            lastElement = element
            lastElementWindow = window
            lastElementAt = now
            return element
        }
        if reuseLastElement(samePid: pid != 0 && pid == lastElementPid, sameWindow: window != 0 && window == lastElementWindow,
                            personInputSinceGood: personInputSinceGood, ageOfGood: now.timeIntervalSince(lastElementAt)) {
            return lastElement
        }
        return element
    }

    /// 2.2.15 W951 round 3: number of the front (layer 0) on-screen window of the app, 0 when unknown.
    static func frontWindowNumber(pid: pid_t) -> Int {
        guard pid != 0, let list = CGWindowListCopyWindowInfo([.optionOnScreenOnly, .excludeDesktopElements], kCGNullWindowID) as? [[String: Any]] else { return 0 }
        for w in list {
            let owner = (w[kCGWindowOwnerPID as String] as? NSNumber)?.int32Value ?? -1
            let layer = (w[kCGWindowLayer as String] as? NSNumber)?.intValue ?? -1
            if owner == pid && layer == 0 { return (w[kCGWindowNumber as String] as? NSNumber)?.intValue ?? 0 }
        }
        return 0
    }

    /// 2.2.15 W951 round 3 (N1/N2): did the person click or press a key since `since`? Our own keystrokes do not count
    /// (a key event counts only when it is newer than our last post).
    static func personInputSince(_ since: Date) -> Bool {
        let age = Date().timeIntervalSince(since)
        let sinceClick = CGEventSource.secondsSinceLastEventType(.combinedSessionState, eventType: .leftMouseDown)
        let sinceKey = CGEventSource.secondsSinceLastEventType(.combinedSessionState, eventType: .keyDown)
        let sincePost = Date().timeIntervalSince(lastPost)
        return sinceClick < age || (sinceKey < age && sinceKey < sincePost - 0.02)
    }

    /// N2: a click or key press of the person since our last keystroke (e.g. Option+G or Cmd+V during a pause).
    static func personInputSinceLastPost() -> Bool {
        return lastPost != Date.distantPast && personInputSince(lastPost)
    }

    /// S3-2: the focused element = front app PID + its AXFocusedUIElement (when readable) + a counter that moves when
    /// the person clicked with the mouse since our last keystroke (we never post mouse events).
    static func focusKey() -> String {
        let pid = NSWorkspace.shared.frontmostApplication?.processIdentifier ?? 0
        var element = "0"
        if pid != 0 && AXIsProcessTrusted() {
            let app = AXUIElementCreateApplication(pid)
            var value: CFTypeRef?
            if AXUIElementCopyAttributeValue(app, kAXFocusedUIElementAttribute as CFString, &value) == .success, let v = value {
                element = String(CFHash(v))
            }
        }
        // 2.2.15 W951 round 2/3 (F5 BUG-16051, N1 BUG-16052): one failed Accessibility read (busy app, Chrome/Electron
        // web field) is not a field change - but only within 1 s, same front window and without a click or key press.
        let now = Date()
        element = stableElement(pid: pid, element: element, window: frontWindowNumber(pid: pid), now: now,
                                personInputSinceGood: personInputSince(lastElementAt))
        // 2.2.15 W951 round 4 (N3, BUG-16054): the counter moves on a click AND on a key press of the person since our
        // last keystroke (Option+G, Cmd+V ...; our own keystrokes are older than lastPost, a held modifier alone does
        // not count), like the Windows input counter. It is read again right before every chunk and before a retry, so
        // text the person typed after a stop is never deleted.
        let sincePost = Date().timeIntervalSince(lastPost)
        let sinceClick = CGEventSource.secondsSinceLastEventType(.combinedSessionState, eventType: .leftMouseDown)
        let sinceKey = CGEventSource.secondsSinceLastEventType(.combinedSessionState, eventType: .keyDown)
        if lastPost != Date.distantPast && (sinceClick < sincePost || sinceKey < sincePost - 0.02) {
            clickGeneration += 1
            lastPost = Date()
        }
        return "\(pid):\(element):\(clickGeneration)"
    }

    /// Typable units of one plan character: nil = never typed (control character; sanitize removed it already).
    static func isTypable(_ unit: UInt16) -> Bool {
        if UTF16.isLeadSurrogate(unit) || UTF16.isTrailSurrogate(unit) { return true }
        return !(unit < 0x20 || (unit >= 0x7F && unit <= 0x9F))
    }

    /// 2.2.15 W951: one visible step of a plan (Delete n times, the Return key, or a chunk of Unicode units).
    enum Step {
        case delete(Int)
        case returnKey
        case text([UInt16])
        case chord(String)                // 2.2.17 W978: one fixed chord of DictationKeys.chordSpec
    }

    /// Posts the plan with real CGEvent keystrokes (needs Accessibility). The rules are in run().
    static func post(_ plan: DictationPlan, stopRequested: @escaping () -> Bool, focusNow: @escaping () -> String) -> DictationPostResult {
        if plan.backspaces == 0 && plan.text.isEmpty && plan.chords.isEmpty { var done = DictationPostResult(); done.complete = true; return done }
        guard AXIsProcessTrusted() else { var denied = DictationPostResult(); denied.reason = "access"; return denied }
        let source = CGEventSource(stateID: .hidSystemState)
        return run(plan, stopRequested: stopRequested, focusNow: focusNow, pauseNow: { DictationKeys.pauseReason() },
                   sleepMs: { ms in usleep(useconds_t(ms * 1000)) },
                   emit: { step in
                       switch step {
                       case .delete(let n): for _ in 0..<n { DictationKeys.key(kVK_Delete, source) }
                       case .returnKey: DictationKeys.key(kVK_Return, source)
                       case .text(let units): DictationKeys.unicode(units, source)
                       case .chord(let name): DictationKeys.chord(name, source)
                       }
                       DictationKeys.lastPost = Date()
                   })
    }

    /// Chunks of up to 20 units. Before EVERY chunk: "Aus" -> stop at once and drop the rest; modifier held or Ask Inky
    /// in front (2.2.12) -> wait up to 2 s, then stop. 2.2.15 W951 (P43-P010): AFTER that wait and before every chunk
    /// the field (front app + focused element) is compared with the one the plan was made for: another field -> stop
    /// with "focus" (the controller drops the rest of the segment); a Delete chunk also needs no click of the person
    /// since the plan ("input", nothing deleted). The Mac CGEvent post reports no partial count (P43-P013 is Windows only).
    /// Seams for the self-test (--dictation-selftest): pauseNow, sleepMs, emit; no real key unless emit posts one.
    static func run(_ plan: DictationPlan, stopRequested: @escaping () -> Bool, focusNow: @escaping () -> String,
                    pauseNow: @escaping () -> String, sleepMs: @escaping (Int) -> Void, emit: @escaping (Step) -> Void) -> DictationPostResult {
        var r = DictationPostResult()
        if plan.backspaces == 0 && plan.text.isEmpty && plan.chords.isEmpty { r.complete = true; return r }
        func ready(backspace: Bool) -> Bool {
            if stopRequested() { r.reason = "stopped"; return false }
            var waited = 0
            var pause = pauseNow()
            while !pause.isEmpty {
                if waited >= 2000 || stopRequested() { r.reason = pause; return false }
                sleepMs(50)
                waited += 50
                pause = pauseNow()
            }
            let now = focusNow()
            if !sameField(now, plan.nextWindow) { r.reason = "focus"; return false }
            if backspace && now != plan.nextWindow { r.reason = "input"; return false }
            return true
        }
        while r.backspacesDone < plan.backspaces {
            guard ready(backspace: true) else { return r }
            let n = min(20, plan.backspaces - r.backspacesDone)
            emit(.delete(n))
            r.backspacesDone += n
        }
        // 2.2.17 W978: chords like deletes - same field AND no click of the person since the plan, one chord per check.
        for name in plan.chords {
            guard ready(backspace: true) else { return r }
            emit(.chord(name))
            r.chordsDone += 1
        }
        var i = 0
        let text = plan.text
        while i < text.count {
            guard ready(backspace: false) else { return r }
            let unit = text[i]
            if unit == 10 {
                emit(plan.enter ? Step.returnKey : Step.text([32]))   // a line break presses Return only with the option, else a space
                i += 1
                r.unitsDone = i
                continue
            }
            var chunk: [UInt16] = []
            var j = i
            while j < text.count && text[j] != 10 && (chunk.count < 20 || (chunk.last.map { UTF16.isLeadSurrogate($0) } ?? false)) {
                if isTypable(text[j]) { chunk.append(text[j]) }
                j += 1
            }
            if !chunk.isEmpty { emit(.text(chunk)) }
            i = j
            r.unitsDone = i
        }
        r.complete = true
        return r
    }
}

/// 2.2.12 (BUG-13924 + W911 check-2116 S4-4/S4-5, parity with Windows 2.1.16): the rest of a segment whose typing
/// stopped (modifier held, Ask Inky in front), or a newer segment that came meanwhile, waits here in order.
struct DictationPending {
    var session: String
    var seg: Int
    var text: String
    var isFinal: Bool
    var field: String          // whole focus key when it stopped ("" = not typed yet)
    var deadline: Date         // distantPast = not waiting yet
    // 2.2.22 W1056 (P44-P040, parity with Windows 2.1.28): a segment with steps waits in the same queue, in the same order.
    var steps: [DictationStep]? = nil        // nil = plain text
    var index = 0                            // the step that comes next
    var rest: DictationPlan? = nil           // what is left of a step that stopped halfway
    var restAfter = DictationLedger()
    var restBack = 0                         // characters this step already took back
    var inRest = false                       // part of the current step is in the field
    var needsSpace = false
    var waited = false
    var done = 0
    var skipped = 0

    init(session: String, seg: Int, text: String, isFinal: Bool, field: String, deadline: Date) {
        self.session = session
        self.seg = seg
        self.text = text
        self.isFinal = isFinal
        self.field = field
        self.deadline = deadline
    }
}

/// 2.2.17 W978 round 2 (S4-2): local log of the dictation steps - op names, counts and outcomes only, never text.
/// ~/Library/Logs/AskInky/dictation.log, kept below 256 KB (the older half is dropped).
enum DictationLog {
    private static let lock = NSLock()
    static func write(_ line: String) {
        lock.lock()
        defer { lock.unlock() }
        let dir = FileManager.default.homeDirectoryForCurrentUser.appendingPathComponent("Library/Logs/AskInky", isDirectory: true)
        try? FileManager.default.createDirectory(at: dir, withIntermediateDirectories: true)
        let file = dir.appendingPathComponent("dictation.log")
        let stamp = ISO8601DateFormatter().string(from: Date())
        guard let data = (stamp + " " + line + "\n").data(using: .utf8) else { return }
        if let size = (try? FileManager.default.attributesOfItem(atPath: file.path))?[.size] as? Int, size > 256 * 1024,
           let old = try? Data(contentsOf: file) {
            try? old.suffix(old.count / 2).write(to: file)
        }
        if let handle = try? FileHandle(forWritingTo: file) {
            handle.seekToEndOfFile()
            handle.write(data)
            handle.closeFile()
        } else {
            try? data.write(to: file)
        }
    }
}
/// 2.2.17 W978 (BUG-16490, contract docs/bugs/BUG-16490-dictation-spoken-format/receiver-ops.md "ops-v1", parity with
/// Windows 2.1.22 DictationOps.vb): one step of a final AI segment, already checked by the core (closed op list,
/// counts, limits, cleaned text; a line break is its own newLine op).
struct DictationStep: Equatable {
    var kind: String = ""        // text | op
    var text: [UInt16] = []
    var op: String = ""
    var n: Int = 1
}

/// What this receiver typed in the CURRENT dictation into the CURRENT field. Destructive operations only ever act on
/// this text; anything else in the field is never deleted or selected.
struct DictationLedger {
    struct Piece {
        var units: [UInt16]
        var seg: Int
    }
    var pieces: [Piece] = []
    var session = ""
    var fieldKey = ""            // focus key right after our last keystroke ("" = none yet)
    var moved = false            // the cursor is not at the end of our text (cursor op or selection)
    var offsetFromEnd = 0        // code points between the cursor and the end of our text; -1 = unknown
    var typedWhileMoved = false  // text was inserted while moved (the end bookkeeping no longer matches)

    var text: [UInt16] { return pieces.flatMap { $0.units } }

    mutating func clear() {
        pieces.removeAll()
        moved = false
        offsetFromEnd = 0
        typedWhileMoved = false
    }

    mutating func trimEnd(_ count: Int) {
        var k = count
        while k > 0, let last = pieces.last {
            if last.units.count <= k {
                k -= last.units.count
                pieces.removeLast()
            } else {
                pieces[pieces.count - 1].units.removeLast(k)
                k = 0
            }
        }
    }

    mutating func add(_ units: [UInt16], seg: Int) {
        if !units.isEmpty { pieces.append(Piece(units: units, seg: seg)) }
    }

    mutating func appendToLast(_ units: [UInt16], seg: Int) {
        if units.isEmpty { return }
        if pieces.isEmpty { add(units, seg: seg) } else { pieces[pieces.count - 1].units += units }
    }
}

enum DictationOps {
    static let maxCursorMoves = 2000
    static let opMaxN: [String: Int] = [
        "newLine": 20, "paragraph": 5, "deleteLastWord": 20, "deleteLastSentence": 5, "deleteLastSegment": 5,
        "undoLast": 5, "capitalizeLastWord": 0, "lowercaseLastWord": 0, "uppercaseLastWord": 0,
        "cursorWordLeft": 20, "cursorWordRight": 20, "cursorLineStart": 0, "cursorLineEnd": 0,
        "cursorDictationStart": 0, "cursorDictationEnd": 0, "selectLastWord": 0, "selectLastSentence": 0]
    static let destructive: Set<String> = ["deleteLastWord", "deleteLastSentence", "deleteLastSegment", "undoLast",
        "capitalizeLastWord", "lowercaseLastWord", "uppercaseLastWord", "selectLastWord", "selectLastSentence"]

    static func isWhite(_ u: UInt16) -> Bool {
        guard let s = Unicode.Scalar(u) else { return false }
        return CharacterSet.whitespacesAndNewlines.contains(s)
    }

    static func isSpace(_ u: UInt16) -> Bool { return u == 32 || u == 0xA0 }

    static func isWordUnit(_ u: UInt16) -> Bool {
        if UTF16.isLeadSurrogate(u) || UTF16.isTrailSurrogate(u) { return true }
        guard let s = Unicode.Scalar(u) else { return false }
        return CharacterSet.alphanumerics.contains(s)
    }

    static func isSentenceEnd(_ u: UInt16) -> Bool { return u == 46 || u == 33 || u == 63 || u == 0x2026 }

    static let maxSteps = 40
    static let maxOps = 20
    static let lineSoft = "soft", lineCell = "cell", lineSpace = "space"

    /// The steps the core handed over (it checked them already); names, counts and limits are checked again here. Text is
    /// NFC. 2.2.22 (P44-P031, contract W1052 section 4): the limits hold for the whole segment and before the first step:
    /// 40 steps, 20 ops including line breaks inside text, 2000 characters without line breaks. nil = no step at all.
    static func steps(from raw: [[String: Any]]) -> [DictationStep]? {
        var list: [DictationStep] = []
        var ops = 0, chars = 0
        for item in raw {
            let kind = item["t"] as? String ?? ""
            if kind == "text", let v = item["v"] as? String {
                let units = DictationTyper.sanitize(v.precomposedStringWithCanonicalMapping, enter: true)
                for (i, part) in units.split(separator: 10, omittingEmptySubsequences: false).enumerated() {
                    if i > 0 {
                        ops += 1
                        list.append(DictationStep(kind: "op", op: "newLine", n: 1))
                    }
                    if !part.isEmpty {
                        chars += DictationTyper.codePoints(part)
                        list.append(DictationStep(kind: "text", text: Array(part)))
                    }
                }
            } else if kind == "op", let name = item["op"] as? String {
                ops += 1
                guard let maxN = opMaxN[name] else { DictationLog.write("dictation.op.unknown"); continue }
                let n = item["n"] as? Int ?? 1
                if n < 1 || n > max(1, maxN) { DictationLog.write("dictation.op.\(name).skipped"); continue }
                list.append(DictationStep(kind: "op", op: name, n: n))
            } else {
                DictationLog.write("dictation.op.unknown")
            }
        }
        if raw.count > maxSteps || list.count > maxSteps || ops > maxOps || chars > DictationTyper.maxCodePoints {
            DictationLog.write("dictation.steps.limit")
            return nil
        }
        return list
    }

    /// 2.2.22 (P44-P040): what is left of a plan of which only the first part went out (deletes, then chords, then text).
    static func rest(of p: DictationPlan, _ result: DictationPostResult) -> DictationPlan {
        var rest = p
        rest.backspaces = p.backspaces - min(result.backspacesDone, p.backspaces)
        rest.chords = Array(p.chords.dropFirst(result.chordsDone))
        rest.text = Array(p.text.dropFirst(result.unitsDone))
        return rest
    }

    /// The same rest after the person typed or clicked in that field: nothing may be deleted and no cursor moved any more.
    /// Text and line breaks go on. A case change that had already taken characters back types exactly those again.
    /// nil = this step cannot be finished.
    static func restAfterInput(_ rest: DictationPlan, takenBack: Int, step s: DictationStep) -> DictationPlan? {
        let breaks = s.op == "newLine" || s.op == "paragraph"
        if !rest.chords.isEmpty && !breaks { return nil }
        var plan = DictationPlan()
        plan.session = rest.session
        plan.seg = rest.seg
        plan.enter = rest.enter
        plan.chords = rest.chords
        plan.text = rest.backspaces > 0 ? lastCodePoints(rest.text, takenBack) : rest.text
        return plan.chords.isEmpty && plan.text.isEmpty ? nil : plan
    }

    static func lastCodePoints(_ units: [UInt16], _ count: Int) -> [UInt16] {
        var i = units.count, left = count
        while left > 0 && i > 0 {
            i -= 1
            if UTF16.isTrailSurrogate(units[i]) && i > 0 && UTF16.isLeadSurrogate(units[i - 1]) { i -= 1 }
            left -= 1
        }
        return Array(units[i...])
    }

    /// Units of the last n words: trailing white space and the word with its punctuation. Round 2 (S4-1): the space in
    /// front of the last deleted word stays (the next text never sticks to the word before it).
    static func lastWordsLength(_ t: [UInt16], _ n: Int) -> Int {
        var i = t.count
        for k in 1...max(1, n) {
            while i > 0 && isWhite(t[i - 1]) { i -= 1 }
            if i == 0 { break }
            while i > 0 && !isWhite(t[i - 1]) { i -= 1 }
            if k < n { while i > 0 && isSpace(t[i - 1]) { i -= 1 } }
        }
        return t.count - i
    }

    /// Units of the last n sentences: back to the previous sentence end (. ! ? … + white space) or line break; the
    /// space in front of the last deleted sentence stays.
    static func lastSentencesLength(_ t: [UInt16], _ n: Int) -> Int {
        var i = t.count
        for k in 1...max(1, n) {
            while i > 0 && isWhite(t[i - 1]) { i -= 1 }
            if i == 0 { break }
            while i > 0 && isSentenceEnd(t[i - 1]) { i -= 1 }
            while i > 0 {
                let c = t[i - 1]
                if c == 10 { break }
                if isWhite(c) && i >= 2 && isSentenceEnd(t[i - 2]) { break }
                i -= 1
            }
            if k < n { while i > 0 && isSpace(t[i - 1]) { i -= 1 } }
        }
        return t.count - i
    }

    /// Round 2 (S3-1): a range whose length on screen may differ from its code points (emoji, joiners, variation
    /// selectors, combining marks, non-BMP) or that AutoCorrect may shorten ((c), ->, --, ..., :), 1/2): skipped.
    /// Straight quotes and apostrophes are not in the list (smart quotes replace one character by one).
    static let autoCorrectProne = ["(c)", "(r)", "(tm)", "(e)", "->", "<-", "=>", "<=", "--", "...", ":)", ":(", ";)", ":-)", ":-(", "1/2", "1/4", "3/4"]

    static func isUnsure(_ range: [UInt16]) -> Bool {
        if range.isEmpty { return false }
        for u in range {
            if UTF16.isLeadSurrogate(u) || UTF16.isTrailSurrogate(u) || u == 0x200D || u == 0x200C || (u >= 0xFE00 && u <= 0xFE0F) || u == 0x20E3 { return true }
            if let s = Unicode.Scalar(u) {
                switch s.properties.generalCategory {
                case .nonspacingMark, .enclosingMark, .spacingMark: return true
                default: break
                }
            }
        }
        let low = String(decoding: range, as: UTF16.self).lowercased()
        return autoCorrectProne.contains { low.contains($0) }
    }

    /// The last word (letters/digits, inner ' - ’) on the last line: (start, length), nil when none.
    static func lastWord(_ t: [UInt16]) -> (start: Int, length: Int)? {
        var e = t.count
        while e > 0 && !isWordUnit(t[e - 1]) {
            if t[e - 1] == 10 { return nil }
            e -= 1
        }
        if e == 0 { return nil }
        var s = e
        while s > 0 && (isWordUnit(t[s - 1]) || ((t[s - 1] == 39 || t[s - 1] == 45 || t[s - 1] == 0x2019) && s >= 2 && isWordUnit(t[s - 2]))) {
            s -= 1
        }
        return e > s ? (s, e - s) : nil
    }

    static func caseOf(_ op: String, _ word: [UInt16]) -> [UInt16] {
        let text = String(decoding: word, as: UTF16.self)
        switch op {
        case "lowercaseLastWord": return Array(text.lowercased().utf16)
        case "uppercaseLastWord": return Array(text.uppercased().utf16)
        default:
            guard let first = text.first else { return word }
            return Array((String(first).uppercased() + String(text.dropFirst())).utf16)
        }
    }

    static func separator(_ ledger: DictationLedger, _ text: [UInt16], _ previousNeedsSpace: Bool) -> [UInt16] {
        if ledger.moved { return [] }
        let t = ledger.text
        if let last = t.last { return DictationTyper.separator(!isWhite(last), text) }
        return DictationTyper.separator(previousNeedsSpace, text)
    }

    /// Plans one step: reason "" + plan + bookkeeping after the keys went out, or the reason it is skipped (nothing is
    /// sent): notOurs, moved, nothing, tooLong, unsure, unknown. lineBreak = "enter" when "Enter sends" is on, else the
    /// field's kind (soft | cell | space). Round 2 (S1-1): at the start of EVERY step a ledger whose focus key differs
    /// from the field now, or with an input of the person since our last keystroke, is replaced by an empty one first.
    static func planStep(_ s: DictationStep, seg: Int, session: String, ledger: DictationLedger, focusNow: String,
                         personInput: Bool, lineBreak: String, previousNeedsSpace: Bool, goesOn: Bool = false) -> (reason: String, plan: DictationPlan, after: DictationLedger, baseReset: Bool) {
        // goesOn (2.2.22): the segment waited and continues in the same field; its next text keeps its separator space.
        var p = DictationPlan()
        p.session = session
        p.seg = seg
        p.enter = lineBreak == "enter"
        p.nextWindow = focusNow
        var base = ledger
        var baseReset = false
        if !ledger.fieldKey.isEmpty && (focusNow != ledger.fieldKey || personInput) {
            base = DictationLedger()
            base.session = ledger.session
            baseReset = true
        }
        var after = base
        let t = base.text
        func done(_ reason: String) -> (reason: String, plan: DictationPlan, after: DictationLedger, baseReset: Bool) {
            return (reason, p, after, baseReset)
        }
        func ours() -> Bool { return !base.fieldKey.isEmpty && focusNow == base.fieldKey && !personInput }
        if s.kind == "text" {
            var space: [UInt16] = []
            if !baseReset { space = separator(base, s.text, previousNeedsSpace) } else if goesOn { space = separator(ledger, s.text, previousNeedsSpace) }
            p.text = space + s.text
            if base.moved { after.typedWhileMoved = true } else { after.add(p.text, seg: seg) }
            return done(p.text.isEmpty ? "nothing" : "")
        }
        let n = s.n
        if destructive.contains(s.op) {
            if !ours() { return done("notOurs") }
            if base.moved || base.typedWhileMoved { return done("moved") }
            if t.isEmpty { return done("nothing") }
        }
        switch s.op {
        case "newLine", "paragraph":
            let breaks = s.op == "paragraph" ? 2 * n : n
            var inserted: [UInt16] = Array(repeating: 10, count: breaks)
            switch lineBreak {
            case "enter": p.chords = Array(repeating: "enter", count: breaks)
            case lineSoft: p.chords = Array(repeating: "softBreak", count: breaks)
            case lineCell: p.chords = Array(repeating: "cellBreak", count: breaks)
            default:
                // Round 2 (S2-1): where a line break could send or execute: ONE space (none at the start or after one).
                let typed = baseReset && goesOn && !ledger.moved ? ledger.text : t
                let needs = typed.last.map { !isWhite($0) } ?? (previousNeedsSpace && (goesOn || !baseReset))
                if base.moved || !needs { return done("nothing") }
                p.text = [32]
                inserted = [32]
            }
            if base.moved { after.typedWhileMoved = true } else { after.add(inserted, seg: seg) }
        case "deleteLastWord", "deleteLastSentence", "deleteLastSegment", "undoLast":
            var units = 0
            switch s.op {
            case "deleteLastWord": units = lastWordsLength(t, n)
            case "deleteLastSentence": units = lastSentencesLength(t, n)
            case "deleteLastSegment":
                var segs: [Int] = []
                for piece in base.pieces.reversed() {
                    if !segs.contains(piece.seg) {
                        if segs.count == n { break }
                        segs.append(piece.seg)
                    }
                    units += piece.units.count
                }
            default:
                for piece in base.pieces.suffix(n) { units += piece.units.count }
            }
            if units <= 0 { return done("nothing") }
            let removed = Array(t[(t.count - units)...])
            if isUnsure(removed) { return done("unsure") }
            p.backspaces = DictationTyper.codePoints(removed[...])
            if p.backspaces > DictationTyper.maxBackspaces { return done("tooLong") }
            after.trimEnd(units)
        case "capitalizeLastWord", "lowercaseLastWord", "uppercaseLastWord":
            guard let w = lastWord(t) else { return done("nothing") }
            let word = Array(t[w.start..<(w.start + w.length)])
            let tail = Array(t[(w.start + w.length)...])
            if isUnsure(word + tail) { return done("unsure") }
            let changed = caseOf(s.op, word)
            if changed == word { return done("nothing") }
            p.backspaces = DictationTyper.codePoints(t[w.start...])
            if p.backspaces > DictationTyper.maxBackspaces { return done("tooLong") }
            p.text = changed + tail
            after.trimEnd(word.count + tail.count)
            after.appendToLast(changed + tail, seg: seg)
        case "cursorWordLeft", "cursorWordRight":
            p.chords = Array(repeating: s.op == "cursorWordLeft" ? "wordLeft" : "wordRight", count: n)
            after.moved = true
            after.offsetFromEnd = -1
        case "cursorLineStart", "cursorLineEnd":
            p.chords = [s.op == "cursorLineStart" ? "lineStart" : "lineEnd"]
            after.moved = true
            after.offsetFromEnd = -1
        case "cursorDictationStart":
            if !ours() { return done("notOurs") }
            if base.moved { return done("moved") }
            if isUnsure(t) { return done("unsure") }
            let cp = DictationTyper.codePoints(t[...])
            if cp == 0 { return done("nothing") }
            if cp > maxCursorMoves { return done("tooLong") }
            p.chords = Array(repeating: "left", count: cp)
            after.moved = true
            after.offsetFromEnd = cp
        case "cursorDictationEnd":
            if !base.moved { return done("nothing") }
            if base.offsetFromEnd < 0 || !ours() { return done("notOurs") }
            p.chords = Array(repeating: "right", count: base.offsetFromEnd)
            if base.typedWhileMoved { after.clear() } else { after.moved = false; after.offsetFromEnd = 0 }
        case "selectLastWord", "selectLastSentence":
            var units = 0
            if s.op == "selectLastWord" {
                guard let w = lastWord(t) else { return done("nothing") }
                units = t.count - w.start
            } else {
                units = lastSentencesLength(t, 1)
                while units > 0 && isSpace(t[t.count - units]) { units -= 1 }
            }
            let range = Array(t[(t.count - units)...])
            if isUnsure(range) { return done("unsure") }
            let cp = DictationTyper.codePoints(range[...])
            if cp == 0 { return done("nothing") }
            if cp > maxCursorMoves { return done("tooLong") }
            p.chords = Array(repeating: "selectLeft", count: cp)
            after.moved = true
            after.offsetFromEnd = -1
        default:
            return done("unknown")
        }
        let empty = p.backspaces == 0 && p.text.isEmpty && p.chords.isEmpty
        return done(empty ? "nothing" : "")
    }

    /// End of a segment: a cursor still away from the end of our text -> the bookkeeping starts again, empty.
    static func endSegment(_ ledger: inout DictationLedger) {
        if ledger.moved || ledger.typedWhileMoved { ledger.clear() }
    }
}

final class DictationController: NSObject {
    static let retryWindow: TimeInterval = 6      // a waiting rest is typed within 6 s or dropped (never later)
    static let maxQueued = 64
    private var process: Process?
    private var buffer = Data()
    private var typer = DictationTyper()
    private var pending: [DictationPending] = []  // only touched on `queue`
    private var retryScheduled = false
    var autoRetry = true               // 2.2.15 W951: the self-test retries by hand (no timer thread)
    private let queue = DispatchQueue(label: "ai.redink.askinky.dictation")
    private var panel: NSPanel?
    private var label: NSTextField?
    private var enterLabel: NSButton?
    // 2.2.14 W945 (DARO UID 2309, BUG-14682, parity with Windows 2.1.19): not signed in = two next steps in the panel.
    private var signInButton: NSButton?
    private var linkButton: NSButton?
    var signInRequested: (() -> Void)?
    var linkRequested: (() -> Void)?
    private let onLock = NSLock()
    private var onFlag = false         // S3-4: false after "Aus"/stop -> nothing more is typed, queued data dropped
    var changed: (() -> Void)?

    var enabled: Bool {
        get { UserDefaults.standard.bool(forKey: "dictationReceiver") }
        set { UserDefaults.standard.set(newValue, forKey: "dictationReceiver") }
    }

    /// S2-1: "Zeilenumbruch als Eingabetaste senden", off by default (a line break is then a space).
    var enterForNewline: Bool {
        get { UserDefaults.standard.bool(forKey: "dictationEnter") }
        set { UserDefaults.standard.set(newValue, forKey: "dictationEnter"); updateEnterLabel() }
    }

    private var isOn: Bool {
        get { onLock.lock(); defer { onLock.unlock() }; return onFlag }
        set { onLock.lock(); onFlag = newValue; onLock.unlock() }
    }

    func toggleEnter() {
        enterForNewline = !enterForNewline
        changed?()
    }

    private func updateEnterLabel() {
        enterLabel?.title = L.t(enterForNewline ? "dictationEnterOn" : "dictationEnterOff")
        if let p = panel, let screen = NSScreen.main {
            p.setContentSize(p.contentView?.fittingSize ?? p.frame.size)
            let frame = screen.visibleFrame
            p.setFrameOrigin(NSPoint(x: frame.maxX - p.frame.width - 12, y: frame.minY + 12))
        }
    }

    @objc private func enterClicked() { toggleEnter() }

    var running: Bool { process != nil }

    func apply(signedIn: Bool) {
        if enabled && signedIn { start() } else { stop() }
    }

    func toggle(signedIn: Bool) {
        enabled = !enabled
        if enabled && !Selection.trusted { Selection.askForPermission() }
        apply(signedIn: signedIn)
        if enabled && !signedIn { showPanel("dictationSignIn") }
        changed?()
    }

    private func start() {
        guard process == nil, Core.available else { return }
        let p = Process()
        p.executableURL = Core.executableURL
        p.arguments = ["--dictation"]
        var environment = ProcessInfo.processInfo.environment
        environment["ASKINKY_LANG"] = L.lang
        p.environment = environment
        let out = Pipe()
        p.standardOutput = out
        p.standardError = FileHandle.nullDevice
        p.standardInput = FileHandle.nullDevice
        out.fileHandleForReading.readabilityHandler = { [weak self] handle in
            let data = handle.availableData
            if data.isEmpty { handle.readabilityHandler = nil; return }
            guard let self = self, self.isOn else { return }          // S3-4: after "Aus" pipe data is ignored
            self.queue.async { self.consume(data) }
        }
        p.terminationHandler = { [weak self] ended in
            DispatchQueue.main.async { self?.coreEnded(ended) }
        }
        do {
            isOn = true
            try p.run()
            process = p
            // W974: green "ready" only after the Helper accepted the registration (state line from the core).
            showPanel(Selection.trusted ? "dictationConnecting" : "dictationAccess")
        } catch {
            isOn = false
            showPanel("dictationOffline")
        }
    }

    func stop() {
        isOn = false                                   // S3-4 first: the typing loop stops before its next chunk
        if let p = process {
            process = nil
            p.terminationHandler = nil
            if p.isRunning { p.terminate() }       // SIGTERM: the core removes this Mac as receiver on the Helper
        }
        queue.async { self.forgetAll() }
        panel?.orderOut(nil)
    }

    private func forgetAll() {
        typer.reset()
        buffer = Data()
        deferred.removeAll()
        pending.removeAll()
        self.ledger = DictationLedger()
    }

    private func coreEnded(_ ended: Process) {
        guard process === ended else { return }
        process = nil
        // 2.2.22 W1056 (P44-P057): nothing of the ended receiver goes on (before, waiting texts were still typed next to the
        // ones of the new receiver). What was confirmed and not typed yet is told.
        isOn = false
        queue.async {
            self.tellWaitingLost()
            self.forgetAll()
        }
        showPanel("dictationConnecting")
        // the core stopped by itself (crash, update): try again in 5 s while the switch is on
        DispatchQueue.main.asyncAfter(deadline: .now() + 5) { [weak self] in
            guard let self = self, self.enabled, self.process == nil else { return }
            self.start()
        }
    }

    /// W1040 round 5, D2: also the finished sentences of answers that waited behind the first ones. Not private: self-test.
    func tellWaitingLost() {
        for entry in pending where entry.isFinal { noteRestLost(session: entry.session, seg: entry.seg) }
        for object in deferred {
            guard let session = object["session"] as? String, let segments = object["segments"] as? [[String: Any]] else { continue }
            for segment in segments {
                guard let seg = segment["seg"] as? Int, segment["final"] as? Bool == true || segment["steps"] != nil else { continue }
                noteRestLost(session: session, seg: seg)
            }
        }
    }

    private func consume(_ data: Data) {
        guard isOn else { buffer = Data(); return }
        buffer.append(data)
        while let newline = buffer.firstIndex(of: 10) {
            let line = buffer.subdata(in: buffer.startIndex..<newline)
            buffer.removeSubrange(buffer.startIndex...newline)
            handle(line)
        }
        if buffer.count > 2_000_000 { buffer = Data() }
    }

    private func handle(_ line: Data) {
        guard let object = try? JSONSerialization.jsonObject(with: line, options: []) as? [String: Any] else { return }
        if let state = object["state"] as? String {
            let key: String
            switch state {
            case "active": key = "dictationActive"
            case "helperOff": key = "dictationHelperOff"
            case "signIn": key = "dictationSignIn"
            case "offline": key = "dictationOffline"
            default: key = "dictationReady"
            }
            DispatchQueue.main.async { [weak self] in
                guard let self = self, self.process != nil else { return }
                self.showPanel(Selection.trusted ? key : "dictationAccess")
            }
        }
        // 2.2.22 W1056 (P44-P040): the dictation ended or another one began while something waits here: that is typed first
        // (at most retryWindow), then what came after it.
        if !deferred.isEmpty || (object["reset"] as? Bool == true && !pending.isEmpty) { deferred.append(object); return }
        take(object)
    }

    private var deferred: [[String: Any]] = []            // only touched on `queue`

    private func takeDeferred() {
        while pending.isEmpty && !deferred.isEmpty { take(deferred.removeFirst()) }
    }

    private func take(_ object: [String: Any]) {
        if object["reset"] as? Bool == true { typer.reset(); pending.removeAll(); ledger = DictationLedger() }
        guard let session = object["session"] as? String, let segments = object["segments"] as? [[String: Any]] else { return }
        for segment in segments {
            guard isOn else { return }
            guard let seg = segment["seg"] as? Int, seg >= 1 else { continue }
            // 2.2.17 W978 (ops-v1): a final AI segment with steps -> the steps in order ("text" is only the fallback).
            // 2.2.22 (P44-P031): a limit is exceeded -> no step at all, the spoken words instead.
            var isFinal = segment["final"] as? Bool ?? false
            if let raw = segment["steps"] as? [[String: Any]] {
                if typeSteps(session: session, seg: seg, raw: raw) { continue }
                isFinal = true
            }
            guard let text = segment["text"] as? String else { continue }
            receive(session: session, seg: seg, text: text, isFinal: isFinal)
        }
    }

    /// Self-test entry: one line as the core writes it.
    func lineForTest(_ object: [String: Any]) {
        isOn = true
        if !deferred.isEmpty || (object["reset"] as? Bool == true && !pending.isEmpty) { deferred.append(object); return }
        take(object)
    }

    /// 2.2.12 (S4-5): a newer update of a waiting segment replaces its text; any other segment that comes while one
    /// waits is queued behind it (order kept, nothing older dropped).
    private func receive(session: String, seg: Int, text raw: String, isFinal: Bool) {
        let text = raw.precomposedStringWithCanonicalMapping
        if DictationTyper.tooLong(text) {
            DictationLog.write("dictation.segment.tooLong")
            if isFinal { noteRestLost(session: session, seg: seg) }
            return
        }
        if let i = pending.firstIndex(where: { $0.session == session && $0.seg == seg }) {
            if pending[i].steps == nil {
                pending[i].text = text
                pending[i].isFinal = isFinal
            }
        } else if !pending.isEmpty {
            enqueue(DictationPending(session: session, seg: seg, text: text, isFinal: isFinal, field: "", deadline: .distantPast))
        } else {
            _ = typeOne(session: session, seg: seg, text: text, isFinal: isFinal, waiting: nil)
            scheduleRetry()
            return
        }
        flush()
        scheduleRetry()
    }

    private func enqueue(_ entry: DictationPending) {
        if pending.count >= DictationController.maxQueued {
            let oldest = pending.removeFirst()
            if oldest.isFinal { noteRestLost(session: oldest.session, seg: oldest.seg) }
        }
        var waiting = entry
        waiting.deadline = clock().addingTimeInterval(DictationController.retryWindow)
        pending.append(waiting)
    }

    /// One segment update. False = typing stopped (pause) and the rest now waits at the front of the queue.
    private func typeOne(session: String, seg: Int, text: String, isFinal: Bool, waiting: DictationPending?) -> Bool {
        let focus = focusNow()
        let plan = typer.plan(session: session, seg: seg, text: text, isFinal: isFinal, window: focus, enter: enterForNewline)
        if plan.dropped {
            // 2.2.15 W951: the field changed since this segment started typing: its rest is not typed in the new field.
            typer.commit(plan)
            noteRestDropped(session: session, seg: seg)
            return true
        }
        if plan.seg < 0 { return true }
        let result = postKeys(plan, { [weak self] in !(self?.isOn ?? false) }, focusNow)
        // 2.2.17 W978 round 2 (S3-2): text typed without steps is not in the step bookkeeping -> it starts again empty.
        if result.complete || result.unitsDone > 0 || result.backspacesDone > 0 { ledger = DictationLedger(); ledger.session = session }
        if result.complete { typer.commit(plan); return true }
        guard isOn else { return true }
        // No Accessibility permission: nothing to retry.
        if result.reason == "access" { return true }
        // 2.2.15 W951: "started" = some text of this segment is already in a field (earlier updates or this one).
        let started = !plan.typed.isEmpty || result.unitsDone > 0 || result.backspacesDone > 0
        if result.reason == "focus" && started {
            // Another field has the focus: the rest is never typed there; the next segment follows the cursor.
            typer.commitPartial(plan, backspacesDone: result.backspacesDone, unitsDone: result.unitsDone, dropRest: true)
            noteRestDropped(session: session, seg: seg)
            return true
        }
        // 2.2.15 W951 round 3 (N2, BUG-16053): a key press or click of the person during the pause (Option+G, Cmd+V)
        // protects everything typed so far, like the input counter on Windows; without one the retry finishes exactly.
        typer.commitPartial(plan, backspacesDone: result.backspacesDone, unitsDone: result.unitsDone,
                            protectAll: result.reason == "input" || personInputSinceTyping())
        var entry = waiting ?? DictationPending(session: session, seg: seg, text: text, isFinal: isFinal, field: "",
                                                deadline: clock().addingTimeInterval(DictationController.retryWindow))
        // Started: the rest may only go into the same field. Not started yet: it follows the cursor when typed (W951).
        entry.field = started ? plan.nextWindow : ""
        pending.insert(entry, at: 0)
        return false
    }

    // ---- 2.2.17 W978 (BUG-16490, contract receiver-ops.md "ops-v1", parity with Windows 2.1.22 TypeSteps).
    private var ledger = DictationLedger()
    var ledgerTextForTest: String { return String(decoding: ledger.text, as: UTF16.self) }

    /// Takes the steps of one segment. False = a limit is exceeded, no step was carried out (P44-P031).
    /// 2.2.22 (P44-P040): while an older rest waits, the segment waits behind it (before, the older rest was thrown away).
    private func typeSteps(session: String, seg: Int, raw: [[String: Any]]) -> Bool {
        if typer.isClosed(session: session, seg: seg) { return true }
        if pending.contains(where: { $0.session == session && $0.seg == seg }) { return true }
        guard let steps = DictationOps.steps(from: raw) else { return false }
        var entry = DictationPending(session: session, seg: seg, text: "", isFinal: true, field: "", deadline: .distantPast)
        entry.steps = steps
        if pending.isEmpty { _ = runSteps(entry) } else { enqueue(entry); flush() }
        scheduleRetry()
        return true
    }

    /// Executes the steps IN ORDER, each as its own small plan through the same postKeys path as dictated text (pause,
    /// field and "Aus" checks before every chunk). A skipped step changes nothing. 2.2.22 (P44-P040): a step that stops
    /// halfway (modifier or Ask Inky in front too long) waits with the steps after it at the front of the queue, like text,
    /// and goes on exactly where it stopped. No text is logged anywhere. False = the rest waits.
    private func runSteps(_ waiting: DictationPending) -> Bool {
        var entry = waiting
        let steps = entry.steps ?? []
        let session = entry.session, seg = entry.seg
        let tag = "dictation.seg.\(seg).steps"
        var lineBreak: String? = nil                       // read once, when the first line break comes
        let start = focusNow()
        if entry.field.isEmpty {                           // nothing of it typed yet: it starts where the cursor is
            if ledger.session != session { ledger = DictationLedger(); ledger.session = session }
            if !ledger.fieldKey.isEmpty && !DictationKeys.sameField(ledger.fieldKey, start) { ledger.clear(); ledger.fieldKey = "" }
            entry.needsSpace = typer.previousNeedsSpace(session: session, window: start)
        }
        while entry.index < steps.count {
            guard isOn else { break }
            let now = focusNow()
            if !DictationKeys.sameField(now, start) {
                noteRestDropped(session: session, seg: seg)
                ledger = DictationLedger(); ledger.session = session
                DictationLog.write(tag + ".fieldChanged")
                break
            }
            let s = steps[entry.index]
            let name = s.kind == "text" ? "text" : s.op
            var plan = DictationPlan()
            var after = DictationLedger()
            if let rest = entry.rest {
                entry.rest = nil
                plan = rest
                after = entry.restAfter
                if now != plan.nextWindow || personInputSinceTyping() {
                    guard let remaining = DictationOps.restAfterInput(plan, takenBack: entry.restBack, step: s) else {
                        DictationLog.write(tag + "." + name + ".rest.lost")
                        noteRestLost(session: session, seg: seg)
                        ledger = DictationLedger(); ledger.session = session
                        entry.index += 1
                        entry.restBack = 0
                        entry.inRest = false
                        continue
                    }
                    plan = remaining
                    plan.nextWindow = now
                    after = DictationLedger()              // where the cursor is, is not known: only this rest is ours
                    after.session = session
                    after.add([UInt16](repeating: 10, count: plan.chords.count) + plan.text, seg: seg)
                }
            } else {
                if lineBreak == nil && (s.op == "newLine" || s.op == "paragraph") {
                    lineBreak = enterForNewline ? "enter" : lineBreakNow()
                    if !enterForNewline { DictationLog.write(tag + ".lineBreak." + (lineBreak ?? "")) }
                }
                let planned = DictationOps.planStep(s, seg: seg, session: session, ledger: ledger, focusNow: now,
                                                    personInput: personInputSinceTyping(), lineBreak: lineBreak ?? DictationOps.lineSpace,
                                                    previousNeedsSpace: entry.needsSpace, goesOn: entry.waited)
                if planned.baseReset { DictationLog.write(tag + ".ledger.reset") }
                if !planned.reason.isEmpty {
                    DictationLog.write(tag + "." + name + ".skipped." + planned.reason)    // S4-2: names only
                    if entry.waited && planned.reason == "notOurs" { noteRestLost(session: session, seg: seg) }
                    entry.skipped += 1
                    entry.index += 1
                    continue
                }
                plan = planned.plan
                after = planned.after
            }
            let result = postKeys(plan, { [weak self] in !(self?.isOn ?? false) }, focusNow)
            if !result.complete {
                DictationLog.write(tag + "." + name + ".stopped." + result.reason)
                if !isOn || result.reason == "access" { break }
                let moved = result.backspacesDone > 0 || result.chordsDone > 0 || result.unitsDone > 0
                if result.reason == "focus" && (entry.done > 0 || entry.inRest || moved) {
                    noteRestDropped(session: session, seg: seg)
                    ledger = DictationLedger(); ledger.session = session
                    break
                }
                if moved || entry.inRest {
                    entry.restBack += result.backspacesDone
                    entry.rest = DictationOps.rest(of: plan, result)
                    entry.restAfter = after
                    entry.inRest = true
                }
                if entry.inRest || entry.done > 0 { entry.field = now }
                entry.waited = true
                if entry.deadline == .distantPast { entry.deadline = clock().addingTimeInterval(DictationController.retryWindow) }
                pending.insert(entry, at: 0)
                return false
            }
            // Round 2 (S1-1): the person typed or clicked while our keys went out -> nothing typed so far stays ours.
            let afterKey = focusNow()
            if afterKey != plan.nextWindow || personInputSinceTyping() {
                after.clear()
                DictationLog.write(tag + ".ledger.inputDuringSend")
            }
            ledger = after
            ledger.session = session
            ledger.fieldKey = afterKey
            entry.needsSpace = false
            entry.done += 1
            entry.index += 1
            entry.restBack = 0
            entry.inRest = false
        }
        closeSteps(entry)
        return true
    }

    private func closeSteps(_ entry: DictationPending) {
        let session = entry.session, seg = entry.seg
        if ledger.session != session { ledger = DictationLedger(); ledger.session = session }
        DictationOps.endSegment(&ledger)
        DictationLog.write("dictation.seg.\(seg).steps done=\(entry.done) skipped=\(entry.skipped)")
        typer.commitExternal(session: session, seg: seg, tail: ledger.moved ? [] : ledger.text, window: focusNow())
    }

    /// Self-test entry: one final segment with steps as the core sends it.
    func stepsForTest(session: String, seg: Int, raw: [[String: Any]]) {
        isOn = true
        _ = typeSteps(session: session, seg: seg, raw: raw)
    }

    var clock: () -> Date = { Date() }                    // 2.2.22: self-test seam
    var restLostCount = 0
    private var lastLostKey = ""

    /// 2.2.22 W1056 (P44-P040): confirmed text or a step could not be typed in time -> the person is told, once per segment.
    private func noteRestLost(session: String, seg: Int) {
        DictationLog.write("dictation.seg.\(seg).restLost")
        let key = "\(session)#\(seg)"
        if key == lastLostKey { return }
        lastLostKey = key
        restLostCount += 1
        DispatchQueue.main.async { [weak self] in
            guard let self = self, self.panel != nil, self.enabled else { return }
            self.showNotice("dictationRestLost")
        }
    }

    /// 2.2.15 W951: seams for the self-test (--dictation-selftest); normal use = the real keyboard and focus.
    var postKeys: (DictationPlan, @escaping () -> Bool, @escaping () -> String) -> DictationPostResult = { plan, stop, focus in
        DictationKeys.post(plan, stopRequested: stop, focusNow: focus)
    }
    var focusNow: () -> String = { DictationKeys.focusKey() }
    var lineBreakNow: () -> String = { DictationKeys.lineBreakKind() }   // 2.2.17 W978 r2 (S2-1): soft | cell | space
    var pausedNow: () -> Bool = { DictationKeys.paused() }
    var personInputSinceTyping: () -> Bool = { DictationKeys.personInputSinceLastPost() }
    var restDroppedCount = 0
    private var lastDroppedKey = ""

    /// 2.2.15 W951 (P43-P010, BUG-16042): the rest of a segment was not typed because another field has the focus now.
    /// Once per segment: a short hint in the dictation panel (the panel never takes the focus).
    private func noteRestDropped(session: String, seg: Int) {
        let key = "\(session)#\(seg)"
        if key == lastDroppedKey { return }
        lastDroppedKey = key
        restDroppedCount += 1
        DispatchQueue.main.async { [weak self] in
            guard let self = self, self.process != nil else { return }
            self.showNotice("dictationRestDropped")
        }
    }

    /// Self-test entry: one segment update as the core sends it (runs on the caller's thread).
    func receiveForTest(session: String, seg: Int, text: String, isFinal: Bool) {
        isOn = true
        receive(session: session, seg: seg, text: text, isFinal: isFinal)
    }

    /// Self-test entry: one retry round (normally every 300 ms on the dictation queue).
    @discardableResult
    func retryForTest() -> Bool {
        flush()
        takeDeferred()
        return !pending.isEmpty
    }

    var pendingCount: Int { return pending.count }

    /// Types what waits, oldest first: only without a pause and in the field where it stopped; a rest older than
    /// retryWindow is dropped (S4-4, never typed later) and the person is told (2.2.22, P44-P040). True while something waits.
    @discardableResult
    private func flush() -> Bool {
        while let first = pending.first, isOn {
            if clock() > first.deadline {
                pending.removeFirst()
                if first.steps != nil { closeSteps(first) }
                // An interim text is not lost: its next update brings the whole text again.
                if first.isFinal { noteRestLost(session: first.session, seg: first.seg) }
                continue
            }
            if pausedNow() { return true }
            if !first.field.isEmpty && !DictationKeys.sameField(focusNow(), first.field) {
                pending.removeFirst()
                if first.steps != nil {
                    ledger = DictationLedger(); ledger.session = first.session
                    closeSteps(first)
                } else {
                    typer.markDropped(session: first.session, seg: first.seg)   // 2.2.15 W951: later updates skipped too
                }
                noteRestDropped(session: first.session, seg: first.seg)
                continue
            }
            pending.removeFirst()
            let complete = first.steps != nil ? runSteps(first)
                : typeOne(session: first.session, seg: first.seg, text: first.text, isFinal: first.isFinal, waiting: first)
            if !complete { return true }
        }
        if !isOn { pending.removeAll() }
        return !pending.isEmpty
    }

    /// While something waits: try again every 300 ms on the dictation queue.
    private func scheduleRetry() {
        guard autoRetry, !pending.isEmpty, !retryScheduled else { return }
        retryScheduled = true
        queue.asyncAfter(deadline: .now() + 0.3) { [weak self] in
            guard let self = self else { return }
            self.retryScheduled = false
            guard self.isOn else { self.pending.removeAll(); self.deferred.removeAll(); return }
            self.flush()
            self.takeDeferred()
            self.scheduleRetry()
        }
    }

    // 2.2.15 W951 (P43-P010, BUG-16042): the state shown now; a hint replaces it for about 6 s.
    private var shownKey = "dictationConnecting"
    private var dotField: NSTextField?

    /// 2.2.16 W974 (DARO UID 2369, BUG-16420): the dot tells the connection truth. Until 2.2.15 it was always red.
    /// connecting = grey, ready = green (connected, waiting for the phone), active = Red Ink red (typing),
    /// every problem or hint (helper off, not signed in, offline, access missing, notices) = amber.
    static func dotColor(for key: String) -> NSColor {
        switch key {
        case "dictationReady": return NSColor(calibratedRed: 0.06, green: 0.49, blue: 0.06, alpha: 1)
        case "dictationActive": return NSColor(calibratedRed: 0.78, green: 0.06, blue: 0.18, alpha: 1)
        case "dictationConnecting": return NSColor.systemGray
        default: return NSColor(calibratedRed: 0.78, green: 0.47, blue: 0.0, alpha: 1)
        }
    }
    private var noticeGeneration = 0

    // 2.2.18 W985 (DARO UID 2390, BUG-16682, parity with Windows 2.1.23): adjustments during the dictation never pop
    // up anything. A hint is a quiet line in the dictation panel: only the text changes for about 6 s, the dot keeps
    // the colour of the state (no amber flash), the same hint comes at most once per noticeRepeat (later ones only
    // counted). Info hints of the rest of the app (NotificationHint) go to this line while the dictation runs.
    static let noticeRepeat: TimeInterval = 60
    private var lastNoticeAt: [String: Date] = [:]
    var noticesSuppressed = 0
    var noticeNow: () -> Date = { Date() }      // self-test seam

    /// W985: the same hint again only after noticeRepeat seconds (pure rule, also used by the self-test).
    static func noticeAllowed(last: Date?, now: Date) -> Bool {
        guard let last = last else { return true }
        return now.timeIntervalSince(last) >= noticeRepeat
    }

    private func showNotice(_ key: String) {
        showNoticeText(key, L.t(key))
    }

    /// False when the text is empty or the same hint was shown less than noticeRepeat ago (nothing changes then).
    @discardableResult
    func showNoticeText(_ noticeKey: String, _ text: String) -> Bool {
        if text.trimmingCharacters(in: .whitespacesAndNewlines).isEmpty { return false }
        let now = noticeNow()
        if !DictationController.noticeAllowed(last: lastNoticeAt[noticeKey], now: now) {
            noticesSuppressed += 1
            return false
        }
        lastNoticeAt[noticeKey] = now
        let back = shownKey
        showPanel(back)                   // the state (and its dot colour) stays; only the line text changes
        label?.stringValue = text
        if let p = panel, let screen = NSScreen.main {
            p.setContentSize(p.contentView?.fittingSize ?? p.frame.size)
            let frame = screen.visibleFrame
            p.setFrameOrigin(NSPoint(x: frame.maxX - p.frame.width - 12, y: frame.minY + 12))
        }
        let generation = noticeGeneration
        DispatchQueue.main.asyncAfter(deadline: .now() + 6) { [weak self] in
            guard let self = self, self.noticeGeneration == generation, self.process != nil else { return }
            self.showPanel(self.shownKey)
        }
        return true
    }

    /// W985: an info hint of the app while the dictation runs -> the panel line (true = handled, no floating hint).
    func showInfoHint(_ text: String) -> Bool {
        guard process != nil else { return false }
        showNoticeText("hint:" + text, text)
        return true
    }

    /// W985 self-test seam: the line text and dot colour shown now (nil before the panel exists).
    var lineTextForTest: String? { return label?.stringValue }
    var dotColorForTest: NSColor? { return dotField?.textColor }

    private func showPanel(_ key: String) {
        shownKey = key
        noticeGeneration += 1             // a newer state or hint replaces a waiting "back to the state"
        if panel == nil {
            let p = NSPanel(contentRect: NSRect(x: 0, y: 0, width: 320, height: 34),
                            styleMask: [.borderless, .nonactivatingPanel], backing: .buffered, defer: false)
            p.level = .floating
            p.isFloatingPanel = true
            p.hidesOnDeactivate = false
            p.collectionBehavior = [.canJoinAllSpaces, .fullScreenAuxiliary]
            p.backgroundColor = NSColor.windowBackgroundColor
            let dot = NSTextField(labelWithString: "\u{25CF}")
            dot.textColor = NSColor(calibratedRed: 0.78, green: 0.06, blue: 0.18, alpha: 1)
            let text = NSTextField(labelWithString: "")
            text.font = NSFont.systemFont(ofSize: 12)
            let off = NSButton(title: L.t("dictationOff"), target: self, action: #selector(turnOff))
            off.bezelStyle = .inline
            // 2.2.13 W925 (BUG-14482): the Enter line is a switch (click = change), with a tooltip that explains it.
            let enter = NSButton(title: "", target: self, action: #selector(enterClicked))
            enter.bezelStyle = .inline
            enter.font = NSFont.systemFont(ofSize: 11)
            enter.toolTip = L.t("dictationEnterTip")
            enterLabel = enter
            // 2.2.14 W945: "Anmelden" (bold) + "Neuen Link holen", shown only in the state dictationSignIn.
            let signIn = NSButton(title: L.t("dictationSignInButton"), target: self, action: #selector(signInClicked))
            signIn.bezelStyle = .inline
            signIn.font = NSFont.boldSystemFont(ofSize: 12)
            signIn.toolTip = L.t("dictationSignInTip")
            signIn.isHidden = true
            let link = NSButton(title: L.t("dictationGetLink"), target: self, action: #selector(linkClicked))
            link.bezelStyle = .inline
            link.font = NSFont.systemFont(ofSize: 12)
            link.toolTip = L.t("dictationGetLinkTip")
            link.isHidden = true
            signInButton = signIn
            linkButton = link
            let stack = NSStackView(views: [dot, text, enter, signIn, link, off])
            stack.orientation = .horizontal
            stack.spacing = 6
            stack.edgeInsets = NSEdgeInsets(top: 6, left: 10, bottom: 6, right: 10)
            p.contentView = stack
            panel = p
            label = text
            dotField = dot
        }
        label?.stringValue = L.t(key)
        dotField?.textColor = DictationController.dotColor(for: key)
        let needSignIn = (key == "dictationSignIn")
        signInButton?.isHidden = !needSignIn
        linkButton?.isHidden = !needSignIn
        enterLabel?.isHidden = needSignIn
        updateEnterLabel()
        if let p = panel, let screen = NSScreen.main {
            p.setContentSize(p.contentView?.fittingSize ?? NSSize(width: 320, height: 34))
            let frame = screen.visibleFrame
            p.setFrameOrigin(NSPoint(x: frame.maxX - p.frame.width - 12, y: frame.minY + 12))
            p.orderFrontRegardless()
        }
    }

    @objc private func turnOff() {
        enabled = false
        stop()
        changed?()
    }

    @objc private func signInClicked() { signInRequested?() }
    @objc private func linkClicked() { linkRequested?() }

    /// 2.2.14 W945: the Ask Inky page of the person's own Red Ink server (https only, never loopback), else nil.
    static func downloadPageURL(_ helperUrl: String) -> URL? {
        let raw = helperUrl.trimmingCharacters(in: .whitespacesAndNewlines)
        guard let comps = URLComponents(string: raw), comps.scheme?.lowercased() == "https",
              let host = comps.host, !host.isEmpty, host != "localhost", !host.hasPrefix("127."), host != "::1" else { return nil }
        var page = URLComponents()
        page.scheme = "https"
        page.host = host
        page.port = comps.port
        page.path = "/inky/apps/askinky"
        return page.url
    }
}

// MARK: - 2.2.15 W951 (P18V43 audit P43-P010): dictation self-test
// build-mac.sh runs "AskInky --dictation-selftest" right after compiling (the build stops when a check fails). No
// window, no real keystroke, no network: a fake keyboard behind the REAL run()/typer/controller rules. Text lands in the
// field that has the focus at each step, so a rest typed into the wrong window is visible.
enum DictationSelfTest {
    final class Fields {
        var focus = "100:200:0"
        var typed: [String: [UInt16]] = [:]
        var paused = ""
        var sleepsUntilSwitch = -1        // during a pause: after this many sleeps the focus moves, the pause ends
        var switchTo = ""
        var switchAfterSteps = -1         // after this many steps the focus moves to switchTo
        var pauseAfterSteps = -1          // after this many steps a modifier is held (and not released)
        var personInput = false           // round 3: the person clicked or pressed a key since our last keystroke
        var steps = 0
        var chords: [String] = []         // 2.2.17 W978: chords posted (line breaks also go into the field)
        var lineKind = "soft"             // 2.2.17 W978 r2: kind of line break the fake field takes

        func field(_ name: String) -> String { return String(decoding: typed[name] ?? [], as: UTF16.self) }

        func emit(_ step: DictationKeys.Step) {
            let target = DictationKeys.fieldOf(focus)
            var units = typed[target] ?? []
            switch step {
            case .delete(let n): for _ in 0..<n where !units.isEmpty { units.removeLast() }
            case .returnKey: units.append(10)
            case .text(let chunk): units.append(contentsOf: chunk)
            case .chord(let name):
                chords.append(name)
                if name == "enter" || name == "softBreak" || name == "cellBreak" { units.append(10) }
            }
            typed[target] = units
            steps += 1
            if switchAfterSteps >= 0 && steps >= switchAfterSteps { focus = switchTo; switchAfterSteps = -1 }
            if pauseAfterSteps >= 0 && steps >= pauseAfterSteps { paused = "modifier"; pauseAfterSteps = -1 }
        }

        func sleep(_ ms: Int) {
            if sleepsUntilSwitch > 0 {
                sleepsUntilSwitch -= 1
                if sleepsUntilSwitch == 0 { focus = switchTo; paused = "" }
            }
        }

        func post(_ plan: DictationPlan, _ stop: @escaping () -> Bool, _ focusNow: @escaping () -> String) -> DictationPostResult {
            return DictationKeys.run(plan, stopRequested: stop, focusNow: focusNow, pauseNow: { self.paused },
                                     sleepMs: { self.sleep($0) }, emit: { self.emit($0) })
        }

        func send(_ plan: DictationPlan) -> DictationPostResult { return post(plan, { false }, { self.focus }) }

        func controller() -> DictationController {
            let c = DictationController()
            c.autoRetry = false
            c.postKeys = { plan, stop, focusNow in self.post(plan, stop, focusNow) }
            c.focusNow = { self.focus }
            c.pausedNow = { !self.paused.isEmpty }
            c.personInputSinceTyping = { self.personInput }
            c.lineBreakNow = { self.lineKind }
            return c
        }
    }

    static func plan(_ text: String, _ focus: String) -> DictationPlan {
        return DictationTyper().plan(session: "s", seg: 1, text: text, isFinal: false, window: focus, enter: false)
    }

    static func run() -> Int32 {
        var passed = 0, failed = 0
        func check(_ name: String, _ ok: Bool) {
            if ok { passed += 1; print("PASS " + name) } else { failed += 1; print("FAIL " + name) }
        }
        let long1 = String(repeating: "a", count: 40) + String(repeating: "b", count: 40) + String(repeating: "c", count: 20)
        let first20 = String(repeating: "a", count: 20)
        // P010 run(): text chunk after a window change (no modifier, e.g. a click into another app)
        let f1 = Fields(); f1.switchAfterSteps = 1; f1.switchTo = "300:400:0"
        let r1 = f1.send(plan(long1, "100:200:0"))
        check("w951 P010: text chunks stop at a window change (first chunk only, nothing in the new window)",
              !r1.complete && r1.reason == "focus" && r1.unitsDone == 20 && f1.field("100:200") == first20 && f1.field("300:400").isEmpty)
        let f2 = Fields(); f2.switchAfterSteps = 1; f2.switchTo = "100:201:0"
        let r2 = f2.send(plan(long1, "100:200:0"))
        check("w951 P010: other focused element of the same app = other field", r2.reason == "focus" && f2.field("100:201").isEmpty)
        let f3 = Fields(); f3.paused = "modifier"; f3.sleepsUntilSwitch = 3; f3.switchTo = "300:400:0"
        let r3 = f3.send(plan("geheimer Text", "100:200:0"))
        check("w951 P010: Cmd+Tab before the first chunk: after the pause nothing goes to the new window",
              r3.reason == "focus" && r3.unitsDone == 0 && f3.steps == 0 && f3.field("300:400").isEmpty)
        let f4 = Fields(); f4.switchAfterSteps = 1; f4.switchTo = "100:200:7"
        let r4 = f4.send(plan(long1, "100:200:0"))
        check("w951 P010: same field after a click of the person -> text continues", r4.complete && f4.field("100:200") == long1)
        let f5 = Fields(); f5.focus = "100:200:3"
        var p5 = DictationPlan(); p5.seg = 1; p5.backspaces = 2; p5.nextWindow = "100:200:0"
        let r5 = f5.send(p5)
        check("w951 P010: Delete after a click of the person = 'input', nothing deleted", r5.reason == "input" && r5.backspacesDone == 0 && f5.steps == 0)
        // P010 typer: rest of a started segment dropped, later updates skipped, next segment follows the cursor
        var t = DictationTyper()
        t.commit(t.plan(session: "s", seg: 1, text: "Sehr geehrte", isFinal: false, window: "100:200:0", enter: false))
        let d1 = t.plan(session: "s", seg: 1, text: "Sehr geehrte Frau", isFinal: false, window: "300:400:1", enter: false)
        t.commit(d1)
        let d2 = t.plan(session: "s", seg: 1, text: "Sehr geehrte Frau Muster", isFinal: true, window: "300:400:1", enter: false)
        let d3 = t.plan(session: "s", seg: 2, text: "Weiter", isFinal: false, window: "300:400:1", enter: false)
        check("w951 P010 typer: field change mid-segment -> rest dropped, later update skipped, next segment follows the cursor",
              d1.dropped && d1.text.isEmpty && d1.backspaces == 0 && d2.seg < 0 && !d3.dropped && String(decoding: d3.text, as: UTF16.self) == "Weiter")
        var u = DictationTyper()
        u.commit(u.plan(session: "s", seg: 1, text: "", isFinal: false, window: "100:200:0", enter: false))
        let u1 = u.plan(session: "s", seg: 1, text: "Hallo", isFinal: false, window: "300:400:0", enter: false)
        check("w951 P010 typer: nothing typed yet -> the segment follows the cursor", !u1.dropped && String(decoding: u1.text, as: UTF16.self) == "Hallo")
        // P010 controller: window change in the middle of a long interim segment, more updates, then segment 2
        let f7 = Fields(); f7.switchAfterSteps = 1; f7.switchTo = "300:400:0"
        let c7 = f7.controller()
        c7.receiveForTest(session: "w7", seg: 1, text: long1, isFinal: false)
        c7.receiveForTest(session: "w7", seg: 1, text: long1 + " und mehr", isFinal: false)
        c7.receiveForTest(session: "w7", seg: 1, text: long1 + " und mehr.", isFinal: true)
        let inNew7 = f7.field("300:400")
        c7.receiveForTest(session: "w7", seg: 2, text: "Zweiter Satz.", isFinal: true)
        check("w951 P010 controller: rest of the started segment never typed in the new window, hint once",
              inNew7.isEmpty && f7.field("100:200") == first20 && c7.restDroppedCount == 1 && c7.pendingCount == 0)
        check("w951 P010 controller: the next segment follows the cursor",
              f7.field("300:400") == "Zweiter Satz." && f7.field("100:200") == first20)
        // waiting rest after a held modifier, window changes meanwhile -> dropped on retry, later update skipped, hint
        let f8 = Fields(); f8.pauseAfterSteps = 1
        let c8 = f8.controller()
        c8.receiveForTest(session: "w8", seg: 1, text: long1, isFinal: false)
        let waiting8 = c8.pendingCount == 1
        f8.focus = "300:400:2"; f8.paused = ""
        c8.retryForTest()
        c8.receiveForTest(session: "w8", seg: 1, text: long1 + "!", isFinal: true)
        check("w951 P010 controller: waiting rest + window change -> dropped, later update skipped, hint",
              waiting8 && c8.pendingCount == 0 && f8.field("300:400").isEmpty && c8.restDroppedCount == 1)
        // nothing typed yet when the window changes (own window in front) -> follows the cursor, no hint
        let f9 = Fields(); f9.paused = "ownwindow"
        let c9 = f9.controller()
        c9.receiveForTest(session: "w9", seg: 1, text: "Neuer Satz.", isFinal: true)
        f9.focus = "300:400:0"; f9.paused = ""
        c9.retryForTest()
        check("w951 P010 controller: nothing typed yet -> the segment follows the cursor",
              f9.field("300:400") == "Neuer Satz." && f9.field("100:200").isEmpty && c9.restDroppedCount == 0)
        // round 2 (check-ASKDICT F2/F3/F4/F5)
        var g2 = DictationTyper()
        g2.commit(g2.plan(session: "s", seg: 1, text: "Hello word", isFinal: false, window: "100:200:0", enter: false))
        let pg2 = g2.plan(session: "s", seg: 1, text: "Hello world", isFinal: true, window: "100:200:1", enter: false)
        check("w951 F2 typer: correction inside protected text after a click -> nothing typed", pg2.backspaces == 0 && pg2.text.isEmpty)
        let fc1 = Fields()
        let cc1 = fc1.controller()
        cc1.receiveForTest(session: "c1", seg: 1, text: "Hello word", isFinal: false)
        cc1.postKeys = { plan, stop, focusNow in fc1.focus = "100:200:1"; return fc1.post(plan, stop, focusNow) }
        cc1.receiveForTest(session: "c1", seg: 1, text: "Hello world", isFinal: true)
        cc1.retryForTest()
        check("w951 F2 controller: 'input' stop + retry -> 'Hello word', never 'Hello wordd'", fc1.field("100:200") == "Hello word" && cc1.pendingCount == 0)
        let fc6 = Fields()
        let cc6 = fc6.controller()
        let wrong = "Hallo " + String(repeating: "x", count: 25)
        cc6.receiveForTest(session: "c6", seg: 1, text: wrong, isFinal: false)
        fc6.pauseAfterSteps = fc6.steps + 1           // a modifier is held after the first Delete chunk (20 of 25)
        cc6.receiveForTest(session: "c6", seg: 1, text: "Hallo Welt", isFinal: true)
        let mid6 = fc6.field("100:200")
        fc6.paused = ""
        cc6.retryForTest()
        check("w951 F3 controller: modifier stop mid-Delete, retry finishes exactly", mid6 == "Hallo xxxxx" && fc6.field("100:200") == "Hallo Welt" && cc6.pendingCount == 0)
        // N1 (round 3): a failed AX read reuses the last element only within 1 s, same window, without person input
        let t0 = Date()
        let good = DictationKeys.stableElement(pid: 4242, element: "77", window: 9, now: t0, personInputSinceGood: false)
        let reuse = DictationKeys.stableElement(pid: 4242, element: "0", window: 9, now: t0.addingTimeInterval(0.5), personInputSinceGood: false)
        let afterKey = DictationKeys.stableElement(pid: 4242, element: "0", window: 9, now: t0.addingTimeInterval(0.5), personInputSinceGood: true)
        let otherWindow = DictationKeys.stableElement(pid: 4242, element: "0", window: 10, now: t0.addingTimeInterval(0.5), personInputSinceGood: false)
        let tooOld = DictationKeys.stableElement(pid: 4242, element: "0", window: 9, now: t0.addingTimeInterval(1.5), personInputSinceGood: false)
        let otherApp = DictationKeys.stableElement(pid: 4343, element: "0", window: 9, now: t0.addingTimeInterval(0.5), personInputSinceGood: false)
        check("w951 N1: failed AX read -> last element only within 1 s, same app + window, no click/key; else fail-closed",
              good == "77" && reuse == "77" && afterKey == "0" && otherWindow == "0" && tooOld == "0" && otherApp == "0")
        // N1 controller: AX fails after a Cmd+` in the same app (element "0") -> the rest of the sentence is dropped
        let fn1 = Fields(); fn1.switchAfterSteps = 1; fn1.switchTo = "100:0:0"
        let cn1 = fn1.controller()
        cn1.receiveForTest(session: "n1", seg: 1, text: long1, isFinal: false)
        check("w951 N1 controller: unreadable field after a switch -> rest not typed, hint",
              fn1.field("100:200") == first20 && fn1.field("100:0").isEmpty && cn1.restDroppedCount == 1)
        // N2 (round 3): the person pressed a key during the modifier pause -> retry deletes nothing of it
        let fn2 = Fields()
        let cn2 = fn2.controller()
        cn2.receiveForTest(session: "n2", seg: 1, text: wrong, isFinal: false)
        fn2.pauseAfterSteps = fn2.steps + 1
        fn2.personInput = true                        // e.g. Option+G / Cmd+V while the dictation waited
        cn2.receiveForTest(session: "n2", seg: 1, text: "Hallo Welt", isFinal: true)
        fn2.paused = ""
        let deletesBefore = fn2.steps
        cn2.retryForTest()
        check("w951 N2 controller: key press during the pause protects the text, no further Delete",
              fn2.field("100:200") == "Hallo xxxxx" && fn2.steps == deletesBefore && cn2.pendingCount == 0)
        // N3 (round 4): the person types AFTER the stop (no input at stop time) -> the retry deletes nothing of it
        let fn3 = Fields()
        let cn3 = fn3.controller()
        cn3.receiveForTest(session: "n3", seg: 1, text: wrong, isFinal: false)
        fn3.pauseAfterSteps = fn3.steps + 1
        cn3.receiveForTest(session: "n3", seg: 1, text: "Hallo Welt", isFinal: true)
        let stopped3 = fn3.field("100:200") == "Hallo xxxxx" && cn3.pendingCount == 1
        fn3.typed["100:200", default: []].append(contentsOf: Array("\u{00A9}".utf16))   // Option+G typed by the person
        fn3.focus = "100:200:1"                       // focusKey counts that key press (input counter moves)
        fn3.paused = ""
        cn3.retryForTest()
        check("w951 N3 controller: key press after the stop, before the retry -> nothing of it deleted",
              stopped3 && fn3.field("100:200") == "Hallo xxxxx\u{00A9}" && cn3.pendingCount == 0)
        check("w951: field = app + focused element", DictationKeys.fieldOf("1:2:3") == "1:2")
        // ---- 2.2.18 W985 (DARO UID 2390): a hint is a quiet line, the same one at most once a minute; info hints of
        // the app do not float while the dictation is off-limits (no panel is created here, pure rules only).
        let noticeTime = Date(timeIntervalSince1970: 1_000_000)
        check("w985: first hint allowed, same hint after 10 s not, after 60 s again",
              DictationController.noticeAllowed(last: nil, now: noticeTime) &&
              !DictationController.noticeAllowed(last: noticeTime, now: noticeTime.addingTimeInterval(10)) &&
              DictationController.noticeAllowed(last: noticeTime, now: noticeTime.addingTimeInterval(DictationController.noticeRepeat)))
        check("w985: info hint not taken over while the dictation is off (normal floating hint then)",
              DictationController().showInfoHint("x") == false)
        // ---- 2.2.17 W978 (ops-v1): fixed chords, steps through the controller, safety (no real key: fake fields)
        check("w978 keys: soft break = Shift+Return, Enter = Return",
              DictationKeys.chordSpec("softBreak").map { $0.code == kVK_Return && $0.flags.contains(.maskShift) } == true &&
              DictationKeys.chordSpec("enter").map { $0.code == kVK_Return && $0.flags.isEmpty } == true)
        check("w978 keys: word moves = Option+arrows, line start/end = Cmd+arrows, select = Shift+Left",
              DictationKeys.chordSpec("wordLeft").map { $0.code == kVK_LeftArrow && $0.flags.contains(.maskAlternate) } == true &&
              DictationKeys.chordSpec("wordRight").map { $0.code == kVK_RightArrow && $0.flags.contains(.maskAlternate) } == true &&
              DictationKeys.chordSpec("lineStart").map { $0.code == kVK_LeftArrow && $0.flags.contains(.maskCommand) } == true &&
              DictationKeys.chordSpec("lineEnd").map { $0.code == kVK_RightArrow && $0.flags.contains(.maskCommand) } == true &&
              DictationKeys.chordSpec("selectLeft").map { $0.code == kVK_LeftArrow && $0.flags.contains(.maskShift) } == true)
        check("w978 keys: unknown chord -> no key", DictationKeys.chordSpec("sendMail") == nil)
        func tx(_ v: String) -> [String: Any] { return ["t": "text", "v": v] }
        func op(_ name: String, _ n: Int = 1) -> [String: Any] { return ["t": "op", "op": name, "n": n] }
        let fo1 = Fields()
        let co1 = fo1.controller()
        co1.stepsForTest(session: "o1", seg: 1, raw: [tx("Besten Dank"), op("newLine"), tx("Wir melden uns.")])
        check("w978 newLine: soft line break without 'Enter sends'", fo1.field("100:200") == "Besten Dank\nWir melden uns." && fo1.chords == ["softBreak"])
        let fo2 = Fields()
        let co2 = fo2.controller()
        co2.stepsForTest(session: "o2", seg: 1, raw: [tx("Hallo schöne neue Welt."), op("deleteLastWord", 2)])
        check("w978 deleteLastWord n=2 (the space in front stays)", fo2.field("100:200") == "Hallo schöne ")
        let fo3 = Fields()
        let co3 = fo3.controller()
        co3.stepsForTest(session: "o3", seg: 1, raw: [tx("wir treffen müller."), op("capitalizeLastWord")])
        check("w978 capitalizeLastWord keeps the punctuation", fo3.field("100:200") == "wir treffen Müller.")
        let fo4 = Fields()
        let co4 = fo4.controller()
        co4.stepsForTest(session: "o4", seg: 1, raw: [tx("Mein Text")])
        fo4.personInput = true
        co4.stepsForTest(session: "o4", seg: 2, raw: [op("deleteLastWord"), op("undoLast")])
        check("w978 safety: input of the person since our last key -> nothing deleted", fo4.field("100:200") == "Mein Text")
        let fo5 = Fields()
        fo5.typed["100:200"] = Array("Fremder Text".utf16)
        let co5 = fo5.controller()
        co5.stepsForTest(session: "o5", seg: 1, raw: [op("deleteLastWord"), op("selectLastWord")])
        check("w978 safety: text we did not type is never deleted or selected", fo5.field("100:200") == "Fremder Text" && fo5.chords.isEmpty)
        let fo6 = Fields()
        let co6 = fo6.controller()
        co6.stepsForTest(session: "o6", seg: 1, raw: [tx("eins zwei"), op("cursorWordLeft", 2), op("deleteLastWord")])
        check("w978 cursor move: two Option+Left, the delete after it is skipped", fo6.chords == ["wordLeft", "wordLeft"] && fo6.field("100:200") == "eins zwei")
        check("w978 last sentence length (the space in front stays)", DictationOps.lastSentencesLength(Array("A b. C d!".utf16), 1) == 4)
        // ---- round 2 (check-askinky-ops.md)
        let fr1 = Fields()
        let cr1 = fr1.controller()
        cr1.stepsForTest(session: "r1", seg: 1, raw: [tx("eins zwei")])
        fr1.focus = "100:200:1"                       // the person clicked into the field
        cr1.stepsForTest(session: "r1", seg: 2, raw: [tx("drei"), op("deleteLastWord", 2)])
        check("w978 r2 S1-1 REPRO1: after a click, text + delete only remove the new text", fr1.field("100:200") == "eins zwei")
        let fr2 = Fields(); fr2.switchAfterSteps = 1; fr2.switchTo = "100:200:5"
        let cr2 = fr2.controller()
        cr2.stepsForTest(session: "r2", seg: 1, raw: [tx("eins zwei"), op("deleteLastWord", 2)])
        check("w978 r2 S1-1 REPRO2: click while a text step goes out -> the later delete removes nothing", fr2.field("100:200") == "eins zwei")
        let fr3 = Fields()
        let cr3 = fr3.controller()
        cr3.stepsForTest(session: "r3", seg: 1, raw: [tx("alpha beta")])
        cr3.receiveForTest(session: "r3", seg: 2, text: "gamma delta", isFinal: true)
        cr3.stepsForTest(session: "r3", seg: 3, raw: [op("capitalizeLastWord")])
        check("w978 r2 S3-2 REPRO3: a plain segment resets the bookkeeping", fr3.field("100:200") == "alpha beta gamma delta")
        check("w978 r2 S3-3 REPRO4: line breaks inside text count toward the limits",
              DictationOps.steps(from: [tx(Array(repeating: "x", count: 61).joined(separator: "\n"))]) == nil)
        let fr5 = Fields(); fr5.lineKind = "space"
        let cr5 = fr5.controller()
        cr5.stepsForTest(session: "r5", seg: 1, raw: [tx("Hallo"), op("newLine", 3), tx("Welt")])
        check("w978 r2 S2-1: terminal / single-line / unknown field -> one space, no chord", fr5.field("100:200") == "Hallo Welt" && fr5.chords.isEmpty)
        let fr6 = Fields(); fr6.lineKind = "cell"
        let cr6 = fr6.controller()
        cr6.stepsForTest(session: "r6", seg: 1, raw: [tx("Zeile 1"), op("newLine"), tx("Zeile 2")])
        check("w978 r2 S2-1: Excel cell -> Control+Option+Return", fr6.chords == ["cellBreak"] && fr6.field("100:200") == "Zeile 1\nZeile 2")
        check("w978 r2 keys: cell break flags", DictationKeys.chordSpec("cellBreak").map { $0.code == kVK_Return && $0.flags.contains(.maskControl) && $0.flags.contains(.maskAlternate) } == true)
        check("w978 r2 field kind: terminals space, Excel cell, text area / web area soft, text field / search / unknown space",
              DictationKeys.lineBreakKind(bundle: "com.apple.Terminal", role: "AXTextArea") == "space" &&
              DictationKeys.lineBreakKind(bundle: "com.microsoft.Excel", role: "AXTextField") == "cell" &&
              DictationKeys.lineBreakKind(bundle: "com.apple.TextEdit", role: "AXTextArea") == "soft" &&
              DictationKeys.lineBreakKind(bundle: "com.google.Chrome", role: "AXWebArea") == "soft" &&
              DictationKeys.lineBreakKind(bundle: "com.google.Chrome", role: "AXTextField") == "space" &&
              DictationKeys.lineBreakKind(bundle: "com.apple.Safari", role: "AXSearchField") == "space" &&
              DictationKeys.lineBreakKind(bundle: "x.y", role: "") == "space")
        let fr8 = Fields()
        let cr8 = fr8.controller()
        cr8.stepsForTest(session: "r8", seg: 1, raw: [tx("Pfeil -> rechts"), op("deleteLastWord", 2), op("selectLastSentence")])
        check("w978 r2 S3-1: AutoCorrect sequence -> delete and select skipped", fr8.field("100:200") == "Pfeil -> rechts" && fr8.chords.isEmpty)
        check("w978 r2 S3-1: unsure ranges", DictationOps.isUnsure(Array("👍🏽".utf16)) && DictationOps.isUnsure(Array("e\u{301}".utf16)) &&
              !DictationOps.isUnsure(Array("l'école".utf16)))
        let fr9 = Fields()
        let cr9 = fr9.controller()
        cr9.stepsForTest(session: "r9", seg: 1, raw: [tx("Cafe\u{301}")])
        check("w978 r2 S3-1: NFC before typing (4 UTF-16 units, precomposed e acute)", fr9.typed["100:200"] == Array("Caf\u{E9}".utf16) && fr9.typed["100:200"]?.count == 4)
        // ---- 2.2.22 W1056
        // P44-P001, check round 8: the one rule of "Replace" (no app, no clipboard)
        let placeA = CFRange(location: 3, length: 4), placeB = CFRange(location: 9, length: 4), nothing = CFRange(location: 0, length: 0)
        func mark(_ range: CFRange?, _ value: String = "Wort", field: Bool = true) -> ReplaceRule.Reading {
            return ReplaceRule.Reading(field: field, inCell: false, range: range, text: value)
        }
        func cell(_ value: String = "alt\r\n") -> ReplaceRule.Reading {
            return ReplaceRule.Reading(field: true, inCell: true, range: nil, text: value)
        }
        func rule(_ before: ReplaceRule.Reading, _ now: ReplaceRule.Reading, _ wanted: ReplaceRule.Verdict, _ answer: String = "neu", sameField: Bool = true, visited: Bool = false) -> Bool {
            return ReplaceRule.decide(before: before, now: now, sameField: sameField, visited: visited, answer: answer) == wanted
        }
        check("rule: offered only for a selected text whose place the app names", ReplaceRule.offers(mark(placeA), trusted: true) && !ReplaceRule.offers(nil, trusted: true) &&
              !ReplaceRule.offers(mark(placeA, ""), trusted: true) && !ReplaceRule.offers(mark(nil), trusted: true) && !ReplaceRule.offers(mark(placeA, field: false), trusted: true))
        check("rule E1: text only from the copy command, app says nothing is selected -> not offered, never written", !ReplaceRule.offers(mark(nothing), trusted: true) &&
              rule(mark(nothing), mark(nothing), .unproven) && rule(mark(placeA), mark(nothing), .unproven) && rule(mark(nothing), mark(placeA), .unproven))
        check("rule: without the permission the button stays (it copies and names the menu entry)", ReplaceRule.offers(mark(nil, ""), trusted: false) && !ReplaceRule.offers(nil, trusted: false))
        check("rule: same field, place and text -> written", rule(mark(placeA), mark(placeA), .write) && rule(mark(placeA, "a\r\nb"), mark(placeA, "a\nb"), .write))
        check("rule: other field, place or text -> not", rule(mark(placeA), mark(placeA), .changed, sameField: false) && rule(mark(placeA), mark(placeB), .changed) &&
              rule(mark(placeA), mark(placeA, "Wor"), .changed) && rule(mark(placeA), mark(placeA, ""), .changed))
        var single = mark(CFRange(location: 0, length: 4))
        single.alone = true
        check("rule: nothing beside the selection -> offered; written only when nobody was in the app again", ReplaceRule.offers(single, trusted: true) && rule(single, single, .write) &&
              rule(single, single, .visited, visited: true) && rule(mark(placeA), mark(placeA), .write, visited: true) && rule(cell(), cell(), .write, visited: true))
        // Looks at 0.1, 0.2, ... seconds after the reading began: 5 = the source, 9 = Ask Inky, 7 = another app, nil = no app named.
        func chain(_ looks: [pid_t?], step: TimeInterval = 0.1, ownActive: Bool? = nil, pressed: TimeInterval = -1) -> FrontChain {
            var c = FrontChain(source: 5, own: 9, now: 0)
            var at: TimeInterval = 0
            for front in looks {
                at += step
                c.see(front, ownActive: ownActive ?? (front == 9), lastPress: pressed <= at ? pressed : -1, before: at, after: at)
            }
            return c
        }
        check("watch: only an unbroken chain without the source app is the proof", chain([5, 9, 7, 9]).proves(now: 0.6, lastPress: -1) && !chain([9, 5, 9]).proves(now: 0.4, lastPress: -1) &&
              !chain([9, 9, 9], step: 0.4).proves(now: 1.3, lastPress: -1) && !chain([9]).proves(now: 0.5, lastPress: -1))
        check("watch: Ask Inky never in front, no app named or a contradiction -> no proof", !chain([]).proves(now: 0.1, lastPress: -1) && !chain([7]).proves(now: 0.2, lastPress: -1) &&
              !chain([9, nil, nil, nil, nil, 9]).proves(now: 0.6, lastPress: -1) && !chain([9, 9], ownActive: false).proves(now: 0.2, lastPress: -1))
        check("watch: a slow reading is no gap, a press during it is a visit; typing in Ask Inky is none", chain([5, 5, 9], step: 0.8).proves(now: 2.5, lastPress: -1) &&
              !chain([5, 5, 9, 9], pressed: 0.15).proves(now: 0.4, lastPress: 0.15) && chain([5, 9, 9, 9], pressed: 0.3).proves(now: 0.4, lastPress: 0.3))
        var write = chain([5, 9, 9])
        write.write(now: 0.35)
        write.see(5, ownActive: false, lastPress: 0.34, before: 2, after: 2)
        check("watch: our own step to write: the app in front is no visit, a press is", write.proves(now: 3, lastPress: 0.34) && !write.proves(now: 3, lastPress: 0.5))
        write.goOn(now: 3)
        write.see(9, ownActive: true, lastPress: 0.34, before: 3.1, after: 3.1)
        check("watch: nothing was written -> the chain goes on", write.proves(now: 3.2, lastPress: 3.15))
        let atStart = CFRange(location: 0, length: 4)
        check("rule: alone = the field holds nothing else; content not told and selected from the start = perhaps alone", ReplaceRule.standsAlone("Wort", range: atStart, whole: "Wort\n") &&
              !ReplaceRule.standsAlone("Wort", range: atStart, whole: "Wort und mehr") && ReplaceRule.standsAlone("Wort", range: atStart, whole: nil) && !ReplaceRule.standsAlone("Wort", range: placeA, whole: nil) &&
              ReplaceRule.standsAlone("", range: atStart, whole: "Wort und mehr") && !ReplaceRule.standsAlone("", range: placeA, whole: "Wort"))
        check("rule: the reason names the cause", ReplaceRule.missingText(mark(placeA, "")) == "replaceNoText" && ReplaceRule.missingText(mark(nil)) == "replaceNotHere" &&
              ReplaceRule.missingText(nil, placeLost: true) == "replacePlaceLost")
        check("rule: no reason when nothing was selected", ReplaceRule.missingText(nil).isEmpty && ReplaceRule.missingText(mark(nothing, "")).isEmpty && ReplaceRule.missingText(mark(nil, "")).isEmpty)
        check("rule: place no longer told -> own message", rule(mark(placeA), mark(nil), .unproven))
        check("rule E2: one cell takes one line", rule(cell(), cell(), .write) && rule(cell(), cell(), .write, "neu\n") && rule(cell(), cell(), .cells, "neu\nmehr") &&
              rule(cell(), cell(), .cells, "neu\tmehr") && rule(cell(), cell(), .changed, sameField: false))
        let several = ["a\nb\nc\n", "a\tb\n", "a\n\n", "\t\n"]
        check("rule E2: several cells -> never written", several.allSatisfy { rule(cell($0), cell($0), .cells) && rule(cell($0), cell($0), .cells, "1\n2\n3") })
        check("rule: an empty cell is one cell; line breaks, tabs and marks inside are no further cells", ReplaceRule.isOneCell("\n") && ReplaceRule.isOneCell("\"a \"\"b\"\"\nc\"\n") &&
              ReplaceRule.isOneCell("\"a\tb\"\n") && !ReplaceRule.isOneCell("\"a\"\n\"b\"\n"))
        check("rule: app tells line breaks at the end -> they stay in the document", ReplaceRule.leavesBreaks(mark(placeA, "Wort\r"), told: true) && !ReplaceRule.leavesBreaks(mark(placeA), told: true) &&
              !ReplaceRule.leavesBreaks(cell(), told: true) && ReplaceRule.textFor(mark(placeA, "Wort\r"), leaves: true, answer: "neu\n") == "neu")
        check("rule: only the copied text has them -> added to the answer, none otherwise", ReplaceRule.textFor(mark(placeA, "Wort\r"), leaves: false, answer: "neu") == "neu\n" &&
              ReplaceRule.textFor(mark(placeA, "Wort\n"), leaves: false, answer: "neu\n") == "neu\n" && ReplaceRule.textFor(mark(placeA), leaves: false, answer: "neu") == "neu" &&
              ReplaceRule.textFor(cell(), leaves: false, answer: "neu\n") == "neu")
        let keptFile = FileManager.default.temporaryDirectory.appendingPathComponent("askinky-selftest-\(ProcessInfo.processInfo.processIdentifier).json")
        let keptAsk = KeptRun(question: "größer?", text: "a", choice: "m|", runId: "r1", threadId: "t1", conversationId: "c1")
        let keptAskBack = KeptRun(stored: keptAsk.stored)
        check("w1040 BUG-19211: a kept question comes back whole", keptAskBack?.stored == keptAsk.stored && KeptRun(stored: ["question": "x"]) == nil)
        check("w1040 BUG-19211: only the same question fits", keptAsk.fits(question: "größer?", text: "a", choice: "m|")
            && !keptAsk.fits(question: "größer", text: "a", choice: "m|") && !keptAsk.fits(question: "größer?", text: "b", choice: "m|") && !keptAsk.fits(question: "größer?", text: "a", choice: "n|"))
        let keptOnce = KeptSession.save(["question": "größer?", "answer": "ja"], to: keptFile)
        let keptMode = (try? FileManager.default.attributesOfItem(atPath: keptFile.path)[.posixPermissions]) as? Int
        let keptBack = KeptSession.take(keptFile)
        let keptContent: [String: String] = keptBack ?? [:]
        let keptSame: Bool = keptContent["question"] == "größer?" && keptContent["answer"] == "ja" && keptContent.count == 2
        let keptPrivate: Bool = keptMode == 0o600
        let keptGone: Bool = KeptSession.take(keptFile) == nil
        check("w1040 r5 U1: question and answer come back once, the file is for this person only", keptOnce && keptSame && keptPrivate && keptGone)
        let keptFirst: Bool = KeptSession.save(["question": "eins"], to: keptFile)
        let keptSecond: Bool = KeptSession.save(["question": "zwei"], to: keptFile)
        let keptNew: Bool = KeptSession.take(keptFile)?["question"] == "zwei"
        check("w1040 r6 N3: a second saving replaces the first", keptFirst && keptSecond && keptNew)
        let keptAgain: Bool = KeptSession.save(["question": "alt"], to: keptFile)
        try? FileManager.default.setAttributes([.modificationDate: Date().addingTimeInterval(-90000)], ofItemAtPath: keptFile.path)
        let keptOld: Bool = KeptSession.take(keptFile) == nil
        check("w1040 r6 N1: older than one day -> not shown", keptAgain && keptOld)
        check("w1040 r5 U1: nothing to keep -> no file", KeptSession.save(["question": ""], to: keptFile) && KeptSession.take(keptFile) == nil)
        let fd2 = Fields(); fd2.paused = "modifier"
        let cd2 = fd2.controller()
        cd2.lineForTest(["session": "d2a", "segments": [["seg": 1, "text": "Eins.", "final": true] as [String: Any]]])
        cd2.lineForTest(["session": "d2b", "reset": true, "segments": [["seg": 1, "text": "Zwei.", "final": true] as [String: Any], ["seg": 2, "text": "drei", "final": false] as [String: Any]]])
        cd2.tellWaitingLost()
        check("w1040 r5 D2: core ends -> both finished sentences are told, the unfinished one is not", cd2.restLostCount == 2)
        // P44-P003
        check("w1056 P003: known field stays the same after an input, unnamed field only without one",
              DictationKeys.sameField("1:77:0", "1:77:5") && !DictationKeys.sameField("1:77:0", "1:78:0") && DictationKeys.sameField("1:0:3", "1:0:3") &&
              !DictationKeys.sameField("1:0:3", "1:0:4") && !DictationKeys.sameField("1:0:3", "1:77:3"))
        let fw1 = Fields(); fw1.focus = "100:0:0"; fw1.switchAfterSteps = 1; fw1.switchTo = "100:0:1"
        let cw1 = fw1.controller()
        cw1.receiveForTest(session: "u1", seg: 1, text: long1, isFinal: true)
        check("w1056 P003: unnamed field and the person did something -> rest not typed, hint", fw1.field("100:0") == first20 && cw1.restDroppedCount == 1)
        // P44-P040
        for reason in ["modifier", "ownwindow"] {
            let f = Fields(); f.paused = reason
            let c = f.controller()
            c.stepsForTest(session: "q", seg: 1, raw: [tx("Eins."), tx("Zwei.")])
            c.stepsForTest(session: "q", seg: 2, raw: [tx("Drei.")])
            c.stepsForTest(session: "q", seg: 1, raw: [tx("Eins."), tx("Zwei.")])
            let waits = c.pendingCount == 2 && f.steps == 0
            f.paused = ""; f.focus = "100:200:4"
            c.retryForTest()
            check("w1056 P040: steps held by \(reason) -> typed afterwards, in order, once",
                  waits && f.field("100:200") == "Eins. Zwei. Drei." && c.pendingCount == 0 && c.restLostCount == 0)
        }
        let fq2 = Fields(); fq2.pauseAfterSteps = 1
        let cq2 = fq2.controller()
        cq2.stepsForTest(session: "q2", seg: 1, raw: [tx("Hallo"), tx("Welt")])
        let midq2 = fq2.field("100:200")
        fq2.paused = ""; fq2.focus = "100:200:1"
        cq2.retryForTest()
        check("w1056 P040: pause between two steps -> second step with its space", midq2 == "Hallo" && fq2.field("100:200") == "Hallo Welt")
        let word25 = String(repeating: "x", count: 25)
        let fq3 = Fields()
        let cq3 = fq3.controller()
        cq3.stepsForTest(session: "q3", seg: 1, raw: [tx("Guten " + word25)])
        fq3.pauseAfterSteps = fq3.steps + 1
        cq3.stepsForTest(session: "q3", seg: 2, raw: [op("deleteLastWord"), tx("Abend")])
        let midq3 = fq3.field("100:200")
        fq3.paused = ""
        cq3.retryForTest()
        check("w1056 P040: half a deletion is finished before the replacement", midq3 == "Guten xxxxx" && fq3.field("100:200") == "Guten Abend")
        let fq4 = Fields()
        let cq4 = fq4.controller()
        cq4.stepsForTest(session: "q4", seg: 1, raw: [tx("Guten " + word25)])
        fq4.pauseAfterSteps = fq4.steps + 1
        cq4.stepsForTest(session: "q4", seg: 2, raw: [op("deleteLastWord"), tx("Abend")])
        fq4.paused = ""; fq4.focus = "100:200:1"
        cq4.retryForTest()
        check("w1056 P040: input of the person during half a deletion -> no further deletion, hint",
              fq4.field("100:200").hasPrefix("Guten xxxxx") && fq4.field("100:200").hasSuffix("Abend") && cq4.restLostCount == 1)
        let fq5 = Fields()
        let cq5 = fq5.controller()
        cq5.stepsForTest(session: "q5", seg: 1, raw: [tx("herr " + word25)])
        fq5.pauseAfterSteps = fq5.steps + 1
        cq5.stepsForTest(session: "q5", seg: 2, raw: [op("uppercaseLastWord")])
        fq5.paused = ""; fq5.focus = "100:200:1"
        cq5.retryForTest()
        check("w1056 P040: half a case change + input -> no character missing", fq5.field("100:200").lowercased() == "herr " + word25)
        let fq6 = Fields()
        let cq6 = fq6.controller()
        cq6.stepsForTest(session: "q6", seg: 1, raw: [tx("Eins.")])
        fq6.pauseAfterSteps = fq6.steps + 1
        cq6.stepsForTest(session: "q6", seg: 2, raw: [tx("Zwei."), tx("Drei.")])
        fq6.paused = ""; fq6.focus = "300:400:1"
        cq6.retryForTest()
        check("w1056 P040: other field during the wait -> rest never typed there, hint", fq6.field("300:400").isEmpty && cq6.restDroppedCount == 1 && cq6.pendingCount == 0)
        for (kind, lost) in [("steps", 1), ("final", 1), ("interim", 0)] {
            let f = Fields(); f.paused = "ownwindow"
            let c = f.controller()
            var time = Date(timeIntervalSince1970: 1_000)
            c.clock = { time }
            if kind == "steps" { c.stepsForTest(session: "g", seg: 1, raw: [tx("weg")]) } else { c.receiveForTest(session: "g", seg: 1, text: "weg", isFinal: kind == "final") }
            time = time.addingTimeInterval(DictationController.retryWindow + 1)
            c.retryForTest()
            check("w1056 P040: given up -> hint for \(kind) = \(lost)", c.pendingCount == 0 && c.restLostCount == lost && f.steps == 0)
        }
        let fq7 = Fields(); fq7.paused = "modifier"
        let cq7 = fq7.controller()
        cq7.lineForTest(["session": "a", "segments": [["seg": 1, "text": "Letzter Satz.", "final": true] as [String: Any]]])
        cq7.lineForTest(["reset": true])
        cq7.lineForTest(["session": "b", "segments": [["seg": 1, "text": "Neu.", "final": true] as [String: Any]]])
        let waits7 = fq7.steps == 0 && cq7.pendingCount == 1
        fq7.paused = ""
        cq7.retryForTest()
        check("w1056 P040: end of the dictation while a sentence waits -> it is typed first, then the new dictation", waits7 && fq7.field("100:200") == "Letzter Satz.Neu.")
        // P44-P031
        let emoji = String(repeating: "\u{1F600}", count: 1000)
        let fl1 = Fields()
        fl1.controller().lineForTest(["session": "l1", "segments": [["seg": 1, "text": "x", "final": true, "steps": [tx(emoji), op("newLine"), tx(emoji)]] as [String: Any]]])
        check("w1056 P031: 2000 characters outside the basic plane in two steps -> all typed", fl1.field("100:200") == emoji + "\n" + emoji)
        let fl2 = Fields()
        fl2.controller().lineForTest(["session": "l2", "segments": [["seg": 1, "text": "Worte", "final": true, "steps": [tx(emoji), tx(emoji + "x")]] as [String: Any]]])
        check("w1056 P031: 2001 -> no step, only the spoken words", fl2.field("100:200") == "Worte")
        let fl3 = Fields()
        let cl3 = fl3.controller()
        cl3.receiveForTest(session: "l3", seg: 1, text: String(repeating: "a\u{308}", count: 2000), isFinal: true)
        check("w1056 P031: a + U+0308 counts as one", fl3.typed["100:200"]?.count == 2000)
        cl3.receiveForTest(session: "l3", seg: 2, text: String(repeating: "x", count: 2001), isFinal: true)
        check("w1056 P040: a finished text beyond the limit is not dropped silently", cl3.restLostCount == 1 && fl3.typed["100:200"]?.count == 2000)
        let fl4 = Fields()
        let cl4 = fl4.controller()
        cl4.stepsForTest(session: "l4", seg: 1, raw: [tx(String(repeating: "w", count: 2000)), op("deleteLastWord")])
        check("w1056 P031: an own text of 2000 characters can be deleted", fl4.field("100:200").isEmpty)
        let ops20: [[String: Any]] = Array(repeating: op("newLine"), count: 20)
        let ops21: [[String: Any]] = Array(repeating: op("newLine"), count: 21)
        let texts41: [[String: Any]] = Array(repeating: tx("x"), count: 41)
        let taken20: Int = DictationOps.steps(from: ops20)?.count ?? -1
        let taken21: Int = DictationOps.steps(from: ops21)?.count ?? -1
        let taken41: Int = DictationOps.steps(from: texts41)?.count ?? -1
        check("w1056 P031: 20 operations are accepted, 21 are not, 41 steps are not", taken20 == 20 && taken21 == -1 && taken41 == -1)
        print("\(passed) passed, \(failed) failed")
        return failed == 0 ? 0 : 1
    }
}

// MARK: - App (menu-bar item)

@MainActor
final class AppDelegate: NSObject, NSApplicationDelegate, NSMenuDelegate {
    private let dictation = DictationController()   // W911 (2.2.11)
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
        DictationKeys.pauseTyping(2); NSApp.activate(ignoringOtherApps: true)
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
                // 2.2.22 W1056 (P44-P001): after the drag has ended; until then the dragging app does not answer.
                Task { @MainActor in self?.showQuestionWindow(selection: text, from: Selection.sourceInFront(of: text)) }
            }
            button.addSubview(drop)
        }
        provider.app = self
        if let kept = KeptSession.take(KeptSession.url) {     // W1040 round 5, U1: after an update; opens only when it was open
            let window = QuestionWindowController()
            window.restore(kept)
            questionWindow = window
        }
        // 2.2.18 W985 (DARO UID 2390): no floating hint while the dictation runs - the panel line shows it instead.
        let dictationForHints = dictation
        NotificationHint.redirect = { text in dictationForHints.showInfoHint(text) }
        // 2.2.14 W945 (BUG-14682): next steps from the dictation panel when Ask Inky is not signed in.
        dictation.signInRequested = { [weak self] in self?.runInteractive("signin") }
        dictation.linkRequested = { [weak self] in
            guard let self = self else { return }
            if let url = DictationController.downloadPageURL(self.status["helperUrl"] as? String ?? "") {
                NSWorkspace.shared.open(url)
            } else {
                self.runInteractive("signin")
            }
        }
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
        DictationKeys.pauseTyping(2); NSApp.activate(ignoringOtherApps: true)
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
                // The conversation belongs to the account that was signed in (a first sign-in keeps the question).
                let wasSignedIn = self.status["signedIn"] as? Bool ?? false
                let before = self.status["account"] as? String ?? ""
                let now = answer["account"] as? String ?? ""
                if wasSignedIn && before != now { self.questionWindow?.forgetConversation() }
                self.status = answer
                self.dictation.apply(signedIn: answer["signedIn"] as? Bool ?? false)   // W911: stops on sign-out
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
        let dictate = item(L.t("dictation"), #selector(toggleDictation))   // W911 (2.2.11)
        dictate.state = dictation.enabled ? .on : .off
        menu.addItem(dictate)
        let dictateEnter = item(L.t("dictationEnter"), #selector(toggleDictationEnter))   // W911 round 2 (S2-1)
        dictateEnter.state = dictation.enterForNewline ? .on : .off
        menu.addItem(dictateEnter)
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
        if let ready = readyUpdate {              // DARO UID 2550
            menu.addItem(item(String(format: L.t("updateMenu"), ready.version), #selector(openReadyUpdate)))
        }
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
        DictationKeys.pauseTyping(2); NSApp.activate(ignoringOtherApps: true)
        alert.runModal()
    }

    func showQuestionWindow(selection: String, from source: Selection.Source?, selectionHint: String? = nil) {
        if questionWindow == nil { questionWindow = QuestionWindowController() }
        questionWindow?.present(selection: selection, from: source, selectionHint: selectionHint)
    }

    private var readingShortcutSelection = false

    private func hotKeyPressed() {
        guard !readingShortcutSelection else { return }
        guard let front = NSWorkspace.shared.frontmostApplication,
              front.processIdentifier != ProcessInfo.processInfo.processIdentifier else {
            showQuestionWindow(selection: "", from: nil)
            return
        }
        let visit = SourceVisit(pid: front.processIdentifier)
        var source = Selection.source(of: front)          // 2.2.22 W1056 (P44-P001): field and selection at this moment
        source.visit = visit
        guard Selection.trusted else {
            showQuestionWindow(selection: "", from: source, selectionHint: L.t("shortcutNeedsAccess"))
            return
        }
        if !source.text.isEmpty && !source.inCell {       // a cell: only the copy command tells how many cells are selected
            if !source.alone { source.alone = Selection.inDoubt(source) }
            showQuestionWindow(selection: source.text, from: source)
            return
        }
        readingShortcutSelection = true
        let first = source
        Task { @MainActor in
            defer { readingShortcutSelection = false }
            var found = first
            found.text = await Selection.copySelectedText(from: front) ?? ""
            // 2.2.27: the app has not told a selection yet, but its copy command gave a text (first contact with a browser): ask again.
            for _ in 0..<5 {
                if found.text.isEmpty || found.inCell || found.range != nil { break }
                let copied = found.text
                let later = Selection.source(of: front)
                if later.range != nil || later.inCell {
                    found = later
                    found.visit = visit
                    found.text = copied
                    break
                }
                try? await Task.sleep(nanoseconds: 150_000_000)
            }
            if !found.text.isEmpty && !found.inCell && !found.alone { found.alone = Selection.inDoubt(found) }
            guard NSWorkspace.shared.frontmostApplication?.processIdentifier == front.processIdentifier else { return }
            showQuestionWindow(selection: found.text, from: found, selectionHint: L.t("shortcutNoSelection"))
        }
    }

    private func runInteractive(_ command: String) {
        DictationKeys.pauseTyping(2); NSApp.activate(ignoringOtherApps: true)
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
            } else { NotificationHint.show(L.t("screenPermission"), actionNeeded: true) }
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
                    DispatchQueue.main.async { NotificationHint.show(L.t("captureEmpty"), actionNeeded: true) }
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
    // 2.2.22 (DARO UID 2550): the automatic check never opens the question by itself.

    private var updateTimer: Timer?
    private var updateRunning = false
    private var updateDialogOpen = false
    // 2.2.22 (DARO UID 2550): found by the automatic check. The question comes only after a click on the hint or in the menu.
    private var readyUpdate: (version: String, current: String)?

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
                self.readyUpdate = nil
                if manual { self.showAlert(L.t("updateTitle"), Core.message(answer)) }
                return
            }
            self.readyUpdate = (version: version, current: answer["current"] as? String ?? "")
            if manual {
                self.openReadyUpdate()
            } else if answer["ask"] as? Bool == true {
                self.tellUpdateReady(version)
            }
        }
    }

    /// The small hint of the automatic check, at most once in 20 h for a version (the core counts, as after "Später").
    private func tellUpdateReady(_ version: String) {
        Core.run("update-later", ["version": version]) { _ in }
        if let redirect = NotificationHint.redirect, redirect(String(format: L.t("updateReadyMenu"), version)) { return }
        NotificationHint.show(String(format: L.t("updateReady"), version), actionNeeded: true, onClick: { [weak self] in self?.openReadyUpdate() })
    }

    @objc private func openReadyUpdate() {
        guard let ready = readyUpdate, !updateRunning, !updateDialogOpen else { return }
        offerUpdate(version: ready.version, current: ready.current)
    }

    // A running request is no reason not to ask: the swap waits for it (applyWhenIdle).
    private func offerUpdate(version: String, current: String) {
        updateDialogOpen = true
        let alert = NSAlert()
        alert.messageText = L.t("updateTitle")
        alert.informativeText = String(format: L.t("updateText"), version, current)
        alert.addButton(withTitle: L.t("updateNow"))
        alert.addButton(withTitle: L.t("later"))
        DictationKeys.pauseTyping(2); NSApp.activate(ignoringOtherApps: true)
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
        guard keepQuestion() else {
            updateRunning = false
            showAlert(L.t("updateTitle"), L.t("updateNotKept"))
            return
        }
        Core.run("update-apply", ["version": version, "appPath": Bundle.main.bundlePath,
                                  "pid": Int(ProcessInfo.processInfo.processIdentifier)]) { [weak self] answer in
            guard let self = self else { return }
            guard Core.ok(answer) else {
                self.updateRunning = false
                KeptSession.remove(KeptSession.url)
                self.showAlert(L.t("error"), Core.message(answer))
                return
            }
            _ = self.keepQuestion()          // once more: what was typed since the first time; when it fails, the first one stays
            // The swap script waits until this app has quit, puts the new version in place and starts it.
            NSApp.terminate(nil)
        }
    }

    private func keepQuestion() -> Bool {
        guard let window = questionWindow else { return true }
        return window.keepForRestart()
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

    @objc private func toggleDictation() {
        dictation.toggle(signedIn: status["signedIn"] as? Bool ?? false)
    }

    @objc private func toggleDictationEnter() {
        dictation.toggleEnter()
    }

    func applicationWillTerminate(_ notification: Notification) {
        Core.stopWaiting()
        dictation.stop()   // W911: the core removes this Mac as receiver
    }
}

// MARK: - Start

@main
struct AskInkyMain {
    @MainActor
    static func main() {
        // 2.2.15 W951: dictation self-test for build-mac.sh (no window, no keystroke, no network)
        if CommandLine.arguments.contains("--dictation-selftest") { exit(DictationSelfTest.run()) }
        let application = NSApplication.shared
        let delegate = AppDelegate()
        application.delegate = delegate
        application.setActivationPolicy(.accessory)
        application.run()
        _ = delegate
    }
}
