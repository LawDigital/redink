// P18 W424 Ask Inky for macOS: user texts (German, English, French, Italian). German uses "ss" (de-CH).
namespace RedInk.AskInky.Mac;

internal static class Texts
{
    static readonly Dictionary<string, string[]> T = new(StringComparer.Ordinal)
    {
        // key                          de, en, fr, it
        ["app"] = new[] { "Ask Inky", "Ask Inky", "Ask Inky", "Ask Inky" },
        ["error"] = new[] { "Ask Inky: Fehler", "Ask Inky: error", "Ask Inky : erreur", "Ask Inky: errore" },
        ["notSignedIn"] = new[] { "Ask Inky ist noch nicht angemeldet. Bitte im Menü «Ask Inky» auf «Anmelden …» klicken.", "Ask Inky is not signed in yet. Please choose «Sign in …» in the Ask Inky menu.", "Ask Inky n'est pas encore connecté. Choisissez « Se connecter … » dans le menu Ask Inky.", "Ask Inky non è ancora connesso. Scegliere «Accedi …» nel menu Ask Inky." },
        ["serverAsk"] = new[] { "Adresse Ihres Red-Ink-Servers (zum Beispiel https://inky.firma.ch). Leer lassen, wenn Ask Inky sie aus Ihrer E-Mail-Adresse finden soll:", "Address of your Red Ink server (for example https://inky.company.com). Leave empty to find it from your e-mail address:", "Adresse de votre serveur Red Ink (par exemple https://inky.entreprise.ch). Laisser vide pour la trouver à partir de votre adresse e-mail :", "Indirizzo del vostro server Red Ink (per esempio https://inky.azienda.ch). Lasciare vuoto per trovarlo dall'indirizzo e-mail:" },
        ["emailAsk"] = new[] { "Ihre E-Mail-Adresse bei Red Ink:", "Your e-mail address at Red Ink:", "Votre adresse e-mail chez Red Ink :", "Il vostro indirizzo e-mail presso Red Ink:" },
        ["serverNotFound"] = new[] { "Der Red-Ink-Server wurde nicht gefunden. Bitte die Adresse von Ihrer Administration eintragen.", "The Red Ink server was not found. Please enter the address your administration gave you.", "Le serveur Red Ink est introuvable. Veuillez saisir l'adresse fournie par votre administration.", "Il server Red Ink non è stato trovato. Inserire l'indirizzo fornito dall'amministrazione." },
        ["serverFound"] = new[] { "Server gefunden: {0}", "Server found: {0}", "Serveur trouvé : {0}", "Server trovato: {0}" },
        ["signInHow"] = new[] { "Wie möchten Sie sich anmelden?", "How do you want to sign in?", "Comment souhaitez-vous vous connecter ?", "Come desidera accedere?" },
        ["signInMail"] = new[] { "Mit Bestätigungsmail", "With confirmation mail", "Par e-mail de confirmation", "Con e-mail di conferma" },
        ["signInMicrosoft"] = new[] { "Mit Microsoft", "With Microsoft", "Avec Microsoft", "Con Microsoft" },
        ["signInLink"] = new[] { "Mit Anmeldelink", "With sign-in link", "Avec lien de connexion", "Con link di accesso" },
        ["cancel"] = new[] { "Abbrechen", "Cancel", "Annuler", "Annulla" },
        ["mailSent"] = new[] { "Die Bestätigungsmail ist unterwegs. Bitte öffnen Sie sie und klicken Sie auf den Link darin. Prüfcode in der Mail: {0}. Ask Inky meldet sich, sobald Sie bestätigt haben (bis 15 Minuten).", "The confirmation mail is on its way. Please open it and click the link. Check code in the mail: {0}. Ask Inky continues as soon as you have confirmed (up to 15 minutes).", "L'e-mail de confirmation est en route. Ouvrez-le et cliquez sur le lien. Code de contrôle : {0}. Ask Inky continue dès votre confirmation (jusqu'à 15 minutes).", "L'e-mail di conferma è in arrivo. Aprirla e cliccare sul link. Codice di controllo: {0}. Ask Inky prosegue appena confermato (fino a 15 minuti)." },
        ["linkAsk"] = new[] { "Anmeldelink einfügen (aus der Mail Ihrer Administration):", "Paste the sign-in link (from your administration's mail):", "Collez le lien de connexion (reçu de votre administration) :", "Incollare il link di accesso (ricevuto dall'amministrazione):" },
        ["msBrowser"] = new[] { "Der Browser öffnet die Microsoft-Anmeldung. Nach der Anmeldung kehren Sie hierher zurück.", "Your browser opens the Microsoft sign-in. Come back here afterwards.", "Le navigateur ouvre la connexion Microsoft. Revenez ici ensuite.", "Il browser apre l'accesso Microsoft. Tornare qui dopo l'accesso." },
        ["signedIn"] = new[] { "Angemeldet. Markieren Sie Text in einem Programm und wählen Sie im Kontextmenü «Dienste» > «Ask Inky: …», oder drücken Sie Ctrl+Option+K.", "Signed in. Select text in any app and choose «Services» > «Ask Inky: …» in the context menu, or press Ctrl+Option+K.", "Connecté. Sélectionnez du texte et choisissez « Services » > « Ask Inky : … » dans le menu contextuel, ou appuyez sur Ctrl+Option+K.", "Accesso eseguito. Selezionare un testo e scegliere «Servizi» > «Ask Inky: …» nel menu contestuale, oppure premere Ctrl+Option+K." },
        ["signedOut"] = new[] { "Abgemeldet. Die Zugangsdaten auf diesem Mac sind gelöscht.", "Signed out. The credentials on this Mac are deleted.", "Déconnecté. Les identifiants sur ce Mac sont supprimés.", "Disconnesso. Le credenziali su questo Mac sono state eliminate." },
        ["httpsRequired"] = new[] { "Bitte eine https-Adresse angeben.", "Please enter an https address.", "Veuillez saisir une adresse https.", "Inserire un indirizzo https." },
        ["invalidUrl"] = new[] { "Die Adresse ist ungültig.", "The address is not valid.", "L'adresse n'est pas valide.", "L'indirizzo non è valido." },
        ["invalidInvite"] = new[] { "Der Link ist ungültig.", "The link is not valid.", "Le lien n'est pas valide.", "Il link non è valido." },
        ["registrationFailed"] = new[] { "Die Anmeldung mit dem Link ist nicht gelungen. Der Link ist vielleicht schon benutzt oder abgelaufen.", "Signing in with the link failed. The link may already be used or expired.", "La connexion avec le lien a échoué. Le lien est peut-être déjà utilisé ou expiré.", "L'accesso con il link non è riuscito. Il link potrebbe essere già usato o scaduto." },
        ["pairingUnavailable"] = new[] { "Dieser Server bietet die Anmeldung per Bestätigungsmail nicht an. Bitte mit Microsoft oder mit einem Anmeldelink anmelden.", "This server does not offer sign-in by confirmation mail. Please use Microsoft or a sign-in link.", "Ce serveur ne propose pas la connexion par e-mail. Utilisez Microsoft ou un lien de connexion.", "Questo server non offre l'accesso via e-mail. Usare Microsoft o un link di accesso." },
        ["pairingFailed"] = new[] { "Die Anmeldung ist nicht gelungen.", "The sign-in failed.", "La connexion a échoué.", "L'accesso non è riuscito." },
        ["pairingExpired"] = new[] { "Die Anmeldung ist abgelaufen. Bitte noch einmal versuchen.", "The sign-in expired. Please try again.", "La connexion a expiré. Veuillez réessayer.", "L'accesso è scaduto. Riprovare." },
        ["pairingDeclined"] = new[] { "Die Anmeldung wurde abgelehnt.", "The sign-in was declined.", "La connexion a été refusée.", "L'accesso è stato rifiutato." },
        ["microsoftFailed"] = new[] { "Die Anmeldung mit Microsoft ist nicht gelungen.", "Signing in with Microsoft failed.", "La connexion avec Microsoft a échoué.", "L'accesso con Microsoft non è riuscito." },
        ["microsoftNotLinked"] = new[] { "Ihr Microsoft-Konto ist noch keinem Red-Ink-Benutzer zugeordnet. Bitte die Administration fragen.", "Your Microsoft account is not linked to a Red Ink user yet. Please ask your administration.", "Votre compte Microsoft n'est lié à aucun utilisateur Red Ink. Contactez votre administration.", "L'account Microsoft non è ancora collegato a un utente Red Ink. Rivolgersi all'amministrazione." },
        ["authRequired"] = new[] { "Der Server hat die Anmeldung nicht angenommen. Bitte neu anmelden.", "The server did not accept the sign-in. Please sign in again.", "Le serveur n'a pas accepté la connexion. Reconnectez-vous.", "Il server non ha accettato l'accesso. Accedere di nuovo." },
        ["licenseRequired"] = new[] { "Für diese Funktion fehlt eine Lizenz. Bitte die Administration fragen.", "A licence is missing for this function. Please ask your administration.", "Une licence manque pour cette fonction. Contactez votre administration.", "Manca una licenza per questa funzione. Rivolgersi all'amministrazione." },
        ["rateLimited"] = new[] { "Zu viele Anfragen in kurzer Zeit. Bitte kurz warten.", "Too many requests in a short time. Please wait a moment.", "Trop de demandes en peu de temps. Patientez un instant.", "Troppe richieste in poco tempo. Attendere un momento." },
        ["historyTooLong"] = new[] { "Das Gespräch ist zu lang geworden. Bitte mit «Neu» ein neues beginnen.", "The conversation has become too long. Please start a new one with «New».", "La conversation est trop longue. Commencez-en une nouvelle avec « Nouveau ».", "La conversazione è troppo lunga. Iniziarne una nuova con «Nuovo»." },
        ["httpError"] = new[] { "Der Server hat einen Fehler gemeldet.", "The server reported an error.", "Le serveur a signalé une erreur.", "Il server ha segnalato un errore." },
        ["networkError"] = new[] { "Der Red-Ink-Server ist nicht erreichbar.", "The Red Ink server cannot be reached.", "Le serveur Red Ink est injoignable.", "Il server Red Ink non è raggiungibile." },
        ["timeout"] = new[] { "Die Anfrage hat zu lange gedauert.", "The request took too long.", "La demande a pris trop de temps.", "La richiesta ha richiesto troppo tempo." },
        ["invalidResponse"] = new[] { "Unerwartete Antwort des Servers.", "Unexpected answer from the server.", "Réponse inattendue du serveur.", "Risposta inattesa dal server." },
        ["credentialsDifferentServer"] = new[] { "Die gespeicherte Anmeldung gehört zu einem anderen Server. Bitte neu anmelden.", "The saved sign-in belongs to another server. Please sign in again.", "La connexion enregistrée appartient à un autre serveur. Reconnectez-vous.", "L'accesso salvato appartiene a un altro server. Accedere di nuovo." },
        ["emptyText"] = new[] { "Es ist kein Text markiert.", "No text is selected.", "Aucun texte n'est sélectionné.", "Nessun testo selezionato." },
        ["textTooLong"] = new[] { "Der markierte Text ist zu lang für diese Funktion (höchstens 60'000 Zeichen). Bitte das Fragefenster verwenden.", "The selected text is too long for this function (at most 60,000 characters). Please use the question window.", "Le texte sélectionné est trop long (60 000 caractères au maximum). Utilisez la fenêtre de question.", "Il testo selezionato è troppo lungo (al massimo 60'000 caratteri). Usare la finestra delle domande." },
        ["fileTooLarge"] = new[] { "Die Datei ist zu gross (höchstens 25 MB).", "The file is too large (at most 25 MB).", "Le fichier est trop volumineux (25 Mo au maximum).", "Il file è troppo grande (al massimo 25 MB)." },
        ["fileUnreadable"] = new[] { "Aus dieser Datei konnte kein Text gelesen werden.", "No text could be read from this file.", "Aucun texte n'a pu être lu dans ce fichier.", "Non è stato possibile leggere testo da questo file." },
        ["ocrCancelled"] = new[] { "Kein Bildschirmausschnitt gewählt.", "No screen area chosen.", "Aucune zone d'écran choisie.", "Nessuna area dello schermo scelta." },
        ["ocrFailed"] = new[] { "Im Bildschirmausschnitt wurde kein Text erkannt.", "No text was recognised in the screen area.", "Aucun texte reconnu dans la zone d'écran.", "Nessun testo riconosciuto nell'area dello schermo." },
        ["cancelled"] = new[] { "Abgebrochen.", "Cancelled.", "Annulé.", "Annullato." },
        ["noAnswer"] = new[] { "Keine Antwort erhalten ({0}).", "No answer received ({0}).", "Aucune réponse reçue ({0}).", "Nessuna risposta ricevuta ({0})." },
        ["error.generic"] = new[] { "Es ist ein Fehler aufgetreten.", "An error occurred.", "Une erreur s'est produite.", "Si è verificato un errore." },
        // Lesedienst (folders, sharing)
        ["folders.title"] = new[] { "Ask Inky: Ordner für den Lesedienst", "Ask Inky: folders for the Lesedienst", "Ask Inky : dossiers du Lesedienst", "Ask Inky: cartelle del Lesedienst" },
        ["folders.intro"] = new[] { "Inky darf nur in diesen Ordnern und ihren Unterordnern arbeiten:", "Inky may only work in these folders and their subfolders:", "Inky ne peut travailler que dans ces dossiers et leurs sous-dossiers :", "Inky può lavorare solo in queste cartelle e nelle loro sottocartelle:" },
        ["folders.none"] = new[] { "Noch kein Ordner freigegeben.", "No folder released yet.", "Aucun dossier partagé pour l'instant.", "Ancora nessuna cartella condivisa." },
        ["folders.add"] = new[] { "Ordner freigeben", "Release folder", "Partager un dossier", "Condividi cartella" },
        ["folders.remove"] = new[] { "Ordner entfernen", "Remove folder", "Retirer un dossier", "Rimuovi cartella" },
        ["folders.done"] = new[] { "Fertig", "Done", "Terminé", "Fine" },
        ["folders.pick"] = new[] { "Ordner für Inky freigeben", "Release a folder for Inky", "Partager un dossier avec Inky", "Condividere una cartella con Inky" },
        ["folders.writeAsk"] = new[] { "Darf Inky in diesem Ordner auch schreiben (Dateien anlegen, ändern, löschen)?", "May Inky also write in this folder (create, change, delete files)?", "Inky peut-il aussi écrire dans ce dossier (créer, modifier, supprimer) ?", "Inky può anche scrivere in questa cartella (creare, modificare, eliminare)?" },
        ["folders.readOnly"] = new[] { "Nur lesen", "Read only", "Lecture seule", "Solo lettura" },
        ["folders.readWrite"] = new[] { "Lesen und schreiben", "Read and write", "Lire et écrire", "Leggere e scrivere" },
        ["folders.removeAsk"] = new[] { "Welchen Ordner entfernen?", "Which folder should be removed?", "Quel dossier retirer ?", "Quale cartella rimuovere?" },
        ["sharing.title"] = new[] { "Ask Inky: Zugriff für andere Personen", "Ask Inky: access for other people", "Ask Inky : accès pour d'autres personnes", "Ask Inky: accesso per altre persone" },
        ["sharing.intro"] = new[] { "Diese Personen dürfen Ihre freigegebenen Ordner im Online-Chat und per AutoPilot nutzen, solange dieser Mac läuft:", "These people may use your released folders in the online chat and by AutoPilot while this Mac is running:", "Ces personnes peuvent utiliser vos dossiers partagés dans le chat en ligne et par AutoPilot tant que ce Mac fonctionne :", "Queste persone possono usare le cartelle condivise nella chat online e con AutoPilot finché questo Mac è acceso:" },
        ["sharing.none"] = new[] { "Niemand ausser Ihnen.", "Nobody except you.", "Personne sauf vous.", "Nessuno tranne Lei." },
        ["sharing.off"] = new[] { "Zugriff anderer Personen ist auf diesem Mac ausgeschaltet.", "Access by other people is switched off on this Mac.", "L'accès d'autres personnes est désactivé sur ce Mac.", "L'accesso di altre persone è disattivato su questo Mac." },
        ["sharing.pending"] = new[] { "wartet auf Ihre Zustimmung", "waiting for your approval", "attend votre accord", "in attesa della Sua approvazione" },
        ["sharing.read"] = new[] { "lesen", "read", "lire", "leggere" },
        ["sharing.write"] = new[] { "lesen und schreiben", "read and write", "lire et écrire", "leggere e scrivere" },
        ["sharing.approve"] = new[] { "Zulassen …", "Approve …", "Autoriser …", "Consenti …" },
        ["sharing.removeOne"] = new[] { "Entfernen …", "Remove …", "Retirer …", "Rimuovi …" },
        ["sharing.switchOff"] = new[] { "Zugriff anderer ausschalten", "Switch off access by others", "Désactiver l'accès des autres", "Disattiva accesso altri" },
        ["sharing.switchOn"] = new[] { "Zugriff anderer erlauben", "Allow access by others", "Autoriser l'accès des autres", "Consenti accesso altri" },
        ["sharing.pick"] = new[] { "Welche Freigabe?", "Which share?", "Quel partage ?", "Quale condivisione?" },
        ["sharing.agentOff"] = new[] { "Der Lesedienst läuft noch nicht (kein Ordner freigegeben oder nicht angemeldet). Die Liste erscheint, sobald er verbunden ist.", "The Lesedienst is not running yet (no folder released or not signed in). The list appears once it is connected.", "Le Lesedienst ne fonctionne pas encore (aucun dossier ou pas connecté). La liste apparaît dès qu'il est connecté.", "Il Lesedienst non è ancora attivo (nessuna cartella o non connesso). L'elenco appare appena è connesso." },
        // Settings
        ["settings.title"] = new[] { "Ask Inky: Einstellungen", "Ask Inky: settings", "Ask Inky : paramètres", "Ask Inky: impostazioni" },
        ["settings.translate"] = new[] { "Zielsprache für «Ask Inky: Übersetzen»", "Target language for «Ask Inky: Translate»", "Langue cible pour « Ask Inky : Traduire »", "Lingua di destinazione per «Ask Inky: Traduci»" },
        ["settings.translateAuto"] = new[] { "Automatisch (Deutsch ↔ Englisch)", "Automatic (German ↔ English)", "Automatique (allemand ↔ anglais)", "Automatica (tedesco ↔ inglese)" },
        ["settings.language"] = new[] { "Sprache von Ask Inky", "Ask Inky language", "Langue d'Ask Inky", "Lingua di Ask Inky" },
        ["settings.languageSystem"] = new[] { "Wie macOS", "Same as macOS", "Comme macOS", "Come macOS" },
        ["settings.saved"] = new[] { "Gespeichert.", "Saved.", "Enregistré.", "Salvato." },
    };

    static readonly string[] Langs = { "de", "en", "fr", "it" };

    public static string Lang(string? requested)
    {
        var l = (requested ?? "").Trim().ToLowerInvariant();
        if (l.Length >= 2) l = l[..2];
        return Array.IndexOf(Langs, l) >= 0 ? l : "de";
    }

    public static string Get(string key, string lang, params object[] args)
    {
        var i = Array.IndexOf(Langs, Lang(lang));
        var text = T.TryGetValue(key, out var v) ? v[Math.Max(0, i)] : T["error.generic"][Math.Max(0, i)];
        return args.Length == 0 ? text : string.Format(System.Globalization.CultureInfo.InvariantCulture, text, args);
    }

    public static bool Has(string key) => T.ContainsKey(key);
}
