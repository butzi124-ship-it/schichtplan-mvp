# FABOS – GitHub Pages Online-Testversion

**Quellbasis:** v0.20.16, PR #55, einschließlich der gestapelten FABOS-Design- und Entwicklungscommits ab main. Veröffentlichung aus einem **separaten Test-Branch**; kein produktiver Merge oder Supabase-Rollout.

## Ziel und UI

Die Anwendung wird aus derselben `schichtplan_mvp.html` und denselben CSS-/JS-Modulen gebaut. Auf dem veröffentlichten GitHub-Pages-Auftritt erscheinen weder der bisherige gelbe Entwicklungs-/Demo-Banner noch ergänzende technische Hinweiskarten. Beim Öffnen werden automatisch die fiktiven Produktionsdaten geladen, damit die eigentliche FABOS-Oberfläche direkt sichtbar ist.

Daten: acht Produktionsabteilungen, 50 Fantasiemitarbeiter sowie ein fiktiver Administrator, 48 Maschinen (sechs je Abteilung), 50 Betriebsaufträge mit mehr als 250 logisch verketteten OP, 20 Werkzeuge. Die gesonderte Seite `maschinenbelegung.html` enthält Maschinenfolge und OP-Anweisungen. Ein normaler Menülink im FABOS-Kopf führt dorthin.

**Die App ist für eine geschlossene fachliche Vorstellung geeignet, aber diese statische Ausgabe ist kein funktionsgleiches Produktionssystem:**

- GitHub Pages stellt nur HTML/JS/CSS bereit; es gibt dort weder serverseitige Anmeldung noch sichere Benutzerrechte.
- Jeder Besucher sieht die frei zugänglichen synthetischen Daten und erhält im Browser die fiktive Admin-Ansicht. **Keine echten Logins oder Passwörter auf dieser Site eingeben.**
- Lokale Testaktionen bearbeiten ausschließlich veränderbare Browser-Fixtures. Nach Neuladen sind Änderungen weg. RPC-Module ohne Backend liefern weiterhin einen `42501`-Fehler und sind nicht als funktionsfähige persistente Geschäftsprozesse abgenommen.
- Kein Netzwerkzugang zur produktiven Supabase-Datenbank. Der Build ersetzt die veröffentlichte Supabase-URL und den publishable Key durch funktionslose Platzhalter, lädt eigene Mock-Daten und lässt den echten Supabase-Client weg.
- Keine Original-Personaldaten in der Test-Datenbasis. Bekannte Teamnamen werden **nur in der generierten Testausgabe** neutralisiert; Repository-Quellen und die echten Funktionen bleiben unverändert.
- Der Datenstand ist eine deterministische Momentaufnahme, keine aktuelle Echtzeit-Disposition.

Diese Einschränkungen werden **in der Repository-Dokumentation und im Prüfbericht** offengelegt und bewusst nicht als störende UI-Banner dargestellt. Echte Authentifizierung, Rollenrechte, gemeinsame persistente Daten und serverseitige Fertigungsrückmeldungen sind eine andere Hosting-/Integrationsaufgabe.

## Reproduzierbarer Build und Prüfung

```sh
npm ci --include=dev --ignore-scripts
node scripts/pages/build.js
node --test tests/pages/pages-demo.test.js
```

Der Build erstellt `dist-pages/` mit sämtlichen benötigten Komponenten, einer lokalen Tailwind-CSS-Kopie, Client-Mock und OP-Plan. Die Testpipeline öffnet FABOS unter Desktop- und Smartphone-Chromium und prüft tatsächlich sichtbare Daten, Navigation und das Fehlen des Warnbanners. Andere bestehenden 853 Funktionstests, 33 Bildreferenzen, QA-Assertions und Produktivcode bleiben unverändert.

GitHub Actions Workflow: `.github/workflows/fabos-pages.yml`. Dieser Workflow läuft ausschließlich auf dem dedizierten Test-Branch oder nach manuellem Aufruf. Er lädt nur den fertig geprüften statischen Build als GitHub Pages-Artefakt hoch und veröffentlicht ihn mit `actions/deploy-pages@v4`, sofern **Settings → Pages → Build and deployment → Source: GitHub Actions** für das Repository eingestellt ist.

Die Website gehört zu einem öffentlichen GitHub-Repository. Kein Upload echter Personal-, Firmen-, Produktions- oder Zugangsdaten. Keine Freigabe anderer Github Actions, kein automatischer Merge nach main, kein Railway-Änderungsauftrag und kein Zugriff auf die echte Supabase-Instanz.

## Erweiterung v0.20.18 – Rollen- und Maschinenablauf (#58)

Startseite `index.html` ist eine Rollenwahl für ausdrücklich fiktive Testpersonen und eine Master-Demoperspektive. Sie simuliert die Navigation und Rechteansicht, ist aber **keine echte Anmeldung**; jeder öffentliche Besucher kann die Rolle wechseln. Es werden weder Passwörter noch reale Auth-Nutzer erzeugt.

| Rolle | Person (fiktiv) | Start und Vorführumfang |
| --- | --- | --- |
| Administration | FABOS Administration | `app.html?role=admin`: volle alte FABOS-Testoberfläche; Link zur Maschinenbelegung |
| Abteilungsleiter Fräserei | Jonas Lindner | `fertigung.html?role=lead`: eigene Fräsmaschinen, Betriebsaufträge, **Freigabebereich**; über „Weitere Module“ `app.html?role=lead` mit simuliertem `department_admin`-Datensatz |
| Mitarbeiter Fräserei | Mila Fischer | `fertigung.html?role=employee`: zugeordnete Fräsmaschinen und OP-Details, ohne Freigabebereich |

Die zwei Personen stammen bereits aus dem Fantasiemitarbeiterbestand (40 Namen) und erhalten jetzt eine eindeutig gebundene fiktive Browser-Identität. Keine zusätzlichen produktiven Mitarbeiterkonten.

Die Maschinenübersicht zeigt 19 vorhandene fiktiv belegte Maschinen, wenn „Alle Abteilungen“ gewählt ist (als Mitarbeiter/Leitung nur Fräserei). Eine Maschine öffnet den laufenden oder nächsten geplanten Arbeitsgang mit BA-Nummer, Artikel, Stückzahl, Person, Rüst- und Zykluszeit, Anweisung, Fertigungsstand sowie nächstem Auftrag. Die aus v0.20.17 stammenden **32 Test-BA und 176 OP** sind in der Auftragsfolge erkennbar. Es werden keine neuen echten Aufträge angelegt.

Im Freigabebereich werden offene Erststück-/Rüstfreigaben aus offenen Fräserei-OP abgeleitet. „Freigeben (Simulation)“ ändert nur den lokalen Zustand der geöffneten Seite – keine gemeinsamen/persistenten Freigaben und keine echte Autorisierung. Der Mitarbeiter sieht die Freigabe-Navigation nicht. Diese Präsentationsgrenze darf nicht mit tatsächlicher serverseitiger Berechtigung verwechselt werden.

Die neue Ansicht verwendet eine eigene responsive Demo-Stylesheet-Datei `css/pages-demo.css`; sie ändert die 33 historisch freigegebenen Produktions-Screenshotreferenzen nicht. Abnahme: `node --test tests/pages/pages-demo.test.js` (Admin plus Leiter/Mitarbeiter, Desktop und 390-px-Smartphone). Kein Merge oder Deployment mit diesem Auftrag.

Der bisherige öffentliche Link `schichtplan_mvp.html` wird im Pages-Build als einfache HTML-Weiterleitung auf `index.html` mit der Rollenwahl erhalten (ohne automatische Anmeldung).

## Erweiterung v0.20.19 – benutzbarer synthetischer Arbeitsraum (#60)

Die acht vorhandenen Abteilungen **Dreherei, Fräserei, Verzahnerei, Entgraterei, Härterei, Schleiferei, Qualitätssicherung und Montage** bleiben bestehen. Zu jeder Abteilung gehören **genau sechs Maschinen (48 insgesamt)**; alle Maschinen besitzen mindestens einen fiktiven, zugeordneten Arbeitsgang. Die Testbasis enthält **50 Fantasiemitarbeiter (plus einen getrennten Demo-Administrator)**, **50 initiale BA** mit mehr als 250 verketteten OP, zugeordneten Maschinen, Mitarbeitern, Artikelbezeichnungen, Material, Arbeitsanweisung, Rüst- und Zykluszeiten.

**Master-Demoperspektive:** Auf der öffentlichen Rollenwahl „Master-Zugang“ öffnen. URL `fertigung.html?role=master`. Der Master sieht sämtliche acht Abteilungen und kann filtern, Maschinen-/BA-Details aufrufen, alle Freigaben simulieren, fiktive Mitarbeiter abteilungsweise anzeigen, neu anlegen und (mit Ausnahme bestehender Abteilungsleiter) umteilen. Die fiktiven Abteilungsleitungen jeder Abteilung und jeder Testmitarbeiter können ebenfalls über Dropdowns auf der Rollenwahl geöffnet werden.

**Benutzbare Abläufe im Produktionscockpit:** Betriebsauftrag mit Artikel, Material, Stückzahl, Maschine, Person und Arbeitsanweisung anlegen; eine passende Maschine öffnen; Arbeitsgang starten, wenn Vorgänger-OP abgeschlossen und die Maschine nicht bereits belegt ist; Gutteile buchen bis zur Sollmenge; Arbeitsgang abschließen; Mitarbeitende für offene OP umteilen; Erststück-/Rüstfreigabe simulieren. Das Auftragsverzeichnis verlinkt die zugeordneten Maschinen. Die Testdatensätze sind wiederholt reproduzierbar.

**Speicherung:** Die Bedienaktionen werden nur für diese Browsertab-Testsitzung im `sessionStorage` des Browsers behalten, auch nach Seiten-Neuladen. Beim „Testdaten zurücksetzen“ werden sie verworfen. Andere Tabs, Personen, Geräte und die vollständige ältere `app.html`-Ansicht haben **keine synchronisierten Änderungen**; die ursprünglichen 50 BA sind dort als Fixture enthalten, neu im Cockpit erzeugte BA nicht. **Kein echtes Benutzerkonto, kein passwortgeschützter Master, keine gemeinsame Datenbank und keine echte Freigabeberechtigung.** Öffentliche Rollenwahl/URL-Parameter erlauben jeder Person den Master-Blick auf erfundene Daten. Ein echter sicherer Masterzugang und zentral persistente, vollständig integrierte FABOS-Geschäftsprozesse setzen ein separates Backend und fachliche Abnahme voraus.

**Sicherheitsgrenzen:** Keine Produktionsdaten, keine produktive Supabase-Auth/RLS/DB-Veränderung, kein direkter main-Push, keine Änderung der freigegebenen Snapshotbilder. Entwicklungsbranch und Draft-PR; der neue isolierte QA-Workflow ist nicht deployend und legt geprüfte Screenshots sowie ein statisches Build als herunterladbares Artefakt ab. Live-Veröffentlichung benötigt gesonderte Entscheidung und ggf. Administrationskonfiguration der GitHub Pages-Umgebung.

## GitHub-only-Fassung v0.20.22 – ohne Railway und ohne Supabase-Verbindung (#66)

**Bereitstellung und Entwicklung ausschließlich auf GitHub:** Quellcode, Issues, Draft-PR, Testläufe, Builds und (nach separater Freigabe) die Website unter GitHub Pages. Das neue Testpaket basiert auf den bestehenden acht Abteilungen mit jeweils sechs Maschinen, den 50 ausschließlich erfundenen Mitarbeitern sowie 50 BA/277 OP. Es übernimmt bewusst **nicht** das unfertige serverbasierte Railway-Konzept aus PR #65.

**Dauerhafter fiktiver Teststand auf einem Gerät:** Im Fertigungscockpit speichert der Browser jede Änderung (Gutteile, Freigaben, neue Aufträge, Mitarbeiterzuordnung) in seinem eigenen `localStorage`. Ein Speicherversagen wird angezeigt, die Sitzung kann als Fallback im `sessionStorage` weitergehen. Der Stand lässt sich über „Testdaten sichern“ als JSON-Datei exportieren, über „Testdaten laden“ wiederherstellen und über „Testdaten zurücksetzen“ auf 50 initiale Aufträge zurücksetzen. Import akzeptiert ausschließlich das streng validierte FABOS-Fantasiedaten-Format und keine beliebigen JSON-Fremddaten. Mehrere Tabs desselben Browsers erhalten die gespeicherten Änderungen; andere Browser, Computer und Mobilgeräte benötigen eine manuelle Sicherungsdatei. Es werden **keine** Passwörter oder echten Unternehmensdaten für die Cloud synchronisiert.

**Kein echter Master-Login:** Der Master-Button ist eine frei wählbare **Demo-Perspektive ohne Passwort**. Jeder Besucher der öffentlichen Seite kann sämtliche fiktiven Inhalte einschließlich der Master-Funktionen öffnen. Weder GitHub Pages noch die Rollenwahl kontrollieren produktive Zugriffsrechte. GitHub Pages kann keine Serverprozesse, sicheren Mitarbeitersitzungen, zentralen Datenbanktransaktionen oder Echtzeit-Synchronisation bereitstellen. Diese Einschränkung ist sichtbar, dokumentiert und kein Implementierungsfehler, der durch ein GitHub-Token im JavaScript gelöst werden darf.

**Veröffentlichungsregel:** `.github/workflows/fabos-pages.yml` baut und prüft den statischen Stand auf dem Entwicklungsbranch. Eine Pages-Veröffentlichung erfolgt **nicht automatisch** bei einem Branch-Push oder Pull Request. Der Publish-Job wird ausschließlich per ausdrücklich genehmigtem `workflow_dispatch` mit `deploy_approved=true` **auf dem geschützten Branch `main`** freigegeben. Da GitHub den manuellen Workflow-Start erst anbietet, wenn die Workflowdatei auf dem Standardbranch vorhanden ist, ist dies vor der kontrollierten Integration aller gestapelten PRs nicht verfügbar; ein erfolgreicher Testbuild allein veröffentlicht keine Website. Vorher müssen aktuelle Gesamt-QA/e2e, Desktop-/Mobil-Browserprüfungen sowie die Konfiguration unter `Settings → Pages → Build and deployment → Source: GitHub Actions` und `Settings → Environments → github-pages` nachweislich stimmen. Der öffentliche Betrieb und eine sichere Unternehmensfreigabe sind zwei unterschiedliche Entscheidungen. Alle 33 bestätigten Screenshot-Referenzen bleiben unverändert.

**Getrennte historische Module:** Die aus dem unveränderten FABOS-MVP abgeleitete Oberfläche `app.html` bleibt eine isolierte zusätzliche Browser-Fixture, jedoch **nicht** live mit den örtlichen Buchungen aus `fertigung.html` verbunden. Sie darf nicht als vollständig produktive ERP-Integration präsentiert werden.

**Prüfpfade:**

```sh
npm ci --ignore-scripts
node scripts/pages/build.js
node --test tests/pages/browser-workspace.test.js
node --test tests/pages/pages-demo.test.js
node --test tests/pages/github-only-browser.test.js
```

Wenn künftig **50 gleichzeitig arbeitende Personen mit echten, gemeinsamen Daten und einem geschützten Masterzugang** benötigt werden, ist ein separat bereitgestelltes und abgesichertes Backend zwingend nötig. Dafür reichen ausschließlich GitHub-Repositories und GitHub Pages nicht aus.

### Ausstehende GitHub-Freigabe für die Online-Adresse

Nach vollständiger grüner QA, Review und zulässigem Merge der gestapelten PRs: `Settings → Pages → Source: GitHub Actions` prüfen. Im Environment `github-pages` nur den freigegebenen Branch `main` erlauben. Dann in `Actions → FABOS GitHub Pages Testversion → Run workflow` den Branch `main` wählen und **erst nach ausdrücklicher Bestätigung** `deploy_approved` aktivieren. Ein Deploy ohne diese Voraussetzungen wird nicht ausgeführt. Alternativ steht schon vor der Veröffentlichung das erfolgreiche statische GitHub-Actions-Artefakt zum Download zur Verfügung.

## Integrationsstand v0.20.23 (#71, erster Abschnitt)

Cockpit und „Weitere Module“ laden die fiktiven Aufträge, den aktuellen bzw. nächsten
OP je Auftrag und seine Gutmenge sowie die Personalzuordnung aus demselben lokalen Stand.
Der vorhandene Gutteilzähler für laufende OP bucht +/-1 in diesen Stand zurück.
Das Pausensymbol ist oben rechts und stellt ausschließlich einen persönlichen
Demo-Status innerhalb des Tabs dar; es ist keine Arbeitszeitbuchung. Die gewählte
Demo-Abteilung bzw. Person bleibt auf Links zwischen den Ansichten erhalten.
Andere Geräte teilen den Stand nicht.

| Bereich | Aktueller Stand der Integration |
| --- | --- |
| Cockpit: Maschinen, BA, OP | Lokaler Teststand; Anlage, Start und Abschluss im Cockpit. Ein aktueller bzw. nächster OP wird in die Modulansicht übernommen. Legacy-BA-Schreibaktionen sind noch nicht angebunden. |
| Gutteilzähler | Im Cockpit und in der bestehenden Modulansicht für laufende Demo-OP; Leitungszähler auf eigene Abteilung begrenzt. Kein gemeinsames Ereignisprotokoll. |
| Personal und Freigaben | Cockpit-Änderungen an Personal werden als Testdaten geladen; Freigaben sind nur im Cockpit angebunden. |
| Schichtplanung | Bestehende Ansichten vorhanden; Schichtpfade und Leitungsrechte noch nicht als gemeinsamer Demo-Ablauf abgenommen. |
| Werkzeuge, Lager, Prüf- und Lernfunktionen | Bestehende UI/Fixtures, nicht als modulübergreifend persistente Abläufe abgenommen. Nicht angebundene RPCs liefern weiter keinen Erfolg. |
| Gesamter OP-Plan (v0.20.24) | Liest den gemeinsamen fiktiven Teststand, zeigt Gutteile und simulierte Freigaben. Der Rücklink hält die Rolle bei. |

Die Browserprüfung führt den Wechsel vom Cockpit zur Modulansicht, die persönliche
Pausensteuerung samt Neuladen und die Gutteilbuchung zurück ins Cockpit auf Desktop,
Tablet und 390-px-Ansicht aus. Keine Produktivlogik, echte Konten oder Referenzbilder
geändert. Veröffentlichung und Review bleiben getrennte Entscheidungen.

## Integrationsstand v0.20.27 (#71) – Schichten und Buchungsrollen

- Die Abteilungsleitung verwaltet in „Weitere Module → Personalverwaltung“ fiktive Tageszuteilungen für aktive Mitarbeitende der eigenen Abteilung. Neue Zuteilungen ersetzen am ausgewählten Datum die bisherige Schicht derselben Person; Entfernen ist möglich. Der alte Rotationsplan bleibt deaktiviert. Automatische Rotation, Abwesenheitsabläufe, Arbeitszeitprüfung und die technische Admin-Personalpflege sind nicht Teil dieses Zeitplans.
- „Weitere Module → Start / Dashboard → Meine Schichten“ zeigt Mitarbeitenden ihre persönlichen Zuteilungen. Der gleiche Browserstand speichert Schichten, synchronisiert Tabs und berücksichtigt Schichten bei Sicherung, Wiederherstellung und Reset. Alt-Sicherungen ohne Schichten bleiben lesbar.
- Die Leitung kann in der zugeteilten Abteilung buchen und freigeben. Mitarbeitende buchen im Cockpit ausschließlich am eigenen zugeteilten OP. Der technische Admin hat allein aus seiner Rolle keine operativen Buchungsrechte; der separate Demo-Master bleibt für Testzwecke verfügbar.
- Im statischen Build bleibt es eine Rollen-Simulation. Weitere serverabhängige Module sind separat abzunehmen; es wurde keine produktive Berechtigung geändert und nichts veröffentlicht.

## Integrationsstand v0.20.28 (#71) – Werkzeug und Lager

- Die bestehende Oberfläche verwendet dieselben 20 fiktiven Werkzeuge. Entnahme und Einlagerung sind als Mitarbeiter und Administration möglich. Die Administration kann außerdem zwischen gültigen freien Lagerfächern umlagern und einen **lokalen** Bestellstatus setzen. Es wird keine Bestellung versandt.
- Bestand, Fach und pro Änderung ein Journalvorgang werden gemeinsam gespeichert und erscheinen nach Reload und in anderen Tabs. Export, Import und Reset benutzen denselben FABOS-Fantasiedatensatz. Ältere Backups ohne Werkzeuge öffnen mit dem fiktiven Startbestand. Ungültige Mengen, Rollen, konkurrierende Änderungen und belegte Fächer werden abgewiesen.
- Werkzeug-Stammdatenänderungen (Anlegen, Bearbeiten, Löschen), Kamera-Hardware und deaktivierte Inventur sind nicht Teil dieser Abnahme. Keine produktive Werkzeugänderung, keine Veröffentlichung.

## Integrationsstand v0.20.29 (#71) – Rüstzeit

- „Produktion → Spannungen“ verwendet die vorhandene Rüstzeiterfassung. Leitung/Master dürfen geeignete OP rüsten; Mitarbeitende nur ihre eigenen OP. Der technische Admin kann die Rüstzeiten ansehen, jedoch weder starten noch buchen.
- Interne und externe Rüstung werden getrennt erfasst; intern wird eine bereits belegte Maschine abgewiesen. Eigene Rüstzeit kann pausiert/beendet werden; das Beenden des Vorgangs schließt alle offenen Teilzeiten mit demselben lokalen Zeitpunkt. Das vorhandene Pausensymbol bleibt oben rechts. Cockpit und Modul lesen denselben fiktiven Stand.
- Keine Serverzeit oder echte Zeitbuchung, keine Korrekturen und keine Arbeitsplatzübernahme in dieser Testfassung. Gespeicherte Zeitabschnitte sind in Backup, Reset und Tab-Synchronisation enthalten. Eine Rüstung muss vor dem OP-Abschluss beendet sein.

## Integrationsstand v0.20.30 (#71) – Stückmengen und 6M-Protokoll

- Der bestehende Zähler in der Produktionsansicht bucht Gutteile, Ausschuss und Abklärung für laufende fiktive OP. Ausschuss und Abklärung benötigen bei Hinzubuchung eine vorhandene 6M-Ursache; eine optionale Notiz bleibt im Produktionsprotokoll erhalten. Korrekturen bleiben als eigene Ereignisse sichtbar.
- Gutteile aus dem Cockpit und Änderungen über den Zähler schreiben in das gleiche Protokoll. Rolle, Pausenstatus, aktuelle Menge und gemeinsames Auftragslimit werden vor dem Speichern geprüft. Menge und Protokollzeile werden in einem einzigen Browser-Stand gespeichert. Das Cockpit liest Ausschuss und Abklärung; das Protokoll bleibt nach Reload und in der Datensicherung sichtbar.
- Die technische Administration bucht nicht operativ. Die Artikelrevisionen, eigenständige digitale Qualitätsprüfung, Lern-/Unterweisungsabläufe und serverseitige BA-Abschlusskette sind damit nicht abgenommen. Keine neue Anordnung, produktive Mengenbuchung oder Veröffentlichung.

## Integrationsstand v0.20.31 (#71) – Artikelstamm

- Die bestehende Artikelsuche zeigt fiktive Artikel und deren Revisionen aus dem gemeinsamen Browserstand. Die Leitung bearbeitet und veröffentlicht Revisionen ausschließlich für die eigene Abteilung; der fiktive Master für alle. Die technische Administration liest, ändert aber keine Artikel. Mitarbeitende können aktuell zugeordnete, freigegebene Artikel sehen.
- Die Freigabe einer neuen Revision archiviert die vorherige. Bereits angelegte BA bleiben unverändert. Die Inhalte dieses fiktiven Artikelstamms sind im Browserbackup enthalten und bleiben nach Neuladen erhalten. Artikel-basierte BA-Anlage und zentrale Freigaben werden dadurch nicht simuliert.
- Siehe [Modulmatrix v0.20.31](github-pages-module-matrix.md) für funktionsgenaue Grenzen und offene Bereiche.

## Integrationsstand v0.20.32 (#71) – fiktives Lernen und Theorie

- Die bestehende Gamification-Ansicht bewertet zwei fiktive Fragen auf Abruf. Ergebnisse, Teilnahme und Verlauf bleiben in diesem Browser; die Rangliste bleibt privat, bis eine fiktive Person sie für die eigene Abteilung freigibt. Die Demo erzeugt keine automatischen Aufforderungen bei Maschinenarbeit.
- Leitung/Master können eine fiktive Theorieübung zuweisen. Die zugeordnete Person kann sie bearbeiten; das Lernspiel und die Theorieübung bleiben getrennt. Das Testsystem stellt keinen arbeitsschutzrechtlichen Nachweis oder eine Tätigkeitsfreigabe aus.
- Keine praktischen Bestätigungen, Autoren-/Curriculumverwaltung, serverseitige Lernplanung oder rechtswirksamen Nachweise in dieser Fassung. Siehe [Funktionsmatrix](github-pages-module-matrix.md).

## Integrationsstand v0.20.33 (#71) – artikelbasierte BA und OP

- Die bestehende Artikeldetailansicht lädt den Operationsplan. Die zuständige Test-Leitung kann Entwurfs-OP erfassen und speichern. Unbekannte Sollzeiten bleiben ausdrücklich unbekannt.
- Die vorhandene BA-Maske erzeugt aus einer **freigegebenen** Artikelrevision mit OP-Plan einen fiktiven Auftrag. Menge, Termin, Nummer, Abteilung und Maschinenzuordnung werden geprüft. Die eigenständige Auftragskopie enthält Artikel- und OP-Stand; spätere Revisionen verändern sie nicht. Aufträge sind im Cockpit und im OP-Plan verfügbar. Die vorhandene BA-/OP-Codeeingabe öffnet die Auftragskopie, ohne Mengen zu buchen.
- Diese Demo plant nur im Browser. Falls Sollzeiten fehlen, reserviert die fiktive Maschinenfolge einen technischen Mindestplatzhalter; davon darf keine echte Dauer abgeleitet werden. Der produktive BA-Abschluss und die serverseitige Qualitätsprüfung bleiben separat. Die bestehende Anordnung und das Live-System sind unverändert.
