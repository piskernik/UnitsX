# UnitsX über das Microsoft 365 Admin Center testen

Ziel: UnitsX nicht mehr per Sideloading (`wef`-Ordner) laden, sondern wie später im Rollout über *Integrierte Apps* – vorerst nur für das eigene Konto und weiterhin vom lokalen Dev-Server (`https://localhost:3000`).

Damit wird geprüft, ob die Sideload-Probleme auf dem Mac verschwinden:

- Dialog „Dieses Add-In ist nicht mehr verfügbar“, wenn Excel direkt mit einer Mappe gestartet wird
- zwei Add-in-Instanzen (Mappe + Aktivierung unter Entwickler-Add-ins) – Befehle kommen nicht oder in der falschen Instanz an
- Tastenkürzel funktioniert nur nach Neu-Zuweisung

## Voraussetzungen

- **Microsoft-365-Geschäftstenant** (z. B. Business Standard, auch als Testversion) – mit einem privaten Microsoft-Konto (Single/Family) ist das Admin Center nicht zugänglich
- Admin-Konto im Tenant mit Berechtigung für *Integrierte Apps* (z. B. Globaler Administrator)
- Excel für Mac ist mit einem Konto **dieses Tenants** angemeldet (Excel → Anmelden)
- Dev-Zertifikate sind installiert (wie bisher für `npm start`)

## 1. Sideloading entfernen

Gleiche Add-in-ID als Sideload **und** zentral bereitgestellt führt zu Konflikten.

```sh
cd ~/Documents/00_Projekte/Claude/uExcel/UnitsX
npm stop
ls ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/
```

Liegt dort noch `d50bf9af-ed4a-4236-a82c-728fa782195f.manifest.xml`, diese Datei löschen. Dann Excel mit ⌘Q beenden und den Cache leeren:

```sh
rm -rf ~/Library/Containers/com.microsoft.Excel/Data/Library/Application\ Support/Microsoft/Office/16.0/Wef/*
```

## 2. Dev-Server ohne Sideloading starten

Ab jetzt **nicht** mehr `npm start` verwenden (das legt das Manifest wieder in den `wef`-Ordner), sondern nur den Server:

```sh
npm run dev-server
```

Prüfen: <https://localhost:3000/functions.json> lädt im Browser ohne Zertifikatswarnung.

## 3. Manifest prüfen

```sh
npm run validate
```

Hochgeladen wird `manifest.xml` aus dem Projektordner (nicht `dist/`), unverändert mit `localhost`-URLs und `<Version>1.0.0.0</Version>`.

## 4. Im Admin Center bereitstellen

1. <https://admin.microsoft.com> → **Einstellungen** → **Integrierte Apps**
2. **Benutzerdefinierte Apps hochladen**
3. App-Typ **Office-Add-In**, Option **Manifestdatei (.xml) vom Gerät hochladen** → `manifest.xml` wählen
4. **Benutzer**: *Bestimmte Benutzer/Gruppen* → nur das eigene Konto
5. **Bereitstellungsmethode**: *Fest* (wird automatisch installiert und kann vom Benutzer nicht entfernt werden)
6. Berechtigungen akzeptieren → **Bereitstellung abschließen**

Falls das Admin Center das Manifest wegen der `localhost`-URLs ablehnt: `dist/` auf den Homelab-Server legen und mit dessen URL bauen (siehe README, *Deployment*), dann `dist/manifest.xml` hochladen.

## 5. Warten und prüfen

Die Verteilung kann laut Microsoft **bis zu 24 Stunden** dauern. Danach:

1. Excel beenden und neu starten (ggf. ab- und wieder anmelden)
2. **Start → Add-Ins**: UnitsX sollte unter *Vom Administrator verwaltet* erscheinen, das Ribbon die Gruppe „UnitsX“ zeigen

## 6. Testliste

Für jeden Test vorher in der Taskpane *Diagnose → Leeren*, danach das Protokoll kopieren.

| # | Test | Erwartung |
|---|------|-----------|
| 1 | Excel **direkt** mit einer neuen Mappe (mit `UX.U`-Formeln) per Doppelklick öffnen | kein Dialog, Formeln rechnen |
| 2 | Diagnose nach dem Öffnen und erster Nutzung | genau **eine** Instanzkennung |
| 3 | Ribbon „u: ⇄ Formel“ mehrfach | jedes Mal „Umschalten ausgelöst (Ribbon)“ |
| 4 | ⌘⇧U mehrfach, ohne Neu-Zuweisung | jedes Mal „Umschalten ausgelöst (Tastenkürzel)“ |
| 5 | `u: A1*B1`, `=u(A1*B1)`, Formeleditor | werden zu `UX.U` |
| 6 | `Example.xlsx` (mit Sideload-Version erstellt) öffnen | offen: Dialog oder nicht? |
| 7 | Neue Mappe speichern, schließen, wieder öffnen | Add-in lädt beim Öffnen, Rewriter aktiv |

Zu Test 6: Mappen aus der Sideload-Zeit verweisen auf `store="developer"`. Ob Excel sie dem zentral bereitgestellten Add-in (gleiche ID) zuordnet, ist offen. Falls nicht, lässt sich der Verweis in diesen Mappen anpassen.

## Während dieser Phase entwickeln

- **Code, HTML, CSS, `functions.ts`**: wie bisher – Dev-Server baut neu, Excel neu laden bzw. Taskpane neu laden. Keine erneute Bereitstellung nötig.
- **Änderungen an `manifest.xml`** (Ribbon, Texte, Icons-URLs, Shortcuts-URL): `<Version>` erhöhen, im Admin Center die App öffnen → **Update** → neues Manifest hochladen. Die Verteilung dauert erneut. Manifest-Änderungen daher sammeln.
- `src/shortcuts.json` und `functions.json` werden vom Server geladen – Änderungen daran brauchen kein neues Manifest, aber einen Excel-Neustart.

## Zurück zum Sideloading

Im Admin Center die App entfernen (oder die Zuweisung zum eigenen Konto), Verteilung abwarten, Cache leeren, dann wieder `npm start`.
