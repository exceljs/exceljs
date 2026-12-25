# Design: `@hardcodevibes/exceljs` und Release-Workflow

Stand: 2026-12-25 · Branch: `hcv-main` · Status: freigegeben, am selben Tag angepasst (Version kommt aus dem Tag, Start mit 4.4.0)

## Ziel und Warum

`exceljs` hat seit Oktober 2023 kein stabiles Release mehr, und `npm audit` meldet Lücken.
Der Fork soll als `@hardcodevibes/exceljs` installierbar sein und sicher veröffentlicht werden.
Dieser Schritt baut nur den Veröffentlichungsweg. `master` bleibt unberührt.

**Vom Nutzer entschieden**

- npm-Organisation `hardcodevibes`, Arbeit auf `hcv-main`
- Git-Tag löst das Release aus, npm-Freigabe von Hand per 2FA
- GitHub-Release-Eintrag mit herunterladbarem `.tgz`
- erste Version ist `4.4.0`
- Basis von `hcv-main` ist `ac96f9a61e9799c7776bd940f05c4a51d7200209`, der Commit von `exceljs@4.4.0` auf npm
- alle GitHub Actions sind auf den vollen Commit-SHA der neuesten funktionierenden Version gepinnt, auch in `asset-size.yml`
- die Version kommt allein aus dem Tag-Namen, `package.json` und Lockfile werden vor Build und Packen überschrieben

**Nicht in diesem Schritt**

- Audit-Fixes (`unzipper` hoch, `uuid` mittel) und Updates der Dev-Abhängigkeiten
- Änderungen am Bibliothekscode, an `engines` oder an der öffentlichen API
- der schon heute fehlschlagende Test `test:typescript` (läuft auch upstream nicht in der CI)

**Darf nicht passieren**

- ein langlebiges npm-Token in GitHub
- eine Version auf npm, die niemand freigegeben hat
- unterschiedliche Pakete auf npm und GitHub

## Betrachtete Wege

| Weg | Abwägung |
|---|---|
| **Tag, Staging, Freigabe (gewählt)** | Ein Handgriff mehr pro Release, dafür kann ein gekaperter Workflow allein nichts veröffentlichen |
| Tag, direkt live | Vollautomatisch, aber ohne letzte Kontrolle |
| Jeder Push als Vorabversion | Schnell zum Testen, aber viele Versionen |

## Ablauf eines Releases

```text
git tag v4.4.0 + Push      der Tag bestimmt die Version
        |
  [verify]   Tag prüfen, Version setzen, bauen, testen, .tgz packen
        |
  [stage]    dieselbe .tgz per OIDC in npms Staging
        |
  [release]  GitHub-Release als Entwurf, .tgz angehängt
        |
  Mensch     1. Version auf npmjs.com per 2FA freigeben
             2. Entwurf auf GitHub veröffentlichen
```

Der GitHub-Eintrag entsteht als **Entwurf**, weil die Version zu diesem Zeitpunkt noch nicht auf npm
verfügbar ist. Lehnt man sie dort ab, war nie ein falsches Release öffentlich.

## Änderungen

### `package.json`

- `name`: `@hardcodevibes/exceljs`
- `repository.url`: `git+https://github.com/HardCodeVibes/exceljs.git` (Pflicht für Trusted Publishing)
- `homepage` zeigt auf den Fork. Kein `bugs`-Feld, solange Issues im Fork deaktiviert sind
- `publishConfig.access`: `public`
- `author` und `LICENSE` bleiben unverändert
- `preversion` entfällt, weil der Workflow vor jedem Release testet
- `postversion` entfällt ebenfalls, Releases entstehen nur noch durch Tags
- `version` im Repository ist nur ein Platzhalter, maßgeblich ist der Tag

### Lockfile

`package-lock.json` wird eingecheckt (`.npmrc` und `.gitignore` anpassen), Workflows nutzen `npm ci`.
Grund: Die Browser-Bundles in `dist` enthalten Abhängigkeiten. Ohne Lockfile kann derselbe Tag
unterschiedliche Pakete ergeben.

### `.github/workflows/release.yml` (neu)

Auslöser: Push eines Tags `v*`. Standardrechte: `contents: read`. Actions per Commit-SHA fixiert.

| Job | Rechte | Aufgabe |
|---|---|---|
| `verify` | `contents: read` | Abbruch, wenn der Tag keine gültige Version ist oder der Commit nicht auf `hcv-main` liegt. Danach Version aus dem Tag in `package.json` und Lockfile schreiben, `npm ci`, `npm test`, `npm run test:dist`, `npm pack`, Artefakt hochladen |
| `stage` | `id-token: write` | Artefakt laden, `npm stage publish <tgz> --ignore-scripts` |
| `release` | `contents: write` | Artefakt laden, `gh release create --draft --verify-tag --generate-notes` mit `.tgz` |

- Nur `stage` kann sich bei npm anmelden, und dort wird kein Projektcode ausgeführt.
- Kein Cache im Release-Workflow.
- Node 24 (aktuell mit npm 11.21.3, Staging braucht mindestens 11.15.0).
- Vorabversionen wie `v5.0.0-rc0` gelten auf GitHub als Pre-Release. Solange auf npm keine stabile Version existiert, erhalten sie den npm-Tag `latest`, danach `next`.

### `.github/workflows/tests.yml`

- Push-Auslöser `hcv-main` statt `master`
- Node 22, 24 und 26 statt 10 bis 20
- aktuelle Actions, per SHA fixiert

### README

Kurzer Hinweis auf den Fork, neuer Installationsbefehl und neue `require`-Pfade.
`README_zh.md` erhält nur den Hinweis und den Installationsbefehl.

## Einmalige Einrichtung (nur durch den Nutzer möglich)

1. npm-Organisation `hardcodevibes` anlegen, falls nicht vorhanden, und 2FA aktivieren.
2. GitHub Actions im Fork aktivieren.
3. `4.4.0-rc.0` lokal bauen und mit `npm publish --tag next` veröffentlichen. OIDC kann ein neues Paket nicht anlegen.
4. Auf npmjs.com den Trusted Publisher eintragen: `HardCodeVibes` / `exceljs` / `release.yml`, nur `npm stage publish` erlauben.
5. Binnen 2 Tagen `v4.4.0` über den Workflow veröffentlichen und freigeben, sonst verfällt die Konfiguration.
6. Danach bei npm "2FA verlangen, Tokens verbieten" einstellen.

Empfohlen: `hcv-main` als Default-Branch, unveränderliche Releases aktivieren, Tags `v*` schützen.

## Fehlerfälle

- `verify` scheitert: Nichts wurde hochgeladen.
- `stage` scheitert: Es entsteht kein GitHub-Release. Job nach Korrektur neu starten.
- `release` scheitert: Die Version liegt schon im Staging. Nur diesen Job neu starten.
- Freigabe abgelehnt: GitHub-Entwurf löschen und eine neue Version taggen.

## Prüfung

- Tests und Build auf Node 22, 24 und 26, dazu `actionlint` für die Workflows
- Paketinhalt vor und nach der Umstellung vergleichen: Nur `package.json`, README und Build-Datum dürfen abweichen
- `.tgz` in ein leeres Projekt installieren, laden und eine Datei schreiben und lesen
- `npm stage publish --dry-run` mit dem fertigen `.tgz`
- OIDC und Freigabe lassen sich erst mit dem echten Release `v4.4.0` prüfen

## Bekannte Risiken

- Der Browser-Test nutzt ein sehr altes Chromium (Puppeteer 1.20). Lokal startet es nicht, auf GitHubs
  Linux-Runnern ist es ungeprüft. Der erste CI-Lauf auf `hcv-main` muss das vor dem ersten Tag zeigen.
- Neuere Änderungen aus `master` fehlen bewusst: Pivot-Tabellen (#2551), ein Tabellen-Fix (#2649) und eine Typkorrektur (#2571).
- `4.4.0` enthält noch die beiden gemeldeten Lücken. Die Release-Notizen müssen das nennen.
