# npm-Release-Workflow Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** `hcv-main` wird per Git-Tag als `@hardcodevibes/exceljs` in npms Staging geladen und erhält einen GitHub-Release-Entwurf mit demselben `.tgz`.

**Architecture:** Ein kleines, getestetes Node-Skript leitet die Version aus dem Tag ab. `release.yml` besteht aus drei Jobs mit getrennten Rechten: `verify` baut genau ein `.tgz`, `stage` und `release` verwenden diese Datei weiter. Die Veröffentlichung gibt ein Mensch per 2FA frei.

**Tech Stack:** GitHub Actions, npm Trusted Publishing (OIDC), npm Staged Publishing, Node 24, Mocha/Chai

**Spec:** `docs/superpowers/specs/2026-12-25-npm-release-workflow-design.md`

## Global Constraints

- Arbeit nur auf `hcv-main`. `master` wird nicht verändert.
- Paketname `@hardcodevibes/exceljs`, Repository `HardCodeVibes/exceljs` (Schreibweise exakt).
- Kein npm-Token als GitHub-Secret.
- Keine Änderungen an `lib/`, `index.d.ts`, `engines`, `author`, `LICENSE` oder Abhängigkeitsversionen.
- Release-Workflow: Node 24, npm mindestens 11.15.0, kein Cache.
- Actions per Commit-SHA fixiert, auch in `asset-size.yml`:
  - `actions/checkout@3d3c42e5aac5ba805825da76410c181273ba90b1 # v7.0.1`
  - `actions/setup-node@8fccf151e3ba8038c300f83b40c8fd1e94f9c5ce # v7.2.0`
  - `actions/upload-artifact@cf430e030ddbb5b0abf93d22962f4752f3646cd9 # v7.0.2`
  - `actions/download-artifact@9000827ccba6bdab643e8b6fd33ac0654aef8333 # v8.0.2`
- `AGENTS.md` und `CLAUDE.md` sind nicht versionierte Dateien des Nutzers und werden nie mit committet. Immer einzelne Pfade an `git add` geben.
- Push, Tags und Veröffentlichungen nur nach ausdrücklicher Zustimmung des Nutzers.

**Bekannte Ausgangslage:** `npm run lint` meldet schon heute Fehler, `npm run test:typescript` hat einen Fehlschlag. `test:jasmine` startet auf ARM-Linux nicht, dadurch endet dort auch `npm test` mit Fehler. Lokal deshalb die Suiten einzeln ausführen. Zwei Läufe nie gleichzeitig im selben Ordner starten, wenn beide dieselbe Suite ausführen.

## Review Focus

1. Tag ist keine gültige Version (`v4.4`, `vnext`): Abbruch, bevor etwas hochgeladen wird (Task 3).
2. Vorabversion wie `4.5.0-beta.1`: landet unter `next`, nie unter `latest` (Task 3).
3. Patch für eine ältere Linie nach einer höheren Version: darf `latest` nicht zurücksetzen. Stabile Versionen bekommen daher kein explizites `--tag`, npm bricht dann selbst ab (Task 3 und 4).
4. Tag auf einem Commit außerhalb von `hcv-main`: Abbruch (Task 4).
5. Installation unter neuem Namen: `require`, `dist/es5` und Typen funktionieren in einem leeren Projekt (Task 6).

---

### Task 1: Paketidentität

**Files:**
- Modify: `package.json`, `README.md`, `README_zh.md`
- Test: `spec/unit/package-manifest.spec.js`

**Interfaces:**
- Produces: Paketname `@hardcodevibes/exceljs`. `npm pack` erzeugt `hardcodevibes-exceljs-<version>.tgz`.

- [ ] **Step 1: Abhängigkeiten installieren**

Run: `npm install --no-audit --no-fund`
Expected: Exit 0

- [ ] **Step 2: Fehlschlagenden Test schreiben**

```javascript
const manifest = require('../../package.json');

describe('package manifest', () => {
  it('is published publicly under the hardcodevibes scope', () => {
    expect(manifest.name).to.equal('@hardcodevibes/exceljs');
    expect(manifest.publishConfig).to.deep.equal({access: 'public'});
  });
  it('points to the fork, as npm trusted publishing requires', () => {
    expect(manifest.repository.url).to.equal('git+https://github.com/HardCodeVibes/exceljs.git');
  });
});
```

- [ ] **Step 3: Fehlschlag bestätigen**

Run: `npm run test:unit -- --grep "package manifest"`
Expected: 2 failing

- [ ] **Step 4: `package.json` ändern**

- `name`, `repository.url` und `publishConfig` wie im Test
- `homepage`: `https://github.com/HardCodeVibes/exceljs/tree/hcv-main#readme`
- Skript `preversion` entfernen
- Skript `postversion`: `git push --follow-tags --no-verify` (entfällt in Task 3 ganz)

- [ ] **Step 5: READMEs ändern**

In beiden Dateien `npm install exceljs` durch `npm install @hardcodevibes/exceljs` ersetzen. In `README.md` außerdem die drei `require('exceljs…')`-Aufrufe umstellen und das Badge auf `HardCodeVibes/exceljs`, Branch `hcv-main`, zeigen lassen.

Direkt unter der Badge-Zeile bzw. den Badges einfügen:

```markdown
> **Maintained fork.** This is `@hardcodevibes/exceljs`, a fork of [exceljs/exceljs](https://github.com/exceljs/exceljs) by Guyon Roche and contributors. It is not affiliated with the original project.
```

```markdown
> **维护分支。** 这是 `@hardcodevibes/exceljs`，[exceljs/exceljs](https://github.com/exceljs/exceljs) 的一个分支，与原项目无隶属关系。
```

- [ ] **Step 6: Prüfen**

Run: `npm run test:unit; grep -nE "require\('exceljs|npm install exceljs" README.md`
Expected: 885 passing, `grep` findet nichts

- [ ] **Step 7: Commit**

```bash
git add package.json README.md README_zh.md spec/unit/package-manifest.spec.js docs/superpowers
git commit -m "Publish fork as @hardcodevibes/exceljs"
```

### Task 2: Lockfile

**Files:**
- Create: `package-lock.json`
- Modify: `.gitignore` (Zeile `package-lock.json` entfernen)
- Delete: `.npmrc` (enthält nur `package-lock=false`)

**Interfaces:**
- Produces: `npm ci` funktioniert. `npm version` aktualisiert das Lockfile mit.

- [ ] **Step 1: Fehlschlag bestätigen**

Run: `npm ci`
Expected: Fehler wegen fehlendem Lockfile

- [ ] **Step 2: `.npmrc` und `.gitignore` anpassen, dann `npm install --package-lock-only --ignore-scripts` ausführen**

- [ ] **Step 3: Prüfen**

Run: `npm ci --no-audit --no-fund && npm run build`
Expected: beide Exit 0

Run: `npm run test:unit & npm run test:integration & npm run test:end-to-end & npm run test:dist & wait`
Expected: 885, 195, 1 und 6 passing, 0 failing

- [ ] **Step 4: Commit**

```bash
git add package-lock.json .gitignore .npmrc
git commit -m "Commit lockfile for reproducible builds"
```

### Task 3: Release-Prüfung

**Files:**
- Create: `.github/scripts/release-check.js`
- Modify: `package.json` (Skript `postversion` entfernen)
- Test: `spec/unit/release-check.spec.js`

**Interfaces:**
- Produces: `resolveRelease(tag: string) -> {version: string, npmTag: string, prerelease: boolean}`, exportiert als `module.exports = {resolveRelease}`. Wirft `Error` mit `Invalid release tag` bei ungültiger Eingabe.
- Produces (CLI): `node .github/scripts/release-check.js` liest `RELEASE_TAG` und hängt `version=…`, `npm_tag=…` und `prerelease=…` an die Datei `GITHUB_OUTPUT` an. Bei Fehlern: Meldung auf stderr und Exit 1.

- [ ] **Step 1: Tests schreiben:** `v4.4.0` ergibt `{version: '4.4.0', npmTag: '', prerelease: false}`, `v4.5.0-beta.1` ergibt `next` und `prerelease: true`. Abgelehnt werden `4.4.0`, `v4.4`, `v4.4.0+build-5`, `v04.4.0`, `v4.4.0-`, `v4.4.0-rc..1`, `vnext`, leer und `undefined`.
- [ ] **Step 2: Fehlschlag bestätigen** mit `npm run test:unit -- --grep "release-check"` (`Cannot find module`)
- [ ] **Step 3: Skript ohne Abhängigkeiten umsetzen**
- [ ] **Step 4: Prüfen** mit `npm run test:unit` (888 passing), beiden CLI-Fällen und `npx eslint` für die neuen Dateien
- [ ] **Step 5: Commit** "Derive release version from git tag"

### Task 4: Release-Workflow

**Files:**
- Create: `.github/workflows/release.yml` (Dateiname muss exakt so lauten, npm prüft ihn)

**Interfaces:**
- Consumes: CLI aus Task 3 mit den Ausgaben `version`, `npm_tag` und `prerelease`

- [ ] **Step 1: Workflow anlegen**

Der Inhalt ist sicherheitsrelevant und deshalb vollständig vorgegeben:

```yaml
name: Release

on:
  push:
    tags: ['v*']

permissions:
  contents: read

concurrency:
  group: release-${{ github.ref }}
  cancel-in-progress: false

jobs:
  verify:
    name: Verify and pack
    runs-on: ubuntu-latest
    timeout-minutes: 15
    outputs:
      npm_tag: ${{ steps.check.outputs.npm_tag }}
      prerelease: ${{ steps.check.outputs.prerelease }}
    steps:
      - uses: actions/checkout@3d3c42e5aac5ba805825da76410c181273ba90b1 # v7.0.1
        with:
          fetch-depth: 0
          persist-credentials: false
      - uses: actions/setup-node@8fccf151e3ba8038c300f83b40c8fd1e94f9c5ce # v7.2.0
        with:
          node-version: 24
          package-manager-cache: false
      - name: Derive version from tag
        id: check
        run: node .github/scripts/release-check.js
        env:
          RELEASE_TAG: ${{ github.ref_name }}
      - name: Check that the commit is on hcv-main
        run: |
          if ! git merge-base --is-ancestor "$GITHUB_SHA" origin/hcv-main; then
            echo "::error::Tagged commit is not on hcv-main"
            exit 1
          fi
      - name: Write version to package.json and lockfile
        run: npm version "$VERSION" --no-git-tag-version --allow-same-version --ignore-scripts
        env:
          VERSION: ${{ steps.check.outputs.version }}
      - run: npm ci
      - run: npm test
      - run: npm run test:dist
      - run: npm pack
      - uses: actions/upload-artifact@cf430e030ddbb5b0abf93d22962f4752f3646cd9 # v7.0.2
        with:
          name: package
          path: '*.tgz'
          if-no-files-found: error

  stage:
    name: Stage on npm
    needs: verify
    runs-on: ubuntu-latest
    timeout-minutes: 10
    permissions:
      id-token: write
    steps:
      - uses: actions/download-artifact@9000827ccba6bdab643e8b6fd33ac0654aef8333 # v8.0.2
        with:
          name: package
      - uses: actions/setup-node@8fccf151e3ba8038c300f83b40c8fd1e94f9c5ce # v7.2.0
        with:
          node-version: 24
          registry-url: https://registry.npmjs.org
          package-manager-cache: false
      # Stable versions get no --tag, so npm refuses to move "latest" backwards.
      - run: npm stage publish ./*.tgz --access public --ignore-scripts ${NPM_TAG:+--tag "$NPM_TAG"}
        env:
          NPM_TAG: ${{ needs.verify.outputs.npm_tag }}

  release:
    name: Draft GitHub release
    needs: [verify, stage]
    runs-on: ubuntu-latest
    timeout-minutes: 10
    permissions:
      contents: write
    steps:
      - uses: actions/download-artifact@9000827ccba6bdab643e8b6fd33ac0654aef8333 # v8.0.2
        with:
          name: package
      - run: >
          gh release create "$RELEASE_TAG" ./*.tgz
          --draft --verify-tag --generate-notes
          --title "$RELEASE_TAG" --prerelease="$PRERELEASE"
        env:
          GH_TOKEN: ${{ github.token }}
          GH_REPO: ${{ github.repository }}
          RELEASE_TAG: ${{ github.ref_name }}
          PRERELEASE: ${{ needs.verify.outputs.prerelease }}
```

- [ ] **Step 2: Mit `actionlint` v1.7.12 prüfen**

Binary von `github.com/rhysd/actionlint/releases` in einen eigenen Ordner im Scratchpad laden, nicht ins Projekt.

Run: `actionlint .github/workflows/release.yml`
Expected: keine Ausgabe

- [ ] **Step 3: Branch-Prüfung in einem Wegwerf-Klon testen**

Lokal nach `<scratchpad>/clone` klonen. Darin `git merge-base --is-ancestor <sha> origin/hcv-main` für den aktuellen Stand von `origin/hcv-main` und für einen neuen Commit auf einem Nebenzweig ausführen.
Expected: Exit 0 bzw. Exit 1

- [ ] **Step 4: Versions-Override im Klon testen**

`npm version 9.9.9-test.1` mit den Optionen aus dem Workflow, danach `npm ci`, `npm run build`, `npm pack`.
Expected: `hardcodevibes-exceljs-9.9.9-test.1.tgz` mit dieser Version in `package.json`

- [ ] **Step 5: Commit**

```bash
git add .github/workflows/release.yml
git commit -m "Add release workflow with staged npm publishing"
```

### Task 5: Test-Workflow

**Files:**
- Modify: `.github/workflows/tests.yml`

- [ ] **Step 1: Ändern**

- Push-Auslöser: `branches: [ hcv-main ]`. `pull_request` bleibt.
- Auf oberster Ebene `permissions: contents: read`
- Matrix: `node-version: [22.x, 24.x, 26.x]`, Betriebssysteme unverändert
- In allen drei Jobs: `checkout` und `setup-node` auf die SHAs aus Global Constraints
- Beide Cache-Schritte je Job (`Create the npm cache directory`, `Cache node modules`) durch `cache: npm` bei `setup-node` ersetzen
- `npm install` durch `npm ci` ersetzen
- `benchmark` und `typescript`: `node-version: 24`
- `typescript`: `npm install typescript` entfällt, `tsc index.d.ts` wird zu `npx tsc --noEmit index.d.ts`

- [ ] **Step 2: Prüfen**

Run: `actionlint .github/workflows/tests.yml && npx tsc --noEmit index.d.ts; echo $?`
Expected: `0`

- [ ] **Step 3: Commit**

```bash
git add .github/workflows/tests.yml
git commit -m "Test on supported Node versions"
```

### Task 6: Gesamtprüfung und erster CI-Lauf

**Files:** keine Änderungen geplant

- [ ] **Step 1: Paket bauen**

Run: `npm ci --no-audit --no-fund && npm run build && npm pack --pack-destination <scratchpad>/new`
Expected: `hardcodevibes-exceljs-4.4.0.tgz`

- [ ] **Step 2: Inhalt mit `exceljs@4.4.0` von npm vergleichen**

`npm pack exceljs@4.4.0` in einen Scratchpad-Ordner laden. Beide Pakete in getrennte Ordner entpacken und mit `diff -rq` vergleichen.
Expected: Unterschiede nur in `package.json`, `README.md` und `README_zh.md`. `dist` darf abweichen, weil es mit neueren Abhängigkeiten gebaut wird; `dist/es5` wird auf Codeänderungen geprüft.

- [ ] **Step 3: Als Nutzer installieren**

In einem leeren Scratchpad-Projekt das `.tgz` und `typescript@3.9` sowie `@types/node@14` installieren. Für `@hardcodevibes/exceljs` und `@hardcodevibes/exceljs/dist/es5` jeweils: Arbeitsmappe mit `A1 = 7` schreiben, wieder einlesen, `A1 === 7` prüfen. Für `dist/es5` vorher die in der README genannten Polyfills installieren und laden. Danach eine `.ts`-Datei mit `import {Workbook} from '@hardcodevibes/exceljs'` und `tsc --noEmit` prüfen.
Expected: alle drei Prüfungen erfolgreich

- [ ] **Step 4: Staging-Probelauf**

Run: `npx -y npm@11.21.3 stage publish <scratchpad>/new/*.tgz --access public --ignore-scripts --dry-run`
Expected: `+ @hardcodevibes/exceljs@4.4.0 (staged)`. Es wird nichts hochgeladen.

- [ ] **Step 5: Nutzer um Zustimmung zum Push von `hcv-main` bitten, dann `git push origin hcv-main`**

Voraussetzung: GitHub Actions sind im Fork aktiviert.

- [ ] **Step 6: CI-Lauf prüfen**

Run: `gh run list --repo HardCodeVibes/exceljs --branch hcv-main --workflow tests.yml --limit 1`
Expected: `completed success`

Scheitert nur der Browser-Test am alten Chromium: anhalten, Log zeigen und den Nutzer über das Vorgehen entscheiden lassen. Den Test nicht eigenmächtig abschalten. Vor grüner CI wird kein Tag gesetzt.

### Task 7: Einrichtung und erstes Release (Nutzer, begleitet)

- [ ] **Step 1: Nutzer richtet ein**

npm-Organisation `hardcodevibes` und 2FA. Empfohlen auf GitHub: `hcv-main` als Default-Branch, unveränderliche Releases, Schutzregel für Tags `v*`.

- [ ] **Step 2: Vorabversion bauen**

Nur lokal, ohne Commit. In einem sauberen Klon von `hcv-main`:

```bash
npm version 4.4.0-rc.0 --no-git-tag-version --ignore-scripts
npm ci
npm run build
```

- [ ] **Step 3: Nutzer veröffentlicht sie einmalig von Hand**

```bash
npm login
npm publish --tag next
npm view @hardcodevibes/exceljs dist-tags
```

Expected: `next: 4.4.0-rc.0`. `latest` kann bis zum ersten stabilen Release ebenfalls darauf zeigen.

- [ ] **Step 4: Nutzer trägt den Trusted Publisher ein**

Auf npmjs.com beim Paket: Organisation `HardCodeVibes`, Repository `exceljs`, Workflow `release.yml`, Environment leer, nur `npm stage publish` erlauben. Ab jetzt läuft die Frist von 2 Tagen.

- [ ] **Step 5: Release auslösen (nach Zustimmung)**

Run: `git tag v4.4.0 && git push origin v4.4.0`
Expected: Alle drei Jobs von `release.yml` sind grün, die Version im Staging ist `4.4.0`.

- [ ] **Step 6: Nutzer gibt frei**

1. Version auf npmjs.com per 2FA freigeben.
2. Im GitHub-Entwurf ergänzen: "Same library source as `exceljs@4.4.0`. Known issues: this version still contains the reported vulnerabilities in `unzipper` (high) and `uuid` (moderate)." Danach veröffentlichen.

- [ ] **Step 7: Ergebnis prüfen**

Das `.tgz` von GitHub (`gh release download v4.4.0`) und von npm (`npm pack @hardcodevibes/exceljs@4.4.0`) in getrennte Ordner laden und mit `sha256sum` vergleichen.
Expected: gleiche Prüfsumme, und `npm view @hardcodevibes/exceljs dist-tags.latest` ergibt `4.4.0`

- [ ] **Step 8: Nutzer sperrt Tokens**

Beim Paket "2FA verlangen, Tokens verbieten" einstellen und nicht mehr benötigte Tokens löschen.
