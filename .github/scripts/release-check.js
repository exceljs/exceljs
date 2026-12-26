const fs = require('fs');

const {name} = require('../../package.json');

const NUMBER = '(?:0|[1-9]\\d*)';
// semver forbids leading zeros in numeric identifiers, npm would silently rewrite them
const IDENTIFIER = `(?:${NUMBER}|\\d*[A-Za-z-][0-9A-Za-z-]*)`;
const TAG_PATTERN = new RegExp(`^v(${NUMBER}\\.${NUMBER}\\.${NUMBER}(?:-${IDENTIFIER}(?:\\.${IDENTIFIER})*)?)$`);

// Compares two versions by the precedence rules of https://semver.org/#spec-item-11
function compareVersions(a, b) {
  const [coreA, idsA] = splitVersion(a);
  const [coreB, idsB] = splitVersion(b);
  for (let i = 0; i < coreA.length; i++) {
    if (coreA[i] !== coreB[i]) return coreA[i] - coreB[i];
  }
  if (!idsA.length || !idsB.length) return idsB.length - idsA.length;
  for (let i = 0; i < Math.min(idsA.length, idsB.length); i++) {
    if (idsA[i] !== idsB[i]) return compareIdentifiers(idsA[i], idsB[i]);
  }
  return idsA.length - idsB.length;
}

function splitVersion(version) {
  const [core, ...rest] = version.split('-');
  return [core.split('.').map(Number), rest.length ? rest.join('-').split('.') : []];
}

function compareIdentifiers(a, b) {
  const numericA = /^\d+$/.test(a);
  const numericB = /^\d+$/.test(b);
  if (numericA && numericB) return a - b;
  if (numericA !== numericB) return numericA ? -1 : 1;
  return a < b ? -1 : 1;
}

// The git tag is the single source of truth for the released version.
function resolveRelease(tag, publishedVersions) {
  const match = TAG_PATTERN.exec(tag || '');
  if (!match) {
    throw new Error(`Invalid release tag "${tag}", expected e.g. v4.4.0 or v4.5.0-beta.1`);
  }
  const version = match[1];
  const prerelease = version.includes('-');
  let npmTag = '';
  if (prerelease) {
    // Without a stable version, a plain "npm install" should get the newest prerelease.
    const isNewest = publishedVersions.every(
      published => published.includes('-') && compareVersions(version, published) > 0
    );
    npmTag = isNewest ? 'latest' : 'next';
  }
  return {version, npmTag, prerelease};
}

async function fetchPublishedVersions() {
  const url = `https://registry.npmjs.org/${name.replace('/', '%2f')}`;
  const response = await global.fetch(url);
  if (!response.ok) {
    throw new Error(`Could not read published versions: HTTP ${response.status} from ${url}`);
  }
  return Object.keys((await response.json()).versions);
}

async function main() {
  const {version, npmTag, prerelease} = resolveRelease(process.env.RELEASE_TAG, await fetchPublishedVersions());
  fs.appendFileSync(process.env.GITHUB_OUTPUT, `version=${version}\nnpm_tag=${npmTag}\nprerelease=${prerelease}\n`);
}

if (require.main === module) {
  main().catch(error => {
    console.error(error.message); // eslint-disable-line no-console
    process.exitCode = 1;
  });
}

module.exports = {resolveRelease};
