const fs = require('fs');

const {name} = require('../../package.json');

const NUMBER = '(?:0|[1-9]\\d*)';
// semver forbids leading zeros in numeric identifiers, npm would silently rewrite them
const IDENTIFIER = `(?:${NUMBER}|\\d*[A-Za-z-][0-9A-Za-z-]*)`;
const TAG_PATTERN = new RegExp(`^v(${NUMBER}\\.${NUMBER}\\.${NUMBER}(?:-${IDENTIFIER}(?:\\.${IDENTIFIER})*)?)$`);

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
    const hasStable = publishedVersions.some(published => !published.includes('-'));
    npmTag = hasStable ? 'next' : 'latest';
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
