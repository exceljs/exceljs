const fs = require('fs');

const NUMBER = '(?:0|[1-9]\\d*)';
// semver forbids leading zeros in numeric identifiers, npm would silently rewrite them
const IDENTIFIER = `(?:${NUMBER}|\\d*[A-Za-z-][0-9A-Za-z-]*)`;
const TAG_PATTERN = new RegExp(`^v(${NUMBER}\\.${NUMBER}\\.${NUMBER}(?:-${IDENTIFIER}(?:\\.${IDENTIFIER})*)?)$`);

// The git tag is the single source of truth for the released version.
function resolveRelease(tag) {
  const match = TAG_PATTERN.exec(tag || '');
  if (!match) {
    throw new Error(`Invalid release tag "${tag}", expected e.g. v4.4.0 or v4.5.0-beta.1`);
  }
  const version = match[1];
  const prerelease = version.includes('-');
  return {version, npmTag: prerelease ? 'next' : '', prerelease};
}

if (require.main === module) {
  try {
    const {version, npmTag, prerelease} = resolveRelease(process.env.RELEASE_TAG);
    fs.appendFileSync(process.env.GITHUB_OUTPUT, `version=${version}\nnpm_tag=${npmTag}\nprerelease=${prerelease}\n`);
  } catch (error) {
    console.error(error.message); // eslint-disable-line no-console
    process.exitCode = 1;
  }
}

module.exports = {resolveRelease};
