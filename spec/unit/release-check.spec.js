const {resolveRelease} = require('../../.github/scripts/release-check');

describe('release-check', () => {
  it('takes a stable version from the tag and leaves the npm tag empty, so npm guards "latest"', () => {
    expect(resolveRelease('v4.4.0')).to.deep.equal({
      version: '4.4.0',
      npmTag: '',
      prerelease: false,
    });
  });
  it('sends prereleases to "next"', () => {
    expect(resolveRelease('v4.5.0-beta.1')).to.deep.equal({
      version: '4.5.0-beta.1',
      npmTag: 'next',
      prerelease: true,
    });
  });
  it('rejects tags that are not "v" plus a plain semver version', () => {
    [
      '4.4.0',
      'v4.4',
      'v4.4.0+build-5',
      'v04.4.0',
      'v4.4.0-',
      'v4.4.0-rc..1',
      'v4.5.0-beta.01',
      'v4.5.0-01',
      'vnext',
      '',
      undefined,
    ].forEach(tag => {
      expect(() => resolveRelease(tag), String(tag)).to.throw(
        'Invalid release tag'
      );
    });
  });
});
