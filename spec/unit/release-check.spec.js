const {resolveRelease} = require('../../.github/scripts/release-check');

describe('release-check', () => {
  it('takes a stable version from the tag and leaves the npm tag empty, so npm guards "latest"', () => {
    expect(resolveRelease('v4.4.0', [])).to.deep.equal({
      version: '4.4.0',
      npmTag: '',
      prerelease: false,
    });
  });
  it('sends prereleases to "next" once a stable version is published', () => {
    expect(
      resolveRelease('v5.1.0-beta.1', ['5.0.0-rc0', '5.0.0'])
    ).to.deep.equal({
      version: '5.1.0-beta.1',
      npmTag: 'next',
      prerelease: true,
    });
  });
  it('makes prereleases the default install while there is no stable version', () => {
    expect(
      resolveRelease('v5.0.0-rc0', ['0.0.0-stage', '4.4.0-rc.0'])
    ).to.deep.equal({
      version: '5.0.0-rc0',
      npmTag: 'latest',
      prerelease: true,
    });
  });
  it('sends prereleases of an older version line to "next" while there is no stable version', () => {
    expect(
      resolveRelease('v4.4.0-rc.1', ['0.0.0-stage', '5.0.0-rc0'])
    ).to.deep.equal({
      version: '4.4.0-rc.1',
      npmTag: 'next',
      prerelease: true,
    });
  });
  it('orders prereleases as semver does', () => {
    // ascending, see https://semver.org/#spec-item-11
    const versions = [
      '1.0.0-1',
      '1.0.0-2',
      '1.0.0-10',
      '1.0.0-alpha',
      '1.0.0-alpha.1',
      '1.0.0-alpha.beta',
      '1.0.0-beta',
      '1.0.0-beta.2',
      '1.0.0-beta.11',
      '1.0.0-rc.1',
      '1.0.1-alpha',
      '1.2.0-alpha',
      '1.10.0-alpha',
      '2.0.0-alpha',
    ];
    versions.slice(1).forEach((higher, index) => {
      const lower = versions[index];
      expect(
        resolveRelease(`v${higher}`, [lower]).npmTag,
        `${higher} after ${lower}`
      ).to.equal('latest');
      expect(
        resolveRelease(`v${lower}`, [higher]).npmTag,
        `${lower} after ${higher}`
      ).to.equal('next');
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
      expect(() => resolveRelease(tag, []), String(tag)).to.throw(
        'Invalid release tag'
      );
    });
  });
});
