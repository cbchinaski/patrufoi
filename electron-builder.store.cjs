// Microsoft Store package (MSIX/APPX). Identity values come from Partner Center > Product identity.
// The Store signs the package; it is not meant for direct download.
const { build, version } = require('./package.json');

const identityName = process.env.PATRUFOI_STORE_IDENTITY;
const publisher = process.env.PATRUFOI_STORE_PUBLISHER;
const publisherDisplayName = process.env.PATRUFOI_STORE_PUBLISHER_NAME;
if (!identityName || !publisher || !publisherDisplayName) {
  throw new Error(
    'Set PATRUFOI_STORE_IDENTITY, PATRUFOI_STORE_PUBLISHER and PATRUFOI_STORE_PUBLISHER_NAME (see docs/store/README.md).',
  );
}

if (version.startsWith('0.')) {
  throw new Error(`The Microsoft Store does not accept versions that start with 0 (current: ${version}).`);
}

module.exports = {
  ...build,
  // A package only offers its file types, so .txt stays with Notepad (see build/installer.nsh).
  fileAssociations: [
    ...build.fileAssociations,
    { ext: 'txt', name: 'PatruFoi.Text', description: 'Document text', icon: 'build/modul-scriitor.ico' },
  ],
  extraMetadata: {
    description: 'Documente, PDF, prezentări și foi de calcul, 100% pe calculatorul tău. Fără cont, fără internet.',
  },
  directories: { ...build.directories, output: 'release/store' },
  win: { ...build.win, target: ['appx'] },
  appx: {
    applicationId: 'PatruFoi',
    identityName,
    publisher,
    publisherDisplayName,
    displayName: 'PatruFoi',
    languages: ['ro-RO'],
    backgroundColor: 'transparent',
    showNameOnTiles: true,
    minVersion: '10.0.17763.0',
    maxVersionTested: '10.0.26100.0',
    artifactName: 'PatruFoi-${version}-${arch}-store.${ext}',
  },
};
