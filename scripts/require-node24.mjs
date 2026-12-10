// Builds need Node 24 (tsdown requires Node ^22.18); the published package itself supports Node >=22.12.
const major = Number(process.versions.node.split('.')[0])
if (major < 24) {
  console.error('Use Node 24 for builds (nvm use 24)')
  process.exit(1)
}
