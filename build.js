import { build } from 'esbuild'
import { copyFile } from 'node:fs/promises'

await build({
  entryPoints: ['app.js'],
  bundle: true,
  outfile: 'dist/app.js',
})


await copyFile('index.html', 'dist/index.html')
await copyFile('_headers', 'dist/_headers')
await copyFile('styles.css', 'dist/styles.css')
await copyFile('upload-icon.svg', 'dist/upload-icon.svg')