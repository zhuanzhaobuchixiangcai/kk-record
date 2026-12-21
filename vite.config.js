import { defineConfig } from 'vite';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

export default defineConfig({
  base: './',
  plugins: [{
    name: 'offline-version',
    transformIndexHtml(html) {
      // A single classic bundle also runs when the built file is opened directly.
      return html.replace(/<script>\s*if \(location\.protocol[\s\S]*?<\/script>/, '')
        .replace('type="module" crossorigin', 'defer')
        .replace('rel="stylesheet" crossorigin', 'rel="stylesheet"');
    },
    writeBundle({ dir }) {
      const sw = join(dir, 'sw.js');
      const hash = createHash('sha256');
      for (const asset of ['index.html','sw.js','manifest.webmanifest','icon.svg','hills.svg','sprout.svg','icon-192.png','icon-512.png']) {
        hash.update(readFileSync(join(dir, asset)));
      }
      writeFileSync(sw, readFileSync(sw,'utf8').replace('__BUILD_ID__', hash.digest('hex').slice(0,12)));
    }
  }]
});
