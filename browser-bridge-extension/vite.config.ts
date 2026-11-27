import { resolve } from 'node:path';
import { defineConfig } from 'vite';

/**
 * Separate build for the unpacked development extension: `npm run bridge:build` writes
 * browser-bridge-extension/dist (manifest.json, popup.html/css, popup.js, background.js). Not part of the Studio
 * bundle and never exported. Minification is off so the injected function stays readable and auditable.
 */
export default defineConfig({
  root: __dirname,
  publicDir: resolve(__dirname, 'public'),
  build: {
    outDir: resolve(__dirname, 'dist'),
    emptyOutDir: true,
    target: 'es2022',
    minify: false,
    sourcemap: false,
    modulePreload: false,
    rollupOptions: {
      input: { popup: resolve(__dirname, 'src/popup.ts'), background: resolve(__dirname, 'src/background.ts') },
      output: { entryFileNames: '[name].js', chunkFileNames: 'shared-[hash].js', format: 'es' },
    },
  },
});
