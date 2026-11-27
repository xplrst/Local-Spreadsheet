import tailwindcss from '@tailwindcss/vite';
import react from '@vitejs/plugin-react';
import path from 'path';
import {defineConfig} from 'vite';

export default defineConfig(() => {
  return {
    plugins: [react(), tailwindcss()],
    resolve: {
      dedupe: [
        '@wendellhu/redi',
        '@univerjs/core',
        '@univerjs/design',
        '@univerjs/engine-formula',
        '@univerjs/engine-render',
        '@univerjs/presets',
        '@univerjs/sheets',
        '@univerjs/sheets-formula',
        '@univerjs/sheets-ui',
        '@univerjs/ui',
        'react',
        'react-dom'
      ],
      alias: {
        '@': path.resolve(__dirname, '.'),
      },
    },
    optimizeDeps: {
      include: [
        'async-lock',
        'fast-diff',
        'prop-types',
        'localforage',
        'ot-json1',
        'ot-text-unicode',
        'numfmt',
        'rbush',
        'kdbush'
      ],
    },
    build: {
      outDir: 'dist',
      emptyOutDir: true,
      chunkSizeWarningLimit: 8500,
    },
    server: {
      // HMR is disabled in AI Studio via DISABLE_HMR env var.
      // Do not modifyâfile watching is disabled to prevent flickering during agent edits.
      hmr: process.env.DISABLE_HMR !== 'true',
      // Disable file watching when DISABLE_HMR is true to save CPU during agent edits.
      watch: process.env.DISABLE_HMR === 'true' ? null : {
        ignored: ['**/data/**'],
      },
    },
  };
});
