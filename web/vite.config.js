import { defineConfig } from 'vite';
import { cpSync } from 'node:fs';
import { resolve } from 'node:path';

const outDir = resolve('../formula_editor/static');

export default defineConfig({
  build: {
    outDir,
    emptyOutDir: true,
    chunkSizeWarningLimit: 1200,
    rollupOptions: {
      output: {
        manualChunks(id) {
          if (!id.includes('node_modules')) return undefined;
          if (id.includes('mathlive')) return 'vendor-mathlive';
          if (id.includes('antd') || id.includes('rc-') || id.includes('@ant-design')) return 'vendor-ui';
          return 'vendor-core';
        },
      },
    },
  },
  plugins: [{
    name: 'local-mathlive-assets',
    closeBundle() {
      for (const folder of ['fonts', 'sounds']) {
        cpSync(resolve('node_modules/mathlive', folder), resolve(outDir, folder), { recursive: true });
      }
    },
  }],
});
