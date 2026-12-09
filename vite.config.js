import { defineConfig } from 'vite';

export default defineConfig({
  base: './',
  build: {
    target: 'esnext',
    outDir: 'dist',
    sourcemap: false
  },
  optimizeDeps: {
    esbuildOptions: {
      target: 'esnext'
    }
  }
});
