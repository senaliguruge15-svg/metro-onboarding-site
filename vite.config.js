import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import { viteSingleFile } from 'vite-plugin-singlefile'
// "standalone" builds one HTML file that opens by double-click, in local mode.
export default defineConfig(({ mode }) => ({
  plugins: [react(), ...(mode === 'standalone' ? [viteSingleFile()] : [])],
  build: { outDir: mode === 'standalone' ? 'dist-standalone' : 'dist' }
}))
