import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import { viteSingleFile } from 'vite-plugin-singlefile'
// Publish under the repository path on GitHub Pages.
export default defineConfig(({ mode }) => ({
  base: mode === 'standalone' ? './' : '/metro-onboarding-site/',
  plugins: [react(), ...(mode === 'standalone' ? [viteSingleFile()] : [])],
  build: { outDir: mode === 'standalone' ? 'dist-standalone' : 'dist' }
}))
