import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'
import { buildInfo } from './scripts/build-info.ts'
import { thirdPartyLicenses } from './scripts/third-party-licenses.ts'

export default defineConfig({
  root: 'playground',
  base: './', // relative assets: works at / (dev) and /office-engine/ (GitHub Pages)
  plugins: [react(), thirdPartyLicenses('dist-playground/THIRD_PARTY_LICENSES.txt')],
  define: buildInfo(),
  server: { port: 5173 },
  build: { outDir: '../dist-playground', emptyOutDir: true },
  worker: { format: 'es', plugins: () => [thirdPartyLicenses('dist-playground/THIRD_PARTY_LICENSES.txt')] },
})
