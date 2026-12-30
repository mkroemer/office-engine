import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'

/** fixture app for the browser tests (e2e/): samples come from the playground */
export default defineConfig({
  root: 'e2e/app',
  publicDir: '../../playground/public',
  plugins: [react()],
  // (a version of its own, so that the tests read the same About on every checkout)
  define: { __OE_VERSION__: JSON.stringify('9.8.7') },
  logLevel: 'error',
  worker: { format: 'es' },
})
