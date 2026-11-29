import { defineConfig } from 'vitest/config';
import react from '@vitejs/plugin-react';

// the page is served from the host's own origin, so its requests go to /api of that origin. In development, Vite serves the page and passes /api on to
// the host: RDWEB_HOST names it, http://localhost:5000 by default.
const host = process.env.RDWEB_HOST ?? 'http://localhost:5000';

export default defineConfig({
  plugins: [react()],
  // the repository's assets: the sprites, the background and the icon, which the RDForms window shows too.
  publicDir: '../assets',
  server: {
    proxy: { '/api': host },
  },
  test: {
    environment: 'node',
  },
});
