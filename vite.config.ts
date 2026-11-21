import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import tailwindcss from '@tailwindcss/vite';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

function resolveHttpsConfig() {
  const certDir = path.join(os.homedir(), '.office-addin-dev-certs');
  const localCertDir = path.resolve(__dirname, '.certs');

  const candidates = [
    {
      key: path.join(certDir, 'localhost.key'),
      cert: path.join(certDir, 'localhost.crt'),
    },
    {
      key: path.join(localCertDir, 'localhost.key'),
      cert: path.join(localCertDir, 'localhost.crt'),
    },
  ];

  for (const c of candidates) {
    if (fs.existsSync(c.key) && fs.existsSync(c.cert)) {
      return {
        key: fs.readFileSync(c.key),
        cert: fs.readFileSync(c.cert),
      };
    }
  }
  return undefined;
}

export default defineConfig({
  base: './',
  plugins: [react(), tailwindcss()],
  server: {
    port: 3000,
    strictPort: true,
    https: resolveHttpsConfig(),
    headers: {
      'Access-Control-Allow-Origin': '*',
    },
  },
  build: {
    rollupOptions: {
      input: {
        main: path.resolve(__dirname, 'index.html'),
        commands: path.resolve(__dirname, 'commands.html'),
      },
    },
  },
});
