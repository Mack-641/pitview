import { defineConfig } from 'vite';

// The page's CSP blocks WebSockets. Vite's dev server needs one for hot reload, so it is
// added only while serving (`npm run dev`), never in the built app.
const devCsp = {
  name: 'liteoffice-dev-csp',
  apply: 'serve',
  transformIndexHtml(html) {
    return html.replace('connect-src \'self\' ipc: http://ipc.localhost', 'connect-src \'self\' ipc: http://ipc.localhost ws://localhost:5173');
  },
};

// Tauri expects a fixed port and no screen clearing so Rust errors stay visible.
export default defineConfig({
  clearScreen: false,
  plugins: [devCsp],
  server: { port: 5173, strictPort: true, watch: { ignored: ['**/src-tauri/**'] } },
  envPrefix: ['VITE_', 'TAURI_ENV_'],
  build: {
    target: ['es2021', 'chrome105', 'safari15'],
    chunkSizeWarningLimit: 1200,
    sourcemap: false,
  },
});
