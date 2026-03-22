import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import tailwindcss from '@tailwindcss/vite'
import { nodePolyfills } from 'vite-plugin-node-polyfills'

import { exec } from 'child_process'

// https://vite.dev/config/
export default defineConfig({
  plugins: [
    react(),
    tailwindcss(),
    nodePolyfills(),
    {
      name: 'app-launcher',
      configureServer(server) {
        server.middlewares.use((req, res, next) => {
          if (req.url === '/api/launch') {
            let body = '';
            req.on('data', chunk => { body += chunk; });
            req.on('end', () => {
              try {
                const bodyJson = JSON.parse(body);
                const appName = (bodyJson.app || "").toLowerCase().trim();
                const port = bodyJson.port;

                if (port) {
                    console.log(`[Launcher] Opening localhost:${port}`);
                    exec(`start http://localhost:${port}`);
                    res.statusCode = 200;
                    res.end(JSON.stringify({ success: true, message: `Opening localhost:${port}` }));
                    return;
                }

                const apps = {
                  "chrome": "start chrome",
                  "vs code": "code",
                  "vscode": "code",
                  "notepad": "notepad",
                  "calculator": "calc",
                  "file explorer": "explorer",
                  "explorer": "explorer",
                  "edge": "start msedge",
                  "msedge": "start msedge",
                  "settings": "start ms-settings:",
                  "control panel": "control",
                  "paint": "mspaint",
                  "cmd": "start cmd",
                  "powershell": "start powershell"
                };
                
                let command = apps[appName];
                
                // Dynamic handling if not in predefined list
                if (!command && appName.length > 0) {
                  console.log(`[Launcher] Dynamic execution for: ${appName}`);
                  command = `start ${appName}`;
                }

                if (command) {
                  console.log(`[Launcher] Executing: ${command}`);
                  exec(command, (err) => {
                    if (err) console.error(`[Launcher] Error: ${err.message}`);
                  });
                  res.statusCode = 200;
                  res.end(JSON.stringify({ success: true, message: `Launching ${appName}` }));
                } else {
                  res.statusCode = 404;
                  res.end(JSON.stringify({ success: false, error: 'Target not identified' }));
                }
              } catch (e) {
                res.statusCode = 500;
                res.end(JSON.stringify({ success: false, error: 'Invalid payload or server error' }));
              }
            });
            return;
          }
          next();
        });
      }
    }
  ],
  resolve: {
    dedupe: ['@mui/material', '@mui/icons-material', '@emotion/react', '@emotion/styled']
  }
})
