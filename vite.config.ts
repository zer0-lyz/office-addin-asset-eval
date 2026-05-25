import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import * as devCerts from "office-addin-dev-certs";
import { resolve } from "node:path";

export default defineConfig(async ({ command }) => {
  const httpsOptions = command === "serve" ? await devCerts.getHttpsServerOptions() : undefined;

  return {
    plugins: [react()],
    server:
      command === "serve"
        ? {
            host: "0.0.0.0",
            port: 3000,
            https: httpsOptions,
            proxy: {
              "/api": {
                target: "http://127.0.0.1:8789",
                changeOrigin: true,
                secure: false
              }
            }
          }
        : undefined,
    preview: {
      host: "0.0.0.0",
      port: 4173
    },
    build: {
      rollupOptions: {
        input: {
          taskpane: resolve(__dirname, "index.html"),
          commands: resolve(__dirname, "commands.html")
        }
      }
    }
  };
});
