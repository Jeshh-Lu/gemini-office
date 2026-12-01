import { defineConfig } from "vite";
import * as devCerts from "office-addin-dev-certs";
import { resolve } from "path";

export default defineConfig(async ({ command }) => {
  let httpsOptions: { key: Buffer | string; cert: Buffer | string } | undefined;

  if (command === "serve") {
    try {
      const certs = await devCerts.getHttpsServerOptions();
      httpsOptions = {
        key: certs.key,
        cert: certs.cert,
      };
    } catch (err) {
      console.warn(
        "No se pudieron cargar los certificados HTTPS de Office automáticamente. Ejecuta 'npm run certs' primero.",
        err
      );
    }
  }

  return {
    base: "./",
    server: {
      host: "localhost",
      port: 3000,
      strictPort: true,
      https: httpsOptions,
      headers: {
        "Access-Control-Allow-Origin": "*",
      },
    },
    build: {
      outDir: "dist",
      emptyOutDir: true,
      rollupOptions: {
        input: {
          taskpane: resolve(__dirname, "taskpane.html"),
          commands: resolve(__dirname, "commands.html"),
        },
      },
    },
  };
});
