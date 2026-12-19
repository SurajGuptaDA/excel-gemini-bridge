import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

const certDir = path.join(os.homedir(), ".office-addin-dev-certs");

export default defineConfig({
  plugins: [react()],
  server: {
    host: "localhost",
    port: 3000,
    https: {
      cert: fs.readFileSync(path.join(certDir, "localhost.crt")),
      key: fs.readFileSync(path.join(certDir, "localhost.key")),
    },
  },
});
