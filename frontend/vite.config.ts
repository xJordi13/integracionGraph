import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

const apiTarget = process.env.APP_HTTP || process.env.API_HTTP || "http://localhost:5100";
const port = Number(process.env.PORT || 5174);

export default defineConfig({
  plugins: [react()],
  server: {
    port,
    strictPort: true,
    proxy: {
      "/api": {
        target: apiTarget,
        changeOrigin: true
      }
    }
  }
});

