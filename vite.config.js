import { defineConfig, loadEnv } from "vite";

export default defineConfig(({ mode }) => ({
  server: {
    port: 5173,
    strictPort: true,
    proxy: {
      "/api": loadEnv(mode, process.cwd(), "DAYMARK_DEV_API_").DAYMARK_DEV_API_TARGET || "http://127.0.0.1:3001",
    },
  },
}));
