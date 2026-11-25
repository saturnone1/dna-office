import path from "path"
import tailwindcss from "@tailwindcss/vite"
import react from "@vitejs/plugin-react"
import { defineConfig } from "vite"

// https://vite.dev/config/
export default defineConfig({
  build: {
    rollupOptions: {
      input: {
        main: path.resolve(__dirname, "index.html"),
        officejs: path.resolve(__dirname, "officejs.html"),
      },
    },
  },
  plugins: [react(), tailwindcss()],
  // Browser dev is only for pure UI work (actions need the native host) —
  // keep the port pinned so links/docs stay stable.
  server: {
    port: 5173,
    strictPort: true,
  },
  resolve: {
    alias: {
      "@": path.resolve(__dirname, "./src"),
    },
  },
})
