import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

// Relative base "./" so the same build works at a site root (Vercel)
// and under /<repo-name>/ on GitHub Pages.
export default defineConfig({
  plugins: [react()],
  base: "./",
});
