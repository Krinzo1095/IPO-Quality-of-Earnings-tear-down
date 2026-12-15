import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

// base "./" so the built site works on GitHub Pages under /<repo-name>/
export default defineConfig({
  plugins: [react()],
  base: "./",
});
