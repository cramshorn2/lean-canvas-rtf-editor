import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import tailwindcss from "@tailwindcss/vite";
import tsconfigPaths from "vite-tsconfig-paths";

// GitHub Pages serves the project at https://<user>.github.io/<repo>/, so assets
// need the repository name as base path. Override with VITE_BASE=/ for a custom
// domain or a <user>.github.io root repository.
const base = process.env.VITE_BASE ?? "/lean-canvas-rtf-editor/";

export default defineConfig({
  base,
  plugins: [react(), tailwindcss(), tsconfigPaths()],
  build: { outDir: "dist" },
});
