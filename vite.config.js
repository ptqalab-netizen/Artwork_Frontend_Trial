import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

// base: "./" makes asset paths relative, so the build works whether it's served
// from a domain root (Netlify) or a subfolder (GitHub Pages /repo-name/).
export default defineConfig({
  plugins: [react()],
  base: "./",
});
