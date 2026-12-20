import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
const proxy = { '/_api': { target: 'https://hopdongthuephong.floot.app', changeOrigin: true } };
export default defineConfig({ plugins: [react()], server: { proxy }, preview: { proxy } });
