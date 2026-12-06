import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import { getHttpsServerOptions } from "office-addin-dev-certs";

export default defineConfig(async ({ command }) => {
  const https = command === "serve" ? await getHttpsServerOptions() : undefined;
  const configuredBase = process.env.VIZEXCEL_BASE_URL;
  const repositoryName = process.env.GITHUB_REPOSITORY?.split("/")[1];
  const productionPath = configuredBase
    ? new URL(configuredBase).pathname.replace(/\/?$/, "/")
    : `/${repositoryName ?? ""}/`;
  return {
    plugins: [react()],
    base: process.env.GITHUB_ACTIONS === "true"
      ? productionPath
      : configuredBase ? productionPath : "/",
    server: command === "serve" ? { https, port: 3000, strictPort: true } : undefined,
  };
});
