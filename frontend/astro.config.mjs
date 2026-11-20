import { defineConfig } from "astro/config";
import node from "@astrojs/node";

export default defineConfig({
  output: "server",
  // Keep the development toolbar out of an internal, review-only interface.
  devToolbar: { enabled: false },
  // The app does not use sessions. Astro otherwise enables a filesystem
  // session driver and embeds a build-machine path in the server output.
  session: false,
  adapter: node({ mode: "standalone" }),
  server: {
    host: true,
    port: 8529,
  },
});
