import { defineConfig } from "vite";
export default defineConfig({
  // The installed-package example resolves its imports from the smoke test tarball.
  optimizeDeps: {
    entries: [
      "index.html",
      "examples/react/index.html",
      "examples/vue/index.html",
    ],
  },
  define: {
    __VUE_OPTIONS_API__: true,
    __VUE_PROD_DEVTOOLS__: false,
    __VUE_PROD_HYDRATION_MISMATCH_DETAILS__: false,
  },
});
