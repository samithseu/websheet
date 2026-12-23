import { execSync } from "node:child_process";
import tailwindcss from "@tailwindcss/vite";
import react from "@vitejs/plugin-react";
import { VitePWA } from "vite-plugin-pwa";
import { defineConfig, lazyPlugins, type Plugin } from "vite-plus";
import path from "path";

function getCommitHash(): string {
  // 1. Explicit override
  if (process.env.VITE_COMMIT_HASH) {
    return process.env.VITE_COMMIT_HASH.trim().slice(0, 7);
  }

  // 2. CI environment variables
  const ciSha =
    process.env.GITHUB_SHA || process.env.CF_PAGES_COMMIT_SHA || process.env.VERCEL_GIT_COMMIT_SHA;

  if (ciSha) {
    return ciSha.slice(0, 7);
  }

  // 3. Local git repository
  try {
    return execSync("git rev-parse --short HEAD", {
      encoding: "utf8",
      stdio: ["ignore", "pipe", "ignore"],
    }).trim();
  } catch {
    // 4. Safe fallback when .git is absent (zip download, Docker, etc.)
    return "dev";
  }
}

function xSpreadsheetHooksPlugin(): Plugin {
  const TARGET_RE = /x-data-spreadsheet[\\/]dist[\\/]xspreadsheet\.js(?:$|\?)/;
  let seen = false;
  let patched = false;

  const replaceExact = (
    src: string,
    anchor: string,
    replacement: string,
    label: string,
  ): string => {
    const idx = src.indexOf(anchor);
    if (idx === -1) {
      throw new Error(`[xSpreadsheetHooksPlugin] Anchor not found: ${label}`);
    }
    if (src.indexOf(anchor, idx + anchor.length) !== -1) {
      throw new Error(`[xSpreadsheetHooksPlugin] Ambiguous anchor (multiple matches): ${label}`);
    }
    return src.slice(0, idx) + replacement + src.slice(idx + anchor.length);
  };

  return {
    name: "websheet-xspreadsheet-hooks",
    enforce: "pre",
    transform(code, id) {
      if (!TARGET_RE.test(id)) return null;
      seen = true;
      let out = code;

      // 1. Expose formula registry & hook setters on window.__websheetXSpreadsheet
      out = replaceExact(
        out,
        "We={};",
        `We={};var __wsHooks=typeof window!=="undefined"?(window.__websheetXSpreadsheet=window.__websheetXSpreadsheet||{formulas:Ne,formulaMap:We,evaluator:null,cellImageRenderer:null,canvasTheme:null,setEvaluator:function(fn){__wsHooks.evaluator=fn},setCellImageRenderer:function(fn){__wsHooks.cellImageRenderer=fn},setCanvasTheme:function(p){__wsHooks.canvasTheme=p;if(p){Je.fillStyle=p.headerBg;Ge.fillStyle=p.canvasBg;Ge.strokeStyle=p.gridLine}else{Je.fillStyle="#f4f5f8";Ge.fillStyle="#fff";Ge.strokeStyle="#e6e6e6"}}}):null;`,
        "formulaMap We={}",
      );

      // 2. Hook Draw.prototype.resize to skip backing-store reallocation when dimensions are unchanged
      out = replaceExact(
        out,
        `key:"resize",value:function(t,e){this.el.style.width="".concat(t,"px"),this.el.style.height="".concat(e,"px"),this.el.width=xe(t),this.el.height=xe(e)}`,
        `key:"resize",value:function(t,e){var _sw="".concat(t,"px"),_sh="".concat(e,"px"),_w=xe(t),_h=xe(e);this.el.style.width!==_sw&&(this.el.style.width=_sw),this.el.style.height!==_sh&&(this.el.style.height=_sh),this.el.width!==_w&&(this.el.width=_w),this.el.height!==_h&&(this.el.height=_h)}`,
        "Draw.resize",
      );

      // 3. Hook formula evaluation + clipped in-cell image rendering + dark-aware default cell paint inside renderCell (tn)
      out = replaceExact(
        out,
        `h.bgcolor=f.bgcolor,void 0!==f.border&&(h.setBorders(f.border),t.strokeBorders(h)),t.rect(h,function(){var i="";i=e.settings.evalPaused?s.text||"":ze.render(s.text||"",We,function(t,n){return e.getCellTextOrDefault(n,t)}),f.format&&(i=$e[f.format].render(i));var o=Object.assign({},f.font);o.size=function(t){for(var e=0;e<Pe.length;e+=1){var n=Pe[e];if(n.pt===t)return n.px}return t}(o.size),t.text(i,h,{align:f.align,valign:f.valign,font:o,color:f.color,strike:f.strike,underline:f.underline},f.textwrap),e.validations.getError(n,r)&&t.error(h),u&&t.frozen(h)})`,
        `var __wsTheme=__wsHooks&&__wsHooks.canvasTheme;var __wsBg=f.bgcolor;if(__wsTheme&&__wsTheme.mode==="dark"&&typeof __wsBg==="string"&&(__wsBg.toLowerCase()==="#ffffff"||__wsBg.toLowerCase()==="#fff")){__wsBg=__wsTheme.defaultCellBg}var __wsColor=f.color;if(__wsTheme&&__wsTheme.mode==="dark"&&typeof __wsColor==="string"&&(__wsColor.toLowerCase()==="#0a0a0a"||__wsColor.toLowerCase()==="#000000"||__wsColor.toLowerCase()==="#000")){__wsColor=__wsTheme.defaultCellText}h.bgcolor=__wsBg,void 0!==f.border&&(h.setBorders(f.border),t.strokeBorders(h)),t.rect(h,function(){var __wsDrawnImg=!1;if(s.image&&__wsHooks&&__wsHooks.cellImageRenderer){__wsHooks.cellImageRenderer(t.ctx,h,s,e,c,r);__wsDrawnImg=!0}var i="";i=e.settings.evalPaused?s.text||"":(__wsHooks&&__wsHooks.evaluator?__wsHooks.evaluator(s.text||"",e,c,r):ze.render(s.text||"",We,function(t,n){return e.getCellTextOrDefault(n,t)})),f.format&&(i=$e[f.format].render(i));var o=Object.assign({},f.font);o.size=function(t){for(var e=0;e<Pe.length;e+=1){var n=Pe[e];if(n.pt===t)return n.px}return t}(o.size),(__wsDrawnImg&&!i)||t.text(i,h,{align:f.align,valign:f.valign,font:o,color:__wsColor,strike:f.strike,underline:f.underline},f.textwrap),e.validations.getError(n,r)&&t.error(h),u&&t.frozen(h)})`,
        "renderCell tn",
      );

      // 4. Hook header selection tint (nn)
      out = replaceExact(
        out,
        `i.attr({fillStyle:"rgba(75, 137, 255, 0.08)"}).fillRect(t,e,n,r)`,
        `i.attr({fillStyle:(__wsHooks&&__wsHooks.canvasTheme?__wsHooks.canvasTheme.selectionHeaderTint:"rgba(75, 137, 255, 0.08)")}).fillRect(t,e,n,r)`,
        "header selection tint nn",
      );

      // 5. Hook header text/border colors & hidden indicator (rn)
      out = replaceExact(
        out,
        `fillStyle:"#585757",lineWidth:Se(),strokeStyle:"#e6e6e6"`,
        `fillStyle:(__wsHooks&&__wsHooks.canvasTheme?__wsHooks.canvasTheme.headerText:"#585757"),lineWidth:Se(),strokeStyle:(__wsHooks&&__wsHooks.canvasTheme?__wsHooks.canvasTheme.gridLine:"#e6e6e6")`,
        "header text/grid rn",
      );

      // 6. Hook corner box fill in table render
      out = replaceExact(
        out,
        `n.attr({fillStyle:"#f4f5f8"}).fillRect(0,0,t,e)`,
        `n.attr({fillStyle:(__wsHooks&&__wsHooks.canvasTheme?__wsHooks.canvasTheme.headerBg:"#f4f5f8")}).fillRect(0,0,t,e)`,
        "table corner box fill",
      );

      patched = true;
      return { code: out, map: null };
    },
    buildEnd() {
      if (seen && !patched) {
        throw new Error("[xSpreadsheetHooksPlugin] Saw xspreadsheet.js but failed to patch it.");
      }
    },
  };
}

// https://vite.dev/config/
export default defineConfig({
  test: {
    environment: "happy-dom",
    include: ["src/**/*.test.ts", "src/**/*.test.tsx"],
  },
  optimizeDeps: {
    exclude: ["x-data-spreadsheet"],
  },
  define: {
    "import.meta.env.VITE_COMMIT_HASH": JSON.stringify(getCommitHash()),
  },
  staged: {
    "*": "vp check --fix",
  },
  fmt: {},
  lint: {
    plugins: ["react", "typescript", "oxc", "jsx-a11y"],
    rules: {
      "react/rules-of-hooks": "error",
      "react/only-export-components": [
        "warn",
        {
          allowConstantExport: true,
        },
      ],
      "vite-plus/prefer-vite-plus-imports": "error",
    },
    options: {
      typeAware: true,
      typeCheck: true,
    },
    jsPlugins: [
      {
        name: "vite-plus",
        specifier: "vite-plus/oxlint-plugin",
      },
    ],
  },
  plugins: lazyPlugins(() => [
    xSpreadsheetHooksPlugin(),
    tailwindcss(),
    react({ compiler: true }),
    VitePWA({
      registerType: "autoUpdate",
      includeAssets: [
        "favicon.svg",
        "pwa-192x192.png",
        "pwa-512x512.png",
        "pwa-maskable-512x512.png",
      ],
      manifest: {
        name: "WebSheet",
        short_name: "WebSheet",
        description: "100% Private In-Browser Spreadsheet Editor",
        theme_color: "#ffffff",
        background_color: "#fafafa",
        display: "standalone",
        orientation: "any",
        icons: [
          {
            src: "pwa-192x192.png",
            sizes: "192x192",
            type: "image/png",
          },
          {
            src: "pwa-512x512.png",
            sizes: "512x512",
            type: "image/png",
          },
          {
            src: "pwa-maskable-512x512.png",
            sizes: "512x512",
            type: "image/png",
            purpose: "maskable",
          },
        ],
      },
      workbox: {
        globPatterns: ["**/*.{js,css,ico,png,svg}"],
        globIgnores: ["**/og-image.*"],
        navigateFallback: null,
        cleanupOutdatedCaches: true,
        clientsClaim: true,
        skipWaiting: true,
        runtimeCaching: [
          {
            urlPattern: ({ request }) => request.mode === "navigate",
            handler: "NetworkFirst",
            options: {
              cacheName: "pages-cache",
              networkTimeoutSeconds: 3,
              matchOptions: {
                ignoreSearch: true,
              },
              cacheableResponse: {
                statuses: [0, 200],
              },
            },
          },
        ],
      },
    }),
  ]),
  base: process.env.BASE_URL || "./",
  resolve: {
    alias: [
      {
        find: /^x-data-spreadsheet$/,
        replacement: path.resolve(
          import.meta.dirname,
          "node_modules/x-data-spreadsheet/dist/xspreadsheet.js",
        ),
      },
    ],
  },
  build: {
    chunkSizeWarningLimit: 600,
    rollupOptions: {
      output: {
        manualChunks(id) {
          if (id.includes("node_modules/xlsx")) {
            return "vendor-xlsx";
          }
          if (id.includes("node_modules/x-data-spreadsheet")) {
            return "vendor-xspreadsheet";
          }
          if (id.includes("node_modules/react") || id.includes("node_modules/react-dom")) {
            return "vendor-react";
          }
        },
      },
    },
  },
});
