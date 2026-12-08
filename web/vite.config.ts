import { readFileSync, writeFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { defineConfig, loadEnv, type Plugin } from 'vite';

/**
 * Origins allowed to embed the grid (docs/embedding.md): VITE_EMBED_ORIGINS,
 * comma-separated. Development defaults to the hub's dev origin; a build with
 * none set can't be framed at all.
 */
function embedOrigins(mode: string): string[] {
  const env = loadEnv(mode, process.cwd(), 'VITE_');
  const raw = env.VITE_EMBED_ORIGINS ?? process.env.VITE_EMBED_ORIGINS ?? (mode === 'development' ? 'http://127.0.0.1:5300,http://localhost:5300' : '');
  const list = raw.split(',').map((s) => s.trim()).filter(Boolean);
  for (const o of list) {
    const u = new URL(o);
    if ((u.protocol !== 'https:' && u.protocol !== 'http:') || u.origin !== o) throw new Error(`VITE_EMBED_ORIGINS: "${o}" isn't an origin like https://hub.example`);
  }
  return list;
}

const ancestors = (origins: string[]) => (origins.length ? origins.join(' ') : "'none'");

/** Make the deployed CSP's frame-ancestors match the embedding allow-list. */
function frameAncestors(origins: string[]): Plugin {
  return {
    name: 'frame-ancestors',
    apply: 'build',
    closeBundle() {
      const file = resolve(__dirname, 'dist/_headers');
      const text = readFileSync(file, 'utf8');
      const value = ancestors(origins);
      const out = text.replace(/^(\s*Content-Security-Policy:.*\bframe-ancestors )[^;\n]*/m, `$1${value}`);
      if (out === text && !text.includes(`frame-ancestors ${value}`)) throw new Error('_headers has no frame-ancestors in its Content-Security-Policy');
      writeFileSync(file, out);
    },
  };
}

export default defineConfig(({ mode }) => {
  const origins = embedOrigins(mode);
  return {
    define: { __EMBED_ORIGINS__: JSON.stringify(origins) },
    // Localhost only.
    server: { host: '127.0.0.1', port: 5199, strictPort: true, headers: { 'Content-Security-Policy': `frame-ancestors ${ancestors(origins)}` } },
    build: { target: 'es2022' },
    plugins: [frameAncestors(origins)],
  };
});
