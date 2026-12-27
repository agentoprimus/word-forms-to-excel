import { buildSync } from 'esbuild'; import fs from 'fs';
const js = buildSync({ bundle: true, write: false, format: 'iife', target: 'es2022', legalComments: 'none', minify: true, entryPoints: ['src/ui.mjs'] }).outputFiles[0].text.replace(/<\/script/gi, '<\\/script');
fs.mkdirSync('dist', { recursive: true }); fs.writeFileSync('dist/word-forms-to-excel.html', fs.readFileSync('src/page.html', 'utf8').replace('/*APP*/', () => js));
