// Render with locally installed Yekan Bakh. See TEMPLATE-fa.md for setup.
import path from 'node:path';
import {fileURLToPath, pathToFileURL} from 'node:url';
import {access} from 'node:fs/promises';
const root=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const [input,output]=process.argv.slice(2);
if(!input || !output) throw new Error('Usage: node tools/render_yekan.mjs INPUT.docx OUTPUT.pdf');
const engine=path.join(root,'.cache/renderer/node_modules/@deepseek-ai/libreoffice-kit/lib/index.js');
await access(engine);await access(path.join(root,'font/YekanBakh-Regular.ttf'));
const {createConverter}=await import(pathToFileURL(engine).href);
const c=await createConverter({timeoutMs:120000,fontDirectories:[path.join(root,'font'),'/usr/share/fonts/truetype']});
try {
  const result=await c.render({inputPath:path.resolve(input),outputPath:path.resolve(output)});
  console.log(JSON.stringify(result,null,2));
  if(result.missingFonts.length)process.exitCode=2;
} finally { await c.dispose(); }
