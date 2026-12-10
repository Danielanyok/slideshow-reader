import { mkdir, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildSamplePdf, buildSamplePptx } from './fixtures.mjs';

const root = join(dirname(fileURLToPath(import.meta.url)), '..', 'samples');
await mkdir(root, { recursive: true });
await writeFile(join(root, 'welcome.pptx'), await buildSamplePptx());
await writeFile(join(root, 'welcome.pdf'), buildSamplePdf());
console.log(`Wrote samples in ${root}`);
