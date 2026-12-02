import { copyFile, mkdir } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';

const source = resolve(process.cwd(), 'types/index.d.ts');
const target = resolve(process.cwd(), 'dist/PptxViewJS.d.ts');

await mkdir(dirname(target), { recursive: true });
await copyFile(source, target);
