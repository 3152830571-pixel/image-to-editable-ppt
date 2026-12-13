/** Inventory only the requested source images and prepare editable task files. */
import fs from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { createRequire } from 'node:module';
import path from 'node:path';

const { imageSize } = createRequire(import.meta.url)('image-size');
const [dest, ...files] = process.argv.slice(2);
if (!files.length) throw new Error('Usage: node scripts/prepare.mjs NEW_DIR page1.png [page2.jpg ...]');
const pages = [];
for (const file of files) {
  const bytes = await fs.readFile(file);
  const { width, height, type } = imageSize(bytes);
  if (!['png', 'jpg'].includes(type) || !width || !height) throw new Error('Use PNG or JPEG: ' + file);
  pages.push({
    sourceImage: path.basename(file), sha256: createHash('sha256').update(bytes).digest('hex'),
    pixels: [width, height], expectedText: [], tables: [],
  });
}
const [w, h] = pages[0].pixels;
if (pages.some(({ pixels: [x, y] }) => Math.abs((x / y) / (w / h) - 1) > 0.01)) {
  console.warn('Different aspect ratios. Choose a common canvas and preserve proportions.');
}
const spec = {
  width: 7.5 * w / h, height: 7.5, font: 'Microsoft YaHei',
  slides: pages.map(() => ({ objects: [] })),
};
await fs.mkdir(path.dirname(path.resolve(dest)), { recursive: true });
await fs.mkdir(dest);
for (const [name, data] of [['content', { pages }], ['spec', spec]]) {
  await fs.writeFile(path.join(dest, name + '.json'), JSON.stringify(data, null, 2) + '\n', { flag: 'wx' });
}
console.log('Prepared ' + pages.length + ' pages. Inspect images and fill the transcript and layout.');
