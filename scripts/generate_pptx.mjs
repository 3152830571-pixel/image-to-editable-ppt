/** Build only from local, reviewed layout data. All dimensions are inches. */
import fs from 'node:fs/promises';
import path from 'node:path';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const PptxGenJS = require('pptxgenjs');
const JSZip = require('jszip');
const { imageSize } = require('image-size');

function check(condition, message) {
  if (!condition) throw new Error(message);
}

const [input, target] = process.argv.slice(2);
check(input && target && /\.pptx$/i.test(target),
  'Usage: node scripts/generate_pptx.mjs spec.json output.pptx');
const root = await fs.realpath(path.dirname(path.resolve(input)));
const spec = JSON.parse((await fs.readFile(input, 'utf8')).replace(/^\uFEFF/, ''));
const positive = n => Number.isFinite(n) && n > 0;
check(positive(spec.width) && positive(spec.height), 'Invalid page size');
check(Array.isArray(spec.slides) && spec.slides.length, 'Expected slides');

const pptx = new PptxGenJS();
pptx.defineLayout({ name: 'TASK', width: spec.width, height: spec.height });
pptx.layout = 'TASK';
pptx.author = 'Image to Editable PPT';
pptx.title = spec.title || 'Editable slides';
pptx.subject = spec.subject || '';
const fontFace = spec.font || 'Microsoft YaHei';
pptx.theme = { headFontFace: fontFace, bodyFontFace: fontFace, lang: 'zh-CN' };

async function addImage(slide, item, opt) {
  const file = await fs.realpath(path.resolve(root, item.path));
  const relative = path.relative(root, file);
  check(!relative.startsWith('..') && !path.isAbsolute(relative), 'Image must be inside spec directory');
  const bytes = await fs.readFile(file);
  const size = imageSize(bytes);
  check(['png', 'jpg'].includes(size.type), 'Use PNG or JPEG assets');
  const scale = Math.min(opt.w / size.width, opt.h / size.height);
  const w = size.width * scale, h = size.height * scale;
  check(w * h < spec.width * spec.height * 0.94, 'A full-slide screenshot is not an editable reconstruction');
  const mime = size.type === 'jpg' ? 'jpeg' : 'png';
  slide.addImage({
    ...opt, x: opt.x + (opt.w - w) / 2, y: opt.y + (opt.h - h) / 2, w, h,
    data: 'data:image/' + mime + ';base64,' + bytes.toString('base64'),
  });
}

function addTable(slide, item, opt) {
  check(Array.isArray(item.rows) && item.rows[0]?.length &&
    item.rows.every(row => Array.isArray(row) && row.length === item.rows[0].length),
  'Expected rectangular table');
  const rows = item.rows.map(row => row.map(c => typeof c === 'number' ? String(c) : c));
  if (opt.colW && Array.isArray(opt.colW)) {
    check(opt.colW.length === rows[0].length && opt.colW.every(positive), 'Invalid colW');
  }
  const heights = Array.isArray(opt.rowH) ? opt.rowH :
    rows.map(() => opt.rowH ?? opt.h / rows.length);
  check(heights.length === rows.length && heights.every(positive), 'Invalid rowH');
  const h = heights.reduce((a, b) => a + b, 0);
  slide.addTable(rows, { fontFace, fontSize: 14, margin: 0.06, ...opt,
    rowH: [...heights], h, autoPage: false });
  return heights;
}

// Keep the frame and native row heights in sync even when the library estimates a taller table.
function setHeights(xml, tables) {
  let index = 0;
  const result = xml.replace(/<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/g, frame => {
    if (!frame.includes('<a:tbl>')) return frame;
    const emus = tables[index++].map(v => Math.round(v * 914400));
    let row = 0;
    frame = frame.replace(/<a:tr h="[^"]+">/g, () => '<a:tr h="' + emus[row++] + '">');
    check(row === emus.length, 'Unexpected table structure');
    return frame.replace(/(<p:xfrm>[\s\S]*?<a:ext cx="[^"]+" cy=")[^"]+"/,
      (_, start) => start + emus.reduce((a, b) => a + b, 0) + '"');
  });
  check(index === tables.length, 'Missing native table');
  return result;
}

const pageTables = [];
for (const [i, page] of spec.slides.entries()) {
  check(Array.isArray(page.objects) && page.objects.length, 'Empty slide ' + (i + 1));
  const slide = pptx.addSlide();
  slide.background = { color: page.background || 'FFFFFF' };
  const tables = [];
  pageTables.push(tables);
  for (const [j, item] of page.objects.entries()) {
    const name = item.name || item.type + '-' + (j + 1);
    const style = item.style && spec.styles?.[item.style];
    check(!item.style || style, 'Unknown style: ' + item.style);
    const opt = { ...style, ...item.options, objectName: name };
    const { x, y, w, h } = opt;
    const line = item.type === 'shape' && item.geometry === 'line';
    check([x, y, w].every(Number.isFinite) &&
      (line ? Number.isFinite(h) && (w || h) : positive(w) &&
      (positive(h) || (item.type === 'table' && opt.rowH))),
    'Invalid x/y/w/h on slide ' + (i + 1) + ': ' + name);
    check(!('path' in opt || 'data' in opt || 'hyperlink' in opt), 'Use local item.path for images');
    switch (item.type) {
      case 'text':
        check(typeof item.text === 'string' || Array.isArray(item.text), 'Missing text: ' + name);
        slide.addText(item.text, { fontFace, fontSize: 16, color: '262626', margin: 0,
          valign: 'middle', ...opt });
        break;
      case 'shape':
        check(Object.values(pptx.ShapeType).includes(item.geometry), 'Unknown geometry: ' + item.geometry);
        slide.addShape(item.geometry, opt);
        break;
      case 'table':
        tables.push(addTable(slide, item, opt));
        break;
      case 'image':
        await addImage(slide, item, opt);
        break;
      case 'chart':
        check(item.dataReliable === true && item.data?.length &&
          item.data.every(s => s.labels?.length && s.labels.length === s.values?.length &&
          s.values.every(Number.isFinite)), 'Chart requires verified numeric data: ' + name);
        check(Object.values(pptx.ChartType).includes(item.chartType), 'Unknown chart type: ' + name);
        slide.addChart(item.chartType, item.data, opt);
        break;
      default: throw new Error('Unsupported object: ' + item.type);
    }
  }
  if (page.notes) slide.addNotes(page.notes);
}

const zip = await JSZip.loadAsync(await pptx.write({ outputType: 'nodebuffer' }));
for (const [i, tables] of pageTables.entries()) {
  if (!tables.length) continue;
  const part = 'ppt/slides/slide' + (i + 1) + '.xml';
  zip.file(part, setHeights(await zip.file(part).async('string'), tables));
}
const data = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
await fs.mkdir(path.dirname(target), { recursive: true });
await fs.writeFile(target, data, { flag: 'wx' });
console.log('Generated ' + spec.slides.length + ' slide(s): ' + target);
