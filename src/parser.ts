/**
 * Word 文档解析模块：将 .docx 文件解析为结构化数据。
 */

import * as fs from 'fs';
import * as crypto from 'crypto';
import JSZip from 'jszip';
import { XMLParser } from 'fast-xml-parser';

export interface RunData {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontName?: string;
  fontSize?: number;
  fontColor?: string;
}

export interface ParagraphData {
  text: string;
  runs: RunData[];
  styleName?: string;
}

export interface TableData {
  rows: string[][];
}

export interface ImageData {
  contentHash: string;
  contentType: string;
  size: number;
}

export interface DocumentData {
  paragraphs: ParagraphData[];
  tables: TableData[];
  images: ImageData[];
}

const xmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  isArray: (name) => ['w:p', 'w:r', 'w:t', 'w:tr', 'w:tc', 'w:tbl'].includes(name),
});

function ensureArray<T>(val: T | T[] | undefined): T[] {
  if (!val) return [];
  return Array.isArray(val) ? val : [val];
}

function extractText(tNodes: any): string {
  const arr = ensureArray(tNodes);
  return arr.map((t: any) => (typeof t === 'string' ? t : t['#text'] ?? '')).join('');
}

function parseRun(r: any): RunData {
  const rPr = r['w:rPr'] || {};
  const text = extractText(r['w:t']);

  const run: RunData = { text };

  if (rPr['w:b'] !== undefined) run.bold = true;
  if (rPr['w:i'] !== undefined) run.italic = true;
  if (rPr['w:u'] !== undefined) run.underline = true;
  if (rPr['w:strike'] !== undefined) run.strike = true;

  const rFonts = rPr['w:rFonts'];
  if (rFonts) {
    run.fontName = rFonts['@_w:ascii'] || rFonts['@_w:hAnsi'] || rFonts['@_w:eastAsia'];
  }

  const sz = rPr['w:sz'];
  if (sz) {
    const val = sz['@_w:val'];
    if (val) run.fontSize = parseInt(val) / 2; // half-points to points
  }

  const color = rPr['w:color'];
  if (color && color['@_w:val']) {
    run.fontColor = color['@_w:val'];
  }

  return run;
}

function parseParagraph(p: any): ParagraphData {
  const runs = ensureArray(p['w:r']).map(parseRun);
  const text = runs.map(r => r.text).join('');

  let styleName: string | undefined;
  const pPr = p['w:pPr'];
  if (pPr && pPr['w:pStyle']) {
    styleName = pPr['w:pStyle']['@_w:val'];
  }

  return { text, runs, styleName };
}

function parseTable(tbl: any): TableData {
  const rows: string[][] = [];
  for (const tr of ensureArray(tbl['w:tr'])) {
    const row: string[] = [];
    for (const tc of ensureArray(tr['w:tc'])) {
      const cellParas = ensureArray(tc['w:p']);
      const cellText = cellParas
        .map((p: any) => ensureArray(p['w:r']).map((r: any) => extractText(r['w:t'])).join(''))
        .join('\n');
      row.push(cellText);
    }
    rows.push(row);
  }
  return { rows };
}

export async function parseDocument(filepath: string): Promise<DocumentData> {
  const buffer = fs.readFileSync(filepath);
  const zip = await JSZip.loadAsync(buffer);

  const data: DocumentData = { paragraphs: [], tables: [], images: [] };

  // Parse document.xml
  const docXml = await zip.file('word/document.xml')?.async('string');
  if (!docXml) throw new Error('Invalid docx: missing word/document.xml');

  const doc = xmlParser.parse(docXml);
  const body = doc['w:document']?.['w:body'];
  if (!body) throw new Error('Invalid docx: missing body');

  // Paragraphs
  for (const p of ensureArray(body['w:p'])) {
    data.paragraphs.push(parseParagraph(p));
  }

  // Tables
  for (const tbl of ensureArray(body['w:tbl'])) {
    data.tables.push(parseTable(tbl));
  }

  // Images
  for (const [path, file] of Object.entries(zip.files)) {
    if (path.startsWith('word/media/')) {
      const blob = await (file as JSZip.JSZipObject).async('nodebuffer');
      const ext = path.split('.').pop() || '';
      const contentTypeMap: Record<string, string> = {
        png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg',
        gif: 'image/gif', bmp: 'image/bmp', tiff: 'image/tiff',
        emf: 'image/x-emf', wmf: 'image/x-wmf',
      };
      data.images.push({
        contentHash: crypto.createHash('md5').update(blob).digest('hex'),
        contentType: contentTypeMap[ext] || `image/${ext}`,
        size: blob.length,
      });
    }
  }

  return data;
}
