/**
 * 差异对比模块：对比两个 DocumentData，生成 DiffResult。
 */

import { diffChars } from 'diff';
import { DocumentData, ParagraphData, RunData } from './parser';

export enum DiffType {
  EQUAL = 'equal',
  INSERT = 'insert',
  DELETE = 'delete',
  REPLACE = 'replace',
}

export interface TextDiffSegment {
  diffType: DiffType;
  oldText: string;
  newText: string;
}

export interface FormatChange {
  field: string;
  oldValue: any;
  newValue: any;
}

export interface ParagraphDiff {
  diffType: DiffType;
  oldPara?: ParagraphData;
  newPara?: ParagraphData;
  textDiffs: TextDiffSegment[];
  formatChanges: FormatChange[];
  styleChanged: boolean;
  oldStyle?: string;
  newStyle?: string;
}

export interface TableDiff {
  diffType: DiffType;
  oldTableIdx?: number;
  newTableIdx?: number;
  cellDiffs: Array<{ row: number; col: number; oldText: string; newText: string }>;
}

export interface ImageDiff {
  diffType: DiffType;
  oldHash?: string;
  newHash?: string;
  contentType: string;
}

export interface DiffResult {
  paragraphDiffs: ParagraphDiff[];
  tableDiffs: TableDiff[];
  imageDiffs: ImageDiff[];
  hasChanges: boolean;
}

function computeTextDiffs(oldText: string, newText: string): TextDiffSegment[] {
  const segments: TextDiffSegment[] = [];
  const changes = diffChars(oldText, newText);

  for (const change of changes) {
    if (!change.added && !change.removed) {
      segments.push({ diffType: DiffType.EQUAL, oldText: change.value, newText: '' });
    } else if (change.removed) {
      // Check if next change is an add (replace)
      segments.push({ diffType: DiffType.DELETE, oldText: change.value, newText: '' });
    } else if (change.added) {
      // Merge with previous delete to form replace
      const prev = segments[segments.length - 1];
      if (prev && prev.diffType === DiffType.DELETE) {
        prev.diffType = DiffType.REPLACE;
        prev.newText = change.value;
      } else {
        segments.push({ diffType: DiffType.INSERT, oldText: '', newText: change.value });
      }
    }
  }
  return segments;
}

function dominantFormat(runs: RunData[]): Record<string, any> {
  const fmt: Record<string, any> = {};
  const keys = ['bold', 'italic', 'underline', 'strike', 'fontName', 'fontSize', 'fontColor'] as const;
  for (const key of keys) {
    fmt[key] = undefined;
    for (const r of runs) {
      if ((r as any)[key] !== undefined) {
        fmt[key] = (r as any)[key];
        break;
      }
    }
  }
  return fmt;
}

function compareRunFormats(oldRuns: RunData[], newRuns: RunData[]): FormatChange[] {
  const changes: FormatChange[] = [];
  const oldFmt = dominantFormat(oldRuns);
  const newFmt = dominantFormat(newRuns);
  for (const key of Object.keys(oldFmt)) {
    if (oldFmt[key] !== newFmt[key]) {
      changes.push({ field: key, oldValue: oldFmt[key], newValue: newFmt[key] });
    }
  }
  return changes;
}

/**
 * Simple LCS-based sequence matching for paragraph alignment.
 */
function alignParagraphs(
  oldTexts: string[],
  newTexts: string[]
): Array<{ tag: string; i1: number; i2: number; j1: number; j2: number }> {
  const m = oldTexts.length;
  const n = newTexts.length;

  // Build LCS table
  const dp: number[][] = Array.from({ length: m + 1 }, () => Array(n + 1).fill(0));
  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      if (oldTexts[i - 1] === newTexts[j - 1]) {
        dp[i][j] = dp[i - 1][j - 1] + 1;
      } else {
        dp[i][j] = Math.max(dp[i - 1][j], dp[i][j - 1]);
      }
    }
  }

  // Backtrack to get opcodes
  const opcodes: Array<{ tag: string; i1: number; i2: number; j1: number; j2: number }> = [];
  let i = m, j = n;
  const matches: Array<[number, number]> = [];
  while (i > 0 && j > 0) {
    if (oldTexts[i - 1] === newTexts[j - 1]) {
      matches.unshift([i - 1, j - 1]);
      i--; j--;
    } else if (dp[i - 1][j] >= dp[i][j - 1]) {
      i--;
    } else {
      j--;
    }
  }

  // Convert matches to opcodes
  let oi = 0, ni = 0;
  for (const [mi, mj] of matches) {
    if (mi > oi || mj > ni) {
      if (mi > oi && mj > ni) {
        opcodes.push({ tag: 'replace', i1: oi, i2: mi, j1: ni, j2: mj });
      } else if (mi > oi) {
        opcodes.push({ tag: 'delete', i1: oi, i2: mi, j1: ni, j2: ni });
      } else {
        opcodes.push({ tag: 'insert', i1: oi, i2: oi, j1: ni, j2: mj });
      }
    }
    opcodes.push({ tag: 'equal', i1: mi, i2: mi + 1, j1: mj, j2: mj + 1 });
    oi = mi + 1;
    ni = mj + 1;
  }
  if (oi < m || ni < n) {
    if (oi < m && ni < n) {
      opcodes.push({ tag: 'replace', i1: oi, i2: m, j1: ni, j2: n });
    } else if (oi < m) {
      opcodes.push({ tag: 'delete', i1: oi, i2: m, j1: ni, j2: ni });
    } else {
      opcodes.push({ tag: 'insert', i1: oi, i2: oi, j1: ni, j2: n });
    }
  }

  return opcodes;
}

export function diffDocuments(oldDoc: DocumentData, newDoc: DocumentData): DiffResult {
  const result: DiffResult = {
    paragraphDiffs: [],
    tableDiffs: [],
    imageDiffs: [],
    hasChanges: false,
  };

  // Paragraph diff
  const oldTexts = oldDoc.paragraphs.map(p => p.text);
  const newTexts = newDoc.paragraphs.map(p => p.text);
  const opcodes = alignParagraphs(oldTexts, newTexts);

  for (const op of opcodes) {
    if (op.tag === 'equal') {
      for (let oi = op.i1, ni = op.j1; oi < op.i2; oi++, ni++) {
        const oldP = oldDoc.paragraphs[oi];
        const newP = newDoc.paragraphs[ni];
        const fmtChanges = compareRunFormats(oldP.runs, newP.runs);
        const styleChanged = oldP.styleName !== newP.styleName;
        const dt = fmtChanges.length > 0 || styleChanged ? DiffType.REPLACE : DiffType.EQUAL;
        result.paragraphDiffs.push({
          diffType: dt,
          oldPara: oldP,
          newPara: newP,
          textDiffs: [{ diffType: DiffType.EQUAL, oldText: oldP.text, newText: '' }],
          formatChanges: fmtChanges,
          styleChanged,
          oldStyle: styleChanged ? oldP.styleName : undefined,
          newStyle: styleChanged ? newP.styleName : undefined,
        });
      }
    } else if (op.tag === 'delete') {
      for (let oi = op.i1; oi < op.i2; oi++) {
        result.paragraphDiffs.push({
          diffType: DiffType.DELETE,
          oldPara: oldDoc.paragraphs[oi],
          textDiffs: [],
          formatChanges: [],
          styleChanged: false,
        });
      }
    } else if (op.tag === 'insert') {
      for (let ni = op.j1; ni < op.j2; ni++) {
        result.paragraphDiffs.push({
          diffType: DiffType.INSERT,
          newPara: newDoc.paragraphs[ni],
          textDiffs: [],
          formatChanges: [],
          styleChanged: false,
        });
      }
    } else if (op.tag === 'replace') {
      const oldParas = [];
      for (let i = op.i1; i < op.i2; i++) oldParas.push(oldDoc.paragraphs[i]);
      const newParas = [];
      for (let j = op.j1; j < op.j2; j++) newParas.push(newDoc.paragraphs[j]);
      const maxLen = Math.max(oldParas.length, newParas.length);
      for (let k = 0; k < maxLen; k++) {
        if (k < oldParas.length && k < newParas.length) {
          const textDiffs = computeTextDiffs(oldParas[k].text, newParas[k].text);
          const fmtChanges = compareRunFormats(oldParas[k].runs, newParas[k].runs);
          const styleChanged = oldParas[k].styleName !== newParas[k].styleName;
          result.paragraphDiffs.push({
            diffType: DiffType.REPLACE,
            oldPara: oldParas[k],
            newPara: newParas[k],
            textDiffs,
            formatChanges: fmtChanges,
            styleChanged,
            oldStyle: styleChanged ? oldParas[k].styleName : undefined,
            newStyle: styleChanged ? newParas[k].styleName : undefined,
          });
        } else if (k < oldParas.length) {
          result.paragraphDiffs.push({
            diffType: DiffType.DELETE, oldPara: oldParas[k],
            textDiffs: [], formatChanges: [], styleChanged: false,
          });
        } else {
          result.paragraphDiffs.push({
            diffType: DiffType.INSERT, newPara: newParas[k],
            textDiffs: [], formatChanges: [], styleChanged: false,
          });
        }
      }
    }
  }

  // Table diff
  const maxTables = Math.max(oldDoc.tables.length, newDoc.tables.length);
  for (let ti = 0; ti < maxTables; ti++) {
    if (ti >= oldDoc.tables.length) {
      result.tableDiffs.push({ diffType: DiffType.INSERT, newTableIdx: ti, cellDiffs: [] });
    } else if (ti >= newDoc.tables.length) {
      result.tableDiffs.push({ diffType: DiffType.DELETE, oldTableIdx: ti, cellDiffs: [] });
    } else {
      const ot = oldDoc.tables[ti];
      const nt = newDoc.tables[ti];
      const cellDiffs: Array<{ row: number; col: number; oldText: string; newText: string }> = [];
      const maxRows = Math.max(ot.rows.length, nt.rows.length);
      for (let ri = 0; ri < maxRows; ri++) {
        const oldRow = ri < ot.rows.length ? ot.rows[ri] : [];
        const newRow = ri < nt.rows.length ? nt.rows[ri] : [];
        const maxCols = Math.max(oldRow.length, newRow.length);
        for (let ci = 0; ci < maxCols; ci++) {
          const oldCell = ci < oldRow.length ? oldRow[ci] : '';
          const newCell = ci < newRow.length ? newRow[ci] : '';
          if (oldCell !== newCell) {
            cellDiffs.push({ row: ri, col: ci, oldText: oldCell, newText: newCell });
          }
        }
      }
      if (cellDiffs.length > 0) {
        result.tableDiffs.push({ diffType: DiffType.REPLACE, oldTableIdx: ti, newTableIdx: ti, cellDiffs });
      } else {
        result.tableDiffs.push({ diffType: DiffType.EQUAL, oldTableIdx: ti, newTableIdx: ti, cellDiffs: [] });
      }
    }
  }

  // Image diff
  const oldHashes = new Map(oldDoc.images.map(img => [img.contentHash, img]));
  const newHashes = new Map(newDoc.images.map(img => [img.contentHash, img]));
  for (const [h, img] of oldHashes) {
    if (!newHashes.has(h)) {
      result.imageDiffs.push({ diffType: DiffType.DELETE, oldHash: h, contentType: img.contentType });
    } else {
      result.imageDiffs.push({ diffType: DiffType.EQUAL, oldHash: h, newHash: h, contentType: img.contentType });
    }
  }
  for (const [h, img] of newHashes) {
    if (!oldHashes.has(h)) {
      result.imageDiffs.push({ diffType: DiffType.INSERT, newHash: h, contentType: img.contentType });
    }
  }

  // Check if any changes
  result.hasChanges = result.paragraphDiffs.some(d => d.diffType !== DiffType.EQUAL)
    || result.tableDiffs.some(d => d.diffType !== DiffType.EQUAL)
    || result.imageDiffs.some(d => d.diffType !== DiffType.EQUAL);

  return result;
}
