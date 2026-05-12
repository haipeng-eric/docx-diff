/**
 * HTML 报告输出。
 */

import * as fs from 'fs';
import { DiffResult, DiffType } from './differ';

function escapeHtml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

export function renderHtml(diff: DiffResult, outputPath: string = 'diff_report.html'): string {
  const parts: string[] = [];

  parts.push(`<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>Word 文档差异报告</title>
<style>
  body { font-family: -apple-system, "Segoe UI", Roboto, sans-serif; max-width: 960px; margin: 2rem auto; padding: 0 1rem; background: #fafafa; color: #333; }
  h1 { border-bottom: 2px solid #ddd; padding-bottom: .5rem; }
  h2 { margin-top: 2rem; color: #555; }
  .diff-block { border: 1px solid #ddd; border-radius: 6px; margin: .5rem 0; padding: .75rem 1rem; background: #fff; font-family: monospace; white-space: pre-wrap; word-break: break-word; }
  .delete { background: #fdd; }
  .insert { background: #dfd; }
  .replace { background: #ffd; }
  .del-text { background: #f8b0b0; text-decoration: line-through; }
  .ins-text { background: #a0e8a0; }
  .fmt-change { font-size: .85em; color: #b08000; margin-top: .3rem; }
  table.tbl-diff { border-collapse: collapse; width: 100%; margin: .5rem 0; }
  table.tbl-diff td, table.tbl-diff th { border: 1px solid #ccc; padding: .4rem .6rem; }
  .cell-old { background: #fdd; text-decoration: line-through; }
  .cell-new { background: #dfd; }
  .no-change { color: #999; text-align: center; padding: 2rem; }
</style>
</head>
<body>
<h1>Word 文档差异报告</h1>
<h2>段落差异</h2>`);

  let hasParaChange = false;
  for (let i = 0; i < diff.paragraphDiffs.length; i++) {
    const pd = diff.paragraphDiffs[i];
    if (pd.diffType === DiffType.EQUAL && pd.formatChanges.length === 0 && !pd.styleChanged) continue;
    hasParaChange = true;

    parts.push(`<div class="diff-block ${pd.diffType}"><strong>段落 ${i + 1}:</strong> `);

    if (pd.diffType === DiffType.DELETE) {
      parts.push(`<span class="del-text">${escapeHtml(pd.oldPara!.text)}</span>`);
    } else if (pd.diffType === DiffType.INSERT) {
      parts.push(`<span class="ins-text">${escapeHtml(pd.newPara!.text)}</span>`);
    } else if (pd.diffType === DiffType.REPLACE) {
      for (const seg of pd.textDiffs) {
        if (seg.diffType === DiffType.EQUAL) {
          parts.push(escapeHtml(seg.oldText));
        } else if (seg.diffType === DiffType.DELETE) {
          parts.push(`<span class="del-text">${escapeHtml(seg.oldText)}</span>`);
        } else if (seg.diffType === DiffType.INSERT) {
          parts.push(`<span class="ins-text">${escapeHtml(seg.newText)}</span>`);
        } else if (seg.diffType === DiffType.REPLACE) {
          parts.push(`<span class="del-text">${escapeHtml(seg.oldText)}</span><span class="ins-text">${escapeHtml(seg.newText)}</span>`);
        }
      }
    }

    for (const fc of pd.formatChanges) {
      parts.push(`<div class="fmt-change">[格式] ${fc.field}: ${fc.oldValue} → ${fc.newValue}</div>`);
    }
    if (pd.styleChanged) {
      parts.push(`<div class="fmt-change">[样式] ${pd.oldStyle} → ${pd.newStyle}</div>`);
    }
    parts.push('</div>');
  }
  if (!hasParaChange) parts.push('<p class="no-change">段落无差异</p>');

  // Tables
  const tableChanges = diff.tableDiffs.filter(t => t.diffType !== DiffType.EQUAL);
  if (tableChanges.length > 0) {
    parts.push('<h2>表格差异</h2>');
    for (const td of tableChanges) {
      parts.push(`<div class="diff-block ${td.diffType}">`);
      if (td.diffType === DiffType.INSERT) {
        parts.push(`<strong>新增表格 #${td.newTableIdx! + 1}</strong>`);
      } else if (td.diffType === DiffType.DELETE) {
        parts.push(`<strong>删除表格 #${td.oldTableIdx! + 1}</strong>`);
      } else if (td.diffType === DiffType.REPLACE) {
        parts.push(`<strong>表格 #${td.oldTableIdx! + 1} 变更:</strong>`);
        parts.push('<table class="tbl-diff"><tr><th>行</th><th>列</th><th>旧值</th><th>新值</th></tr>');
        for (const cd of td.cellDiffs) {
          parts.push(`<tr><td>${cd.row + 1}</td><td>${cd.col + 1}</td><td class="cell-old">${escapeHtml(cd.oldText)}</td><td class="cell-new">${escapeHtml(cd.newText)}</td></tr>`);
        }
        parts.push('</table>');
      }
      parts.push('</div>');
    }
  }

  // Images
  const imgChanges = diff.imageDiffs.filter(im => im.diffType !== DiffType.EQUAL);
  if (imgChanges.length > 0) {
    parts.push('<h2>图片差异</h2>');
    for (const im of imgChanges) {
      parts.push(`<div class="diff-block ${im.diffType}">`);
      if (im.diffType === DiffType.INSERT) {
        parts.push(`新增图片 (${im.contentType})`);
      } else if (im.diffType === DiffType.DELETE) {
        parts.push(`删除图片 (${im.contentType})`);
      }
      parts.push('</div>');
    }
  }

  parts.push('</body></html>');

  const html = parts.join('\n');
  fs.writeFileSync(outputPath, html, 'utf-8');
  return outputPath;
}
