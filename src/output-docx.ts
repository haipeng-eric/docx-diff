/**
 * 生成带差异标注的 Word 文档。
 */

import * as fs from 'fs';
import {
  Document, Packer, Paragraph, TextRun, HeadingLevel,
  Table, TableRow, TableCell, WidthType, BorderStyle,
} from 'docx';
import { DiffResult, DiffType } from './differ';

export async function renderDocx(diff: DiffResult, outputPath: string = 'diff_result.docx'): Promise<string> {
  const children: any[] = [];

  children.push(new Paragraph({ text: 'Word 文档差异报告', heading: HeadingLevel.TITLE }));
  children.push(new Paragraph({ text: '段落差异', heading: HeadingLevel.HEADING_1 }));

  let hasParaChange = false;
  for (let i = 0; i < diff.paragraphDiffs.length; i++) {
    const pd = diff.paragraphDiffs[i];
    if (pd.diffType === DiffType.EQUAL && pd.formatChanges.length === 0 && !pd.styleChanged) continue;
    hasParaChange = true;

    const runs: TextRun[] = [new TextRun({ text: `段落 ${i + 1}: `, bold: true })];

    if (pd.diffType === DiffType.DELETE) {
      runs.push(new TextRun({ text: pd.oldPara!.text, color: 'CC0000', strike: true }));
    } else if (pd.diffType === DiffType.INSERT) {
      runs.push(new TextRun({ text: pd.newPara!.text, color: '008800' }));
    } else if (pd.diffType === DiffType.REPLACE) {
      for (const seg of pd.textDiffs) {
        if (seg.diffType === DiffType.EQUAL) {
          runs.push(new TextRun({ text: seg.oldText }));
        } else if (seg.diffType === DiffType.DELETE) {
          runs.push(new TextRun({ text: seg.oldText, color: 'CC0000', strike: true }));
        } else if (seg.diffType === DiffType.INSERT) {
          runs.push(new TextRun({ text: seg.newText, color: '008800' }));
        } else if (seg.diffType === DiffType.REPLACE) {
          runs.push(new TextRun({ text: seg.oldText, color: 'CC0000', strike: true }));
          runs.push(new TextRun({ text: seg.newText, color: '008800' }));
        }
      }
    }
    children.push(new Paragraph({ children: runs }));

    for (const fc of pd.formatChanges) {
      children.push(new Paragraph({
        children: [new TextRun({ text: `  [格式] ${fc.field}: ${fc.oldValue} → ${fc.newValue}`, color: 'B08000', size: 18 })],
      }));
    }
    if (pd.styleChanged) {
      children.push(new Paragraph({
        children: [new TextRun({ text: `  [样式] ${pd.oldStyle} → ${pd.newStyle}`, color: 'B08000', size: 18 })],
      }));
    }
  }

  if (!hasParaChange) {
    children.push(new Paragraph({ text: '段落无差异' }));
  }

  // Table diffs
  const tableChanges = diff.tableDiffs.filter(t => t.diffType !== DiffType.EQUAL);
  if (tableChanges.length > 0) {
    children.push(new Paragraph({ text: '表格差异', heading: HeadingLevel.HEADING_1 }));
    for (const td of tableChanges) {
      if (td.diffType === DiffType.INSERT) {
        children.push(new Paragraph({
          children: [new TextRun({ text: `新增表格 #${td.newTableIdx! + 1}`, color: '008800' })],
        }));
      } else if (td.diffType === DiffType.DELETE) {
        children.push(new Paragraph({
          children: [new TextRun({ text: `删除表格 #${td.oldTableIdx! + 1}`, color: 'CC0000', strike: true })],
        }));
      } else if (td.diffType === DiffType.REPLACE) {
        children.push(new Paragraph({ text: `表格 #${td.oldTableIdx! + 1} 变更:` }));
        const headerRow = new TableRow({
          children: ['行', '列', '旧值', '新值'].map(h =>
            new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: h, bold: true })] })], width: { size: 25, type: WidthType.PERCENTAGE } })
          ),
        });
        const dataRows = td.cellDiffs.map(cd =>
          new TableRow({
            children: [
              new TableCell({ children: [new Paragraph({ text: String(cd.row + 1) })], width: { size: 25, type: WidthType.PERCENTAGE } }),
              new TableCell({ children: [new Paragraph({ text: String(cd.col + 1) })], width: { size: 25, type: WidthType.PERCENTAGE } }),
              new TableCell({ children: [new Paragraph({ text: cd.oldText })], width: { size: 25, type: WidthType.PERCENTAGE } }),
              new TableCell({ children: [new Paragraph({ text: cd.newText })], width: { size: 25, type: WidthType.PERCENTAGE } }),
            ],
          })
        );
        children.push(new Table({ rows: [headerRow, ...dataRows] }));
      }
    }
  }

  // Image diffs
  const imgChanges = diff.imageDiffs.filter(im => im.diffType !== DiffType.EQUAL);
  if (imgChanges.length > 0) {
    children.push(new Paragraph({ text: '图片差异', heading: HeadingLevel.HEADING_1 }));
    for (const im of imgChanges) {
      if (im.diffType === DiffType.INSERT) {
        children.push(new Paragraph({
          children: [new TextRun({ text: `新增图片 (${im.contentType})`, color: '008800' })],
        }));
      } else if (im.diffType === DiffType.DELETE) {
        children.push(new Paragraph({
          children: [new TextRun({ text: `删除图片 (${im.contentType})`, color: 'CC0000' })],
        }));
      }
    }
  }

  const doc = new Document({ sections: [{ children }] });
  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(outputPath, buffer);
  return outputPath;
}
