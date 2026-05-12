/**
 * 终端彩色文本输出。
 */

import chalk from 'chalk';
import { DiffResult, DiffType } from './differ';

export function renderTerminal(diff: DiffResult): string {
  const lines: string[] = [];

  // 段落
  const paraChanges = diff.paragraphDiffs.filter(
    pd => pd.diffType !== DiffType.EQUAL || pd.formatChanges.length > 0 || pd.styleChanged
  );
  if (paraChanges.length > 0) {
    lines.push(chalk.bold('=== 段落差异 ==='));
    for (let i = 0; i < diff.paragraphDiffs.length; i++) {
      const pd = diff.paragraphDiffs[i];
      if (pd.diffType === DiffType.EQUAL && pd.formatChanges.length === 0 && !pd.styleChanged) continue;

      lines.push(`\n${chalk.cyan(`--- 段落 ${i + 1} ---`)}`);

      if (pd.diffType === DiffType.DELETE) {
        lines.push(chalk.red.strikethrough(`- ${pd.oldPara!.text}`));
      } else if (pd.diffType === DiffType.INSERT) {
        lines.push(chalk.green(`+ ${pd.newPara!.text}`));
      } else if (pd.diffType === DiffType.REPLACE) {
        const oldParts: string[] = [];
        const newParts: string[] = [];
        for (const seg of pd.textDiffs) {
          if (seg.diffType === DiffType.EQUAL) {
            oldParts.push(seg.oldText);
            newParts.push(seg.oldText);
          } else if (seg.diffType === DiffType.DELETE) {
            oldParts.push(chalk.red.strikethrough(seg.oldText));
          } else if (seg.diffType === DiffType.INSERT) {
            newParts.push(chalk.green(seg.newText));
          } else if (seg.diffType === DiffType.REPLACE) {
            oldParts.push(chalk.red.strikethrough(seg.oldText));
            newParts.push(chalk.green(seg.newText));
          }
        }
        lines.push(`- ${oldParts.join('')}`);
        lines.push(`+ ${newParts.join('')}`);
      }

      for (const fc of pd.formatChanges) {
        lines.push(chalk.yellow(`  [格式] ${fc.field}: ${fc.oldValue} -> ${fc.newValue}`));
      }
      if (pd.styleChanged) {
        lines.push(chalk.yellow(`  [样式] ${pd.oldStyle} -> ${pd.newStyle}`));
      }
    }
  }

  // 表格
  const tableChanges = diff.tableDiffs.filter(t => t.diffType !== DiffType.EQUAL);
  if (tableChanges.length > 0) {
    lines.push(`\n${chalk.bold('=== 表格差异 ===')}`);
    for (const td of tableChanges) {
      if (td.diffType === DiffType.INSERT) {
        lines.push(chalk.green(`+ 新增表格 #${td.newTableIdx! + 1}`));
      } else if (td.diffType === DiffType.DELETE) {
        lines.push(chalk.red(`- 删除表格 #${td.oldTableIdx! + 1}`));
      } else if (td.diffType === DiffType.REPLACE) {
        lines.push(chalk.yellow(`~ 表格 #${td.oldTableIdx! + 1} 有变化:`));
        for (const cd of td.cellDiffs) {
          lines.push(`  [${cd.row + 1},${cd.col + 1}] ${chalk.red(cd.oldText)} -> ${chalk.green(cd.newText)}`);
        }
      }
    }
  }

  // 图片
  const imgChanges = diff.imageDiffs.filter(im => im.diffType !== DiffType.EQUAL);
  if (imgChanges.length > 0) {
    lines.push(`\n${chalk.bold('=== 图片差异 ===')}`);
    for (const im of imgChanges) {
      if (im.diffType === DiffType.INSERT) {
        lines.push(chalk.green(`+ 新增图片 (${im.contentType})`));
      } else if (im.diffType === DiffType.DELETE) {
        lines.push(chalk.red(`- 删除图片 (${im.contentType})`));
      }
    }
  }

  if (lines.length === 0) {
    lines.push('两个文档完全相同，没有差异。');
  }

  return lines.join('\n');
}
