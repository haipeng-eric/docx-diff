/**
 * CLI 入口。
 */

import { Command } from 'commander';
import { parseDocument } from './parser';
import { diffDocuments } from './differ';
import { renderTerminal } from './output-terminal';
import { renderHtml } from './output-html';
import { renderDocx } from './output-docx';

const program = new Command();

program
  .name('docx-diff')
  .description('Word 文档差异对比工具：对比两个 .docx 文件，找出变更内容')
  .version('0.1.0')
  .argument('<source>', '原始 Word 文档路径（基准文件）')
  .argument('<modified>', '修改后的 Word 文档路径（对比文件）')
  .option('-o, --output <format>', '输出格式: terminal | html | docx', 'terminal')
  .option('--out-file <path>', '输出文件路径 (html/docx 模式时使用)')
  .action(async (source: string, modified: string, opts: { output: string; outFile?: string }) => {
    try {
      const doc1 = await parseDocument(source);
      const doc2 = await parseDocument(modified);
      const diff = diffDocuments(doc1, doc2);

      if (opts.output === 'terminal') {
        console.log(renderTerminal(diff));
      } else if (opts.output === 'html') {
        const out = opts.outFile || 'diff_report.html';
        renderHtml(diff, out);
        console.log(`HTML 报告已生成: ${out}`);
      } else if (opts.output === 'docx') {
        const out = opts.outFile || 'diff_result.docx';
        await renderDocx(diff, out);
        console.log(`Word 差异文档已生成: ${out}`);
      }

      if (!diff.hasChanges) {
        console.log('两个文档没有差异。');
        process.exit(0);
      } else {
        process.exit(1);
      }
    } catch (err: any) {
      console.error(`错误: ${err.message}`);
      process.exit(2);
    }
  });

program.parse();
