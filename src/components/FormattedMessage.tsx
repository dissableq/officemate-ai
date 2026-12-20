import React, { useState } from 'react';
import { Check, Copy } from 'lucide-react';

function renderInline(text: string): React.ReactNode[] {
  const parts: React.ReactNode[] = [];
  const tokenRegex = /(\*\*[^*]+\*\*|`[^`]+`|~~[^~]+~~|\*(?!\s)[^*]+(?<!\s)\*)/g;
  let lastIndex = 0;
  let match: RegExpExecArray | null;
  let keyIdx = 0;

  while ((match = tokenRegex.exec(text)) !== null) {
    if (match.index > lastIndex) {
      parts.push(text.slice(lastIndex, match.index));
    }
    const token = match[0];
    if (token.startsWith('**') && token.endsWith('**')) {
      parts.push(<strong key={`b_${keyIdx++}`}>{token.slice(2, -2)}</strong>);
    } else if (token.startsWith('`') && token.endsWith('`')) {
      parts.push(
        <code key={`c_${keyIdx++}`} className="inline-code">
          {token.slice(1, -1)}
        </code>
      );
    } else if (token.startsWith('~~') && token.endsWith('~~')) {
      parts.push(<del key={`s_${keyIdx++}`}>{token.slice(2, -2)}</del>);
    } else if (token.startsWith('*') && token.endsWith('*')) {
      parts.push(<em key={`i_${keyIdx++}`}>{token.slice(1, -1)}</em>);
    }
    lastIndex = match.index + token.length;
  }

  if (lastIndex < text.length) {
    parts.push(text.slice(lastIndex));
  }
  return parts;
}

function CodeBlock({ lang, code }: { lang: string; code: string }) {
  const [copied, setCopied] = useState(false);
  return (
    <div className="msg-code-wrap">
      <div className="msg-code-head">
        <span className="msg-code-lang">{lang || 'code'}</span>
        <button
          type="button"
          className="msg-code-copy"
          onClick={() => {
            void window.workbenchAPI.writeClipboardText(code);
            setCopied(true);
            setTimeout(() => setCopied(false), 1600);
          }}
          title="复制代码"
        >
          {copied ? <Check size={11} /> : <Copy size={11} />}
          <span>{copied ? '已复制' : '复制'}</span>
        </button>
      </div>
      <pre className="msg-code-block">
        <code>{code}</code>
      </pre>
    </div>
  );
}

function parseTableRow(line: string): string[] {
  return line
    .trim()
    .slice(1, -1)
    .split('|')
    .map((cell) => cell.trim());
}

function isTableSeparator(cells: string[]): boolean {
  return cells.length > 0 && cells.every((c) => /^:?-{2,}:?$/.test(c));
}

export function FormattedMessage({ text }: { text: string }) {
  const lines = text.split(/\r?\n/);
  const nodes: React.ReactNode[] = [];
  let inCode = false;
  let codeLang = '';
  let codeLines: string[] = [];

  for (let idx = 0; idx < lines.length; idx++) {
    const line = lines[idx];
    const trimmed = line.trim();

    if (trimmed.startsWith('```')) {
      if (!inCode) {
        inCode = true;
        codeLang = trimmed.slice(3).trim();
        codeLines = [];
      } else {
        inCode = false;
        nodes.push(<CodeBlock key={`code_${idx}`} lang={codeLang} code={codeLines.join('\n')} />);
        codeLang = '';
        codeLines = [];
      }
      continue;
    }

    if (inCode) {
      codeLines.push(line);
      continue;
    }

    // Markdown table block detection
    if (trimmed.startsWith('|') && trimmed.endsWith('|') && trimmed.length >= 3) {
      const tableLines: string[] = [];
      while (idx < lines.length) {
        const cur = lines[idx].trim();
        if (cur.startsWith('|') && cur.endsWith('|') && cur.length >= 3) {
          tableLines.push(cur);
          idx++;
        } else {
          break;
        }
      }
      idx--; // compensate for loop increment

      if (tableLines.length >= 2) {
        const firstCells = parseTableRow(tableLines[0]);
        const secondCells = parseTableRow(tableLines[1]);
        const hasHeader = isTableSeparator(secondCells);
        const headers = hasHeader ? firstCells : [];
        const bodyRows = (hasHeader ? tableLines.slice(2) : tableLines).map(parseTableRow);

        nodes.push(
          <div key={`tbl_${idx}`} className="msg-table-wrap">
            <table className="msg-table">
              {headers.length > 0 && (
                <thead>
                  <tr>
                    {headers.map((h, hi) => (
                      <th key={hi}>{renderInline(h)}</th>
                    ))}
                  </tr>
                </thead>
              )}
              <tbody>
                {bodyRows.map((row, ri) => (
                  <tr key={ri}>
                    {row.map((cell, ci) => (
                      <td key={ci}>{renderInline(cell)}</td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        );
        continue;
      }
    }

    if (!trimmed) {
      nodes.push(<div key={`sp_${idx}`} style={{ height: '5px' }} />);
      continue;
    }

    const headingMatch = trimmed.match(/^(#{1,3})\s+(.+)$/);
    if (headingMatch) {
      nodes.push(
        <div key={`h_${idx}`} className="msg-heading">
          {renderInline(headingMatch[2])}
        </div>
      );
      continue;
    }

    const bulletMatch = trimmed.match(/^[-*•]\s+(.+)$/);
    if (bulletMatch) {
      nodes.push(
        <div key={`li_${idx}`} className="msg-list-item">
          <span className="msg-list-dot">•</span>
          <span>{renderInline(bulletMatch[1])}</span>
        </div>
      );
      continue;
    }

    const numMatch = trimmed.match(/^(\d+\.)\s+(.+)$/);
    if (numMatch) {
      nodes.push(
        <div key={`ol_${idx}`} className="msg-list-item">
          <span className="msg-list-num">{numMatch[1]}</span>
          <span>{renderInline(numMatch[2])}</span>
        </div>
      );
      continue;
    }

    nodes.push(
      <div key={`p_${idx}`} className="msg-para">
        {renderInline(line)}
      </div>
    );
  }

  if (inCode && codeLines.length > 0) {
    nodes.push(<CodeBlock key="code_unclosed" lang={codeLang} code={codeLines.join('\n')} />);
  }

  return <div className="msg-formatted">{nodes}</div>;
}
