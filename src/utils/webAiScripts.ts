import type { RemoteRegistryConfig, WebAiSelectors, WebAiSite } from '../types';

const FALLBACK_SELECTORS: WebAiSelectors = {
  input: ['textarea:not([disabled])', '[contenteditable="true"]'],
  sendButton: [
    'button[type="submit"]:not([disabled])',
    'button[aria-label*="发送"]:not([disabled])',
    'button[aria-label*="Send"]:not([disabled])',
    '[data-testid*="send"]:not([disabled])',
  ],
  reply: [
    '.ds-markdown',
    '[data-testid*="message_text_content"]',
    '[class*="flow-markdown"]',
    '[class*="segment-content"]',
    '[class*="tongyi-markdown"]',
    '[class*="hyc-content-markdown"]',
    '[class*="markdown-body"]',
    '[class*="answer-content"]',
    '[class*="custom-html"]',
    '[class*="markdown"]',
    '[data-testid*="message"]',
    '[class*="assistant"]',
    '[class*="message-content"]',
    'article',
  ],
};

function mergeUnique(primary?: string[], fallback: string[] = []): string[] {
  const seen = new Set<string>();
  const out: string[] = [];
  for (const item of [...(primary || []), ...fallback]) {
    const s = (item || '').trim();
    if (s && !seen.has(s)) {
      seen.add(s);
      out.push(s);
    }
  }
  return out;
}

export function resolveSelectorsForSite(
  site: WebAiSite | undefined,
  registry: RemoteRegistryConfig | null
): WebAiSelectors {
  const defaults = registry?.defaultWebSelectors || FALLBACK_SELECTORS;
  const preset = site
    ? registry?.webAiPresets.find(
        (p) =>
          p.key === site.presetKey ||
          p.partition === site.partition ||
          p.url.replace(/\/+$/, '') === site.url.replace(/\/+$/, '')
      )
    : undefined;
  return {
    input: mergeUnique(preset?.selectors?.input, defaults.input),
    sendButton: mergeUnique(preset?.selectors?.sendButton, defaults.sendButton),
    reply: mergeUnique(preset?.selectors?.reply, defaults.reply),
  };
}

export function buildInjectPromptScript(
  promptText: string,
  selectors: WebAiSelectors,
  autoSend = false
): string {
  return `
(() => {
  const text = ${JSON.stringify(promptText)};
  const shouldSend = ${autoSend ? 'true' : 'false'};
  const inputSelectors = ${JSON.stringify(selectors.input)};
  const btnSelectors = ${JSON.stringify(selectors.sendButton)};

  let target = null;
  for (const sel of inputSelectors) {
    try {
      const nodes = Array.from(document.querySelectorAll(sel)).filter((el) => {
        const rect = el.getBoundingClientRect();
        return rect.width > 80 && rect.height > 20 && el.offsetParent !== null;
      });
      if (nodes.length > 0) {
        target = nodes[nodes.length - 1];
        break;
      }
    } catch {}
  }
  if (!target) {
    return { injected: false, sent: false, reason: 'no_input' };
  }

  target.focus();
  let injected = false;
  if (target.tagName === 'TEXTAREA' || target.tagName === 'INPUT') {
    const proto = Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype, 'value')
      || Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value');
    if (proto && proto.set) {
      proto.set.call(target, text);
    } else {
      target.value = text;
    }
    target.dispatchEvent(new Event('input', { bubbles: true }));
    target.dispatchEvent(new Event('change', { bubbles: true }));
    injected = true;
  } else if (target.isContentEditable) {
    document.execCommand('selectAll', false);
    document.execCommand('insertText', false, text);
    target.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: text }));
    injected = true;
  }
  if (!injected) {
    return { injected: false, sent: false, reason: 'unsupported_input' };
  }
  if (!shouldSend) {
    return { injected: true, sent: false };
  }
  setTimeout(() => {
    for (const sel of btnSelectors) {
      try {
        const btns = Array.from(document.querySelectorAll(sel)).filter((b) => b.offsetParent !== null);
        if (btns.length > 0) {
          btns[btns.length - 1].click();
          return;
        }
      } catch {}
    }
    target.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true }));
  }, 180);
  return { injected: true, sent: true };
})();
`;
}

export function buildExtractReplyScript(selectors: WebAiSelectors): string {
  return `
(() => {
  const selectors = ${JSON.stringify(selectors.reply)};
  const tableToMarkdown = (tbl) => {
    const rows = Array.from(tbl.querySelectorAll('tr'));
    if (rows.length === 0) return '';
    const matrix = rows.map((tr) =>
      Array.from(tr.querySelectorAll('th, td')).map((c) =>
        (c.innerText || '').trim().replace(/\\r?\\n+/g, ' ').replace(/\\|/g, '\\\\|')
      )
    ).filter((r) => r.length > 0);
    if (matrix.length === 0) return '';
    const cols = Math.max(...matrix.map((r) => r.length));
    const pad = (r) => Array.from({ length: cols }, (_, i) => r[i] ?? '');
    const head = '| ' + pad(matrix[0]).join(' | ') + ' |';
    const sep = '| ' + Array.from({ length: cols }, () => '---').join(' | ') + ' |';
    const body = matrix.slice(1).map((r) => '| ' + pad(r).join(' | ') + ' |');
    return [head, sep, ...body].join('\\n');
  };

  for (const sel of selectors) {
    try {
      const nodes = Array.from(document.querySelectorAll(sel))
        .filter((el) => el.innerText && el.innerText.trim().length > 8);
      if (nodes.length > 0) {
        const last = nodes[nodes.length - 1];
        const codeEls = Array.from(last.querySelectorAll('pre code')).reverse();
        for (const codeEl of codeEls) {
          const codeTxt = (codeEl.innerText || '').trim();
          if (codeTxt.includes('"actions"') || codeTxt.startsWith('{') || codeTxt.startsWith('[')) {
            return codeTxt;
          }
        }
        const tables = Array.from(last.querySelectorAll('table'));
        if (tables.length > 0) {
          const mdTbl = tableToMarkdown(tables[tables.length - 1]);
          if (mdTbl) return mdTbl;
        }
        return last.innerText.trim();
      }
    } catch {}
  }
  return '';
})();
`;
}
