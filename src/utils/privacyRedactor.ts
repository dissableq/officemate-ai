export interface RedactionResult {
  redactedText: string;
  count: number;
  countsByType: Record<string, number>;
}

const REDACTION_RULES: Array<{ key: string; label: string; regex: RegExp; placeholder: string }> = [
  {
    key: 'id_card',
    label: '身份证号',
    regex: /(?<![0-9A-Za-z])[1-9]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx](?![0-9A-Za-z])/g,
    placeholder: '[身份证号已脱敏]',
  },
  {
    key: 'bank_card',
    label: '银行卡号',
    regex: /(?<!\d)(?:62\d{14,17}|4\d{15}|5[1-5]\d{14})(?!\d)/g,
    placeholder: '[银行卡号已脱敏]',
  },
  {
    key: 'phone',
    label: '手机号',
    regex: /(?<!\d)1[3-9]\d{9}(?!\d)/g,
    placeholder: '[手机号已脱敏]',
  },
  {
    key: 'email',
    label: '电子邮箱',
    regex: /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g,
    placeholder: '[邮箱已脱敏]',
  },
];

/**
 * Pure local regex redaction executed before sending document text to cloud APIs or Web AI.
 */
export function redactSensitiveText(input: string): RedactionResult {
  let text = input || '';
  let count = 0;
  const countsByType: Record<string, number> = {};

  for (const rule of REDACTION_RULES) {
    let ruleHits = 0;
    text = text.replace(rule.regex, () => {
      ruleHits += 1;
      return rule.placeholder;
    });
    if (ruleHits > 0) {
      countsByType[rule.label] = ruleHits;
      count += ruleHits;
    }
  }

  return { redactedText: text, count, countsByType };
}

export function formatRedactionSummary(res: RedactionResult): string {
  if (res.count <= 0) return '';
  const parts = Object.entries(res.countsByType).map(([label, n]) => `${label} ${n} 处`);
  return `发送前已自动脱敏 ${res.count} 处敏感信息（${parts.join('、')}）`;
}
