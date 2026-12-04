// Pure helpers for the local log (no electron import, so they're unit-testable): what never reaches a log line.

const RULES: [RegExp, string][] = [
  // Authorization headers and bearer tokens.
  [/\b(Bearer\s+)[A-Za-z0-9._~+/=-]{8,}/gi, "$1***"],
  // token / key / secret fields in JSON or query strings: "access_token":"…", refresh_token=…, apiKey: …
  [/((?:access|refresh|id)_?token|api_?key|secret|password|code_verifier)(["']?\s*[:=]\s*["']?)[^"'\s&,}]{4,}/gi, "$1$2***"],
  // Provider-style API keys (sk-…, sk-ant-…).
  [/\bsk-[A-Za-z0-9_-]{8,}/g, "sk-***"],
  // Email addresses: keep the first character and the domain.
  [/\b([A-Za-z0-9])[A-Za-z0-9._%+-]*@([A-Za-z0-9.-]+\.[A-Za-z]{2,})\b/g, "$1***@$2"],
];

/** Masks credentials and email addresses in a log line. */
export function redact(text: string): string {
  let out = text;
  for (const [re, to] of RULES) out = out.replace(re, to);
  return out;
}

/** Longest line kept: a line is a message, not a dump of a document or a model reply. */
export const MAX_LINE = 4000;

/** One log line: ISO time, source, level, redacted message cut to MAX_LINE. */
export function formatLine(source: string, level: string, message: string, now = new Date()): string {
  let text = redact(message).replace(/\r?\n(?=.)/g, "\n    ");
  if (text.length > MAX_LINE) text = `${text.slice(0, MAX_LINE)} …(${text.length - MAX_LINE} more chars)`;
  return `${now.toISOString()} [${source}] ${level.toUpperCase()} ${text}\n`;
}
