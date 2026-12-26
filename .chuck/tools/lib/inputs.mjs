/** Validação do que entra no coordenador: valores de routing, objetivo e segredos. Espelho de `graph/inputs.py`. */

// O objetivo segue inteiro até aos agentes; o que não couber é recusado, nunca cortado.
export const MAX_OBJECTIVE_BYTES = 24 * 1024;

const ROUTE_VALUES = {
  risk: ['low', 'medium', 'high', 'critical'],
  complexity: ['simple', 'medium', 'complex'],
  intent: ['consultation', 'diagnosis', 'bugfix', 'feature', 'implementation', 'refactor', 'review', 'simplify',
    'documentation', 'test', 'release', 'deploy', 'security', 'migration', 'cleanup', 'onboarding', 'incident',
    'frontend', 'backend', 'api', 'database', 'infra'],
  environment: ['local', 'development', 'test', 'qa', 'staging', 'preprod', 'preview', 'production'],
};
const ALIASES = { environment: { dev: 'development', prod: 'production', producao: 'production', 'produção': 'production' } };
// Os brancos do `strip` do Python (inclui U+001C a U+001F e U+0085) e os do `trim` do JavaScript.
const EDGE_SPACE = /^[\s\u001c-\u001f\u0085]+|[\s\u001c-\u001f\u0085]+$/g;

/** Devolve uma cópia com risco, complexidade, intenção e ambiente canónicos; um valor desconhecido é recusado. */
export function normalizeRoute(args) {
  const result = { ...args };
  for (const [name, allowed] of Object.entries(ROUTE_VALUES)) {
    if (args[name] === undefined || args[name] === null) continue;
    const text = typeof args[name] === 'string' ? args[name].replace(EDGE_SPACE, '').toLowerCase() : '';
    const value = ALIASES[name]?.[text] ?? text;
    if (!allowed.includes(value)) throw new Error(`--${name}: usa ${allowed.join(', ')}.`);
    result[name] = value;
  }
  return result;
}

// Cada padrão apaga o valor e deixa o nome. Um valor atribuído a um nome de credencial conta como segredo, curto ou só
// com letras; passam as referências e os exemplos ($VAR, %VAR%, <password>, «token: string»). Uma frase como
// «token: validado» é recusada de propósito: é preferível pedir outra redação a gravar uma credencial.
const KEY = '((?:pass(?:word|wd)?|palavra[-_ ]?passe|senha|secret|token(?!s)|api[-_]?key|authorization|cookie|dsn|credential)[A-Za-z0-9_-]*(?<![_-]file)(?<![_-]path)["\']?';
const PLACEHOLDER = '(?:\\$\\{\\{[^}\\n]*\\}\\}|\\$env:[A-Za-z_][A-Za-z0-9_]*|\\$\\{?[A-Za-z_][A-Za-z0-9_]*\\}?|\\$\\([^)\\n]*\\)|%[A-Za-z_][A-Za-z0-9_]*%|<[^>\\n]*>|\\[[^\\]\\n]*\\]|\\{\\{[^}\\n]*\\}\\}|(?:process\\.env|os\\.environ|os\\.getenv)[^\\s"\',;]*|(?:string|str|number|boolean|bool|null|none|undefined|true|false|required|optional|opcional|obrigat[oó]ri[oa]|omitido|bearer|basic)[.)\\]]*)';
const SECRETS = [
  [/-----BEGIN [A-Z ]*PRIVATE KEY-----[\s\S]*?(?:-----END [A-Z ]*PRIVATE KEY-----|$)/g, '[chave privada]'],
  [/\b(?:gh[pousr]_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}|sk-[A-Za-z0-9_-]{20,}|(?:AKIA|ASIA)[0-9A-Z]{16}|xox[abprs]-[A-Za-z0-9-]{10,}|eyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{5,})/g, '[omitido]'],
  [/\b([a-z][a-z0-9+.-]{0,31}:\/\/)[^/\s:@]*:(?![$<[{])[^/\s@]+@/gi, '$1[omitido]@'],
  [/(authorization["']?\s*[:=]\s*["']?(?:bearer|basic)\s+)(?![$<[{%])[^\s"',;]{4,}/gi, '$1[omitido]'],
  [/\b([Bb]earer|BEARER|[Bb]asic|BASIC)(\s+)(?=[A-Za-z._~+/=-]*[0-9]|[A-Za-z0-9._~+/=-]*[a-z][A-Z])[A-Za-z0-9._~+/=-]{16,}/g, '$1$2[omitido]'],
  [new RegExp(`${KEY}\\s*[:=]\\s*)(?:"(?!${PLACEHOLDER}")[^"\\n]+"|'(?!${PLACEHOLDER}')[^'\\n]+')`, 'gi'), '$1[omitido]'],
  // Também numa linha seguinte; um marcador de lista ou de tabela não é um valor.
  [new RegExp(`${KEY}\\s*[:=]\\s*)(?!${PLACEHOLDER}(?![^\\s"',;]))(?![-*•#|>](?:\\s|$))[^\\s"',;=][^\\s"',;]*`, 'gi'), '$1[omitido]'],
  [new RegExp(`((?<![A-Za-z0-9_])--?(?:password|passwd|senha|secret|token|api[-_]?key)(?![A-Za-z0-9_-])[ \\t]+)(?!-)(?!${PLACEHOLDER}(?![^\\s"',;]))(?:"[^"\\n]+"|'[^'\\n]+'|[^\\s"',;]+)`, 'gi'), '$1[omitido]'],
];

export function redactSecrets(text) {
  return SECRETS.reduce((value, [pattern, replacement]) => value.replace(pattern, replacement), String(text ?? ''));
}

export const hasSecret = text => redactSecrets(text) !== String(text ?? '');

/** Recusa antes de gravar; a mensagem nunca repete o valor. */
export function refuseSecret(name, value) {
  if (hasSecret(value)) throw new Error(`${name} contém o que parece um segredo; retira-o e refere onde está guardado.`);
}

export function checkObjective(value) {
  if (typeof value !== 'string' || !value.trim()) throw new Error('Indica --objective.');
  // Segue tal como foi escrito, incluindo espaços e quebras nas pontas.
  const text = value;
  if (!text.isWellFormed() || text.includes('\0')) throw new Error('O objetivo tem caracteres Unicode inválidos.');
  if (Buffer.byteLength(text) > MAX_OBJECTIVE_BYTES) {
    throw new Error(`O objetivo excede ${MAX_OBJECTIVE_BYTES} bytes; guarda o detalhe num ficheiro e refere-o.`);
  }
  refuseSecret('O objetivo', text);
  return text;
}

/** Todas as cadeias de um valor JSON sem segredos. */
export function redactDeep(value) {
  if (typeof value === 'string') return redactSecrets(value);
  if (Array.isArray(value)) return value.map(redactDeep);
  if (value && typeof value === 'object') return Object.fromEntries(Object.entries(value).map(([key, item]) => [key, redactDeep(item)]));
  return value;
}
