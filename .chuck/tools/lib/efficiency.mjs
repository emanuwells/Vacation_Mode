/** Telemetria local opt-in: números agregados, sem prompts, código ou identificadores de utilizador. */
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';

const MAX_RECORDS = 100000;
const MAX_LEDGER_BYTES = 16 * 1024 * 1024;
const FILE = '.chuck/state/efficiency/metrics.jsonl';
const SOURCES = new Set(['provider', 'manual']);
const VARIANTS = new Set(['chuck', 'direct']);
function fail(message) { throw new Error(message); }
function identifier(raw, name) {
  const value = String(raw ?? '');
  if (!/^[a-zA-Z0-9][a-zA-Z0-9_.-]{0,79}$/.test(value)) fail(`${name} deve conter só letras, números, _, . ou - (até 80).`);
  return value;
}
function integer(raw, name, mandatory = true) {
  if ((raw === undefined || raw === null || raw === '') && !mandatory) return null;
  const n = Number(raw);
  if (!Number.isSafeInteger(n) || n < 0 || n > 1000000000) fail(`${name} tem de ser inteiro não negativo válido.`);
  return n;
}
function boolean(raw) {
  if (raw === true || raw === 'true') return true;
  if (raw === false || raw === 'false') return false;
  fail('Usa --success true|false; não é permitido inferir sucesso.');
}
function ledger(project) { return path.join(project, FILE); }
function records(project) {
  const file = ledger(project);
  if (!fs.existsSync(file)) return [];
  if (fs.lstatSync(file).isSymbolicLink()) fail('Ledger não pode ser symlink.');
  if (fs.statSync(file).size > MAX_LEDGER_BYTES) fail('Ledger excedeu o tamanho máximo. Arquiva-o antes de continuar.');
  const lines = fs.readFileSync(file, 'utf8').split('\n').filter(Boolean);
  if (lines.length > MAX_RECORDS) fail('Ledger excedeu o limite de registos.');
  return lines.map((line, i) => {
    try { const record = JSON.parse(line); return record.variant === 'wells' ? { ...record, variant: 'chuck' } : record; }
    catch { fail(`Registo inválido no ledger, linha ${i + 1}.`); }
  });
}
function usageFile(project, raw) {
  if (!raw) return null;
  const file = path.resolve(project, String(raw));
  if (!file.startsWith(`${path.resolve(project)}${path.sep}`) || !fs.existsSync(file) || fs.lstatSync(file).isSymbolicLink() || !fs.realpathSync(file).startsWith(`${fs.realpathSync(project)}${path.sep}`) || fs.statSync(file).size > 1024 * 1024) fail('Ficheiro de usage fora do projeto, simbólico ou excessivo.');
  const parsed = JSON.parse(fs.readFileSync(file, 'utf8'));
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) fail('Usage JSON inválido.');
  // Só campos numéricos explícitos do fornecedor, nunca payloads de mensagens/logs.
  const usage = parsed.usage ?? parsed;
  if (!usage || typeof usage !== 'object' || Array.isArray(usage)) fail('Objeto usage não encontrado.');
  return {
    input: usage.input_tokens ?? usage.inputTokens,
    output: usage.output_tokens ?? usage.outputTokens,
    cached: usage.cache_read_input_tokens ?? usage.cached_input_tokens ?? usage.cachedInputTokens,
    cacheWrite: usage.cache_creation_input_tokens ?? usage.cache_creation_tokens,
    tool: usage.tool_tokens ?? usage.toolTokens,
    toolCalls: usage.tool_calls ?? usage.toolCalls
  };
}
function sum(items, prop) { return items.reduce((acc, x) => acc + (x[prop] ?? 0), 0); }
function median(nums) {
  if (!nums.length) return null;
  const sorted = [...nums].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
}
function totals(items) {
  return { runs: items.length, inputTokens: sum(items, 'inputTokens'), outputTokens: sum(items, 'outputTokens'), cacheReadTokens: sum(items, 'cacheReadTokens'), cacheWriteTokens: sum(items, 'cacheWriteTokens'), toolTokens: sum(items, 'toolTokens'), toolCalls: sum(items, 'toolCalls'), durationMs: sum(items, 'durationMs'), successful: items.filter(x => x.success).length };
}
function compare(entries, minPairs, qualityFloor) {
  const byTask = new Map();
  for (const item of entries) {
    const found = byTask.get(item.task) || {};
    // Última execução por variante; nunca somar tentativas de uma mesma tarefa.
    found[item.variant] = item;
    byTask.set(item.task, found);
  }
  const pairs = [...byTask.entries()].filter(([, variants]) => variants.chuck && variants.direct).map(([task, variants]) => ({ task, chuck: variants.chuck, direct: variants.direct }));
  const valid = pairs.filter(x => x.chuck.success && x.direct.success);
  const verified = valid.filter(x => x.chuck.quality !== null && x.direct.quality !== null && x.chuck.quality >= qualityFloor && x.direct.quality >= qualityFloor);
  const changes = valid.filter(x => x.direct.inputTokens + x.direct.outputTokens > 0).map(x => {
    const direct = x.direct.inputTokens + x.direct.outputTokens;
    const wells = x.chuck.inputTokens + x.chuck.outputTokens;
    return (direct - wells) / direct * 100;
  });
  const qualityObserved = valid.every(x => x.chuck.quality !== null && x.direct.quality !== null);
  const allProvider = valid.every(x => x.chuck.source === 'provider' && x.direct.source === 'provider');
  const gate = valid.length >= minPairs && qualityObserved && verified.length === valid.length && allProvider;
  return {
    pairedTasks: pairs.length, successfulPairs: valid.length, qualityCheckedPairs: verified.length,
    minimumPairs: minPairs, qualityFloor,
    measurementCriteriaMet: gate && changes.length >= minPairs, independentQualityAudited: false, efficiencyProven: false,
    medianTokenReductionPercent: changes.length ? Number(median(changes).toFixed(2)) : null,
    direct: totals(valid.map(x => x.direct)), chuck: totals(valid.map(x => x.chuck)),
    note: gate ? 'Dados suficientes para comparar medições registadas; qualidade autodeclarada, amostra e desenho experimental continuam por validar independentemente.' : 'Sem amostra, telemetria do fornecedor ou qualidade suficiente: não declarar poupanças comprovadas.',
    source: [...new Set(valid.flatMap(x => [x.chuck.source, x.direct.source]))].sort()
  };
}
export function efficiencyCommand(project, args) {
  const action = args._?.[0] || 'doctor';
  if (!['doctor', 'record', 'report', 'benchmark'].includes(action)) fail('Usa efficiency doctor|record|report|benchmark.');
  const existing = records(project);
  if (action === 'doctor') {
    console.log(JSON.stringify({ status: 'opt-in', ledger: FILE, records: existing.length, providerUsageAutomaticallyCollected: false, storesPrompts: false, variants: [...VARIANTS] }, null, 2)); return;
  }
  if (action === 'record') {
    const task = identifier(args.task, 'task');
    const run = identifier(args.run || crypto.randomUUID(), 'run');
    const variant = identifier(args.variant, 'variant');
    if (!VARIANTS.has(variant)) fail('Usa --variant chuck|direct.');
    const source = identifier(args.source || (args['usage-file'] ? 'provider' : 'manual'), 'source');
    if (!SOURCES.has(source)) fail('Usa --source provider|manual.');
    if (source === 'provider' && !args['usage-file']) fail('Fonte provider exige --usage-file; não inventar telemetria.');
    if (existing.some(x => x.run === run)) fail('run já registado; registos duplicados não são permitidos.');
    const usage = usageFile(project, args['usage-file']);
    const inputTokens = integer(usage?.input ?? args['input-tokens'], 'input-tokens');
    const outputTokens = integer(usage?.output ?? args['output-tokens'], 'output-tokens');
    const cacheReadTokens = integer(usage?.cached ?? args['cached-tokens'] ?? 0, 'cached-tokens');
    const cacheWriteTokens = integer(usage?.cacheWrite ?? args['cache-write-tokens'] ?? 0, 'cache-write-tokens');
    const toolTokens = integer(usage?.tool ?? args['tool-tokens'], 'tool-tokens', false);
    const toolCalls = integer(usage?.toolCalls ?? args['tool-calls'], 'tool-calls', false);
    const durationMs = integer(args['duration-ms'], 'duration-ms');
    const quality = integer(args.quality, 'quality', false);
    if (quality !== null && quality > 100) fail('quality tem de estar entre 0 e 100.');
    const record = { timestamp: new Date().toISOString(), task, run, variant, source, inputTokens, outputTokens, cacheReadTokens, cacheWriteTokens, toolTokens, toolCalls, durationMs, success: boolean(args.success), quality };
    // Guardar apenas métricas allowlistadas, sem prompts, ficheiros de código ou payloads de ferramentas.
    const file = ledger(project);
    fs.mkdirSync(path.dirname(file), { recursive: true });
    if (!fs.realpathSync(path.dirname(file)).startsWith(`${fs.realpathSync(project)}${path.sep}`)) fail('Ledger aponta para fora do projeto.');
    // Protege também projetos consumidores que ainda não atualizaram a .gitignore da raiz.
    const ignore = path.join(path.dirname(file), '.gitignore');
    if (!fs.existsSync(ignore)) fs.writeFileSync(ignore, '*\n!.gitignore\n', { flag: 'wx' });
    if (fs.existsSync(file) && fs.lstatSync(file).isSymbolicLink()) fail('Ledger não pode ser symlink.');
    if (existing.length >= MAX_RECORDS) fail('Ledger cheio.');
    fs.appendFileSync(file, `${JSON.stringify(record)}\n`, { encoding: 'utf8', flag: 'a' });
    console.log(JSON.stringify({ recorded: true, task, run, variant, source })); return;
  }
  const filtered = args.task ? existing.filter(x => x.task === identifier(args.task, 'task')) : existing;
  if (action === 'report') {
    console.log(JSON.stringify({ records: filtered.length, chuck: totals(filtered.filter(x => x.variant === 'chuck')), direct: totals(filtered.filter(x => x.variant === 'direct')), measurementSources: [...new Set(filtered.map(x => x.source))], note: 'Contadores do fornecedor ou introduzidos manualmente; toolTokens podem não estar disponíveis. Não equivale a poupança comprovada.' }, null, 2)); return;
  }
  const minPairs = integer(args['min-pairs'] ?? 3, 'min-pairs');
  const qualityFloor = integer(args['quality-floor'] ?? 80, 'quality-floor');
  if (minPairs < 1 || minPairs > 100 || qualityFloor > 100) fail('Limites benchmark inválidos.');
  console.log(JSON.stringify(compare(filtered, minPairs, qualityFloor), null, 2));
}
