/** Leitura segmentada com orçamento aproximado e cache local opt-in de conteúdo não sensível. */
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { upstreamState, canonicalComparison } from './alignment.mjs';

const CACHE = '.chuck/cache/context';
const EXT = new Set(['.md', '.mdx', '.txt', '.json', '.yml', '.yaml']);
const SENSITIVE_PATH = /(^|\/)(?:\.env(?:\.|$)|\.git(?:\/|$)|secrets?(?:\/|\.|$)|credentials(?:\/|\.|$)|\.ssh(?:\/|$)|\.aws(?:\/|$)|\.chuck\/state(?:\/|$)|\.chuck\/cache(?:\/|$))/i;
const SENSITIVE_TEXT = /-----BEGIN (?:[A-Z ]* )?PRIVATE KEY-----|\b(?:ghp|gho|ghu|ghs|ghr)_[A-Za-z0-9]{30,}\b|\bsk-(?:proj-)?[A-Za-z0-9_-]{20,}\b|\b(?:AKIA|ASIA)[A-Z0-9]{16}\b/;
function die(message) { throw new Error(message); }
function boundedNumber(value, fallback, min, max) {
  const n = value === undefined ? fallback : Number(value);
  if (!Number.isSafeInteger(n) || n < min || n > max) die(`Valor numérico inválido (mínimo ${min}, máximo ${max}).`);
  return n;
}
function digest(data) { return crypto.createHash('sha256').update(data).digest('hex'); }
function resolveDocument(project, arg) {
  if (!arg || typeof arg !== 'string') die('Indica --file relativo ao projeto.');
  if (path.isAbsolute(arg) || /\\/.test(arg) || arg.includes('\0')) die('Usa apenas caminhos relativos normais.');
  const relative = path.posix.normalize(arg);
  if (relative === '..' || relative.startsWith('../') || SENSITIVE_PATH.test(relative)) die('Caminho privado ou fora do projeto não permitido.');
  if (!EXT.has(path.extname(relative).toLowerCase())) die('Leitura seletiva só para documentação (.md, .mdx, .txt, .json, .yml, .yaml).');
  const file = path.join(project, relative);
  if (!fs.existsSync(file) || !fs.statSync(file).isFile()) die('Ficheiro não encontrado.');
  const realProject = fs.realpathSync(project);
  const realFile = fs.realpathSync(file);
  if (!realFile.startsWith(`${realProject}${path.sep}`)) die('Ficheiro aponta para fora do projeto.');
  if (SENSITIVE_PATH.test(path.relative(realProject, realFile).replaceAll('\\', '/'))) die('Symlink aponta para caminho sensível.');
  if (fs.statSync(realFile).size > 2 * 1024 * 1024) die('Ficheiro demasiado grande para leitura seletiva.');
  return { relative, file: realFile };
}
export function contextCommand(project, args) {
  const action = args._?.[0] || 'doctor';
  if (!['doctor', 'read'].includes(action)) die('Usa context doctor|read.');
  if (action === 'doctor') {
    const git = args => spawnSync('git', args, { cwd: project, encoding: 'utf8' });
    const status = git(['status', '--porcelain']);
    const head = git(['rev-parse', 'HEAD']);
    const network = { offline: Boolean(args.offline), fetch: Boolean(args.fetch) };
    const upstream = upstreamState(project, network);
    const manifests = ['package.json', 'pyproject.toml', 'requirements.txt', 'composer.json', 'go.mod', 'Cargo.toml', 'frontend/package.json', 'dashboard/requirements.txt'].filter(file => fs.existsSync(path.join(project, file)));
    const readVersion = file => {
      try { return JSON.parse(fs.readFileSync(path.join(project, file), 'utf8')).version; }
      catch { return null; }
    };
    let contractMatchesLock = null;
    try {
      const lock = JSON.parse(fs.readFileSync(path.join(project, '.chuck/toolkit-lock.json'), 'utf8'));
      const contract = fs.readFileSync(path.join(project, '.chuck/AGENTS.md'), 'utf8');
      const normalized = contract.replace(/\r\n/g, '\n');
      contractMatchesLock = [contract, normalized, normalized.replace(/\n/g, '\r\n')].some(text => digest(text) === lock.files['.chuck/AGENTS.md']);
    } catch { /* Missing or invalid metadata is reported as unknown. */ }
    const dependencies = {};
    for (const [pattern, command, flags] of [
      [/package\.json$/, 'npm', ['--version']],
      [/(?:pyproject\.toml|requirements\.txt)$/, 'python', ['--version']],
      [/composer\.json$/, 'php', ['--version']],
      [/go\.mod$/, 'go', ['version']],
      [/Cargo\.toml$/, 'cargo', ['--version']]
    ]) {
      if (!manifests.some(file => pattern.test(file))) continue;
      const options = { cwd: project, encoding: 'utf8', timeout: 5000 };
      const result = process.platform === 'win32' && command === 'npm'
        ? spawnSync('cmd.exe', ['/d', '/c', 'npm --version'], options)
        : spawnSync(command, flags, options);
      dependencies[command] = result.status === 0 ? result.stdout.trim().split(/\r?\n/)[0] : 'unavailable';
    }
    console.log(JSON.stringify({
      reading: 'explicit-only', cache: 'opt-in', cacheRoot: CACHE, defaultMaxApproxTokens: 1200, maxFileBytes: 2097152, exactTokenizer: false,
      project, checkedAt: new Date().toISOString(), git: { head: head.status === 0 ? head.stdout.trim() : null, dirty: status.status === 0 ? Boolean(status.stdout.trim()) : null, divergence: upstream.ahead === null ? null : `${upstream.ahead}\t${upstream.behind}`, upstream },
      runtime: { node: process.version, manifest: readVersion('.chuck/manifest.json'), lock: readVersion('.chuck/toolkit-lock.json'), contractMatchesLock, distribution: canonicalComparison(project, { ...network, canonical: typeof args.canonical === 'string' ? args.canonical : undefined }) },
      context: ['PROJECT_CONTEXT.md', 'COMMANDS.md', '.chuck/state/HANDOFF.md'].filter(file => fs.existsSync(path.join(project, file))),
      manifests, dependencies
    }, null, 2)); return;
  }
  const { relative, file } = resolveDocument(project, args.file);
  const maxTokens = boundedNumber(args['max-tokens'], 1200, 64, 4000);
  const startLine = boundedNumber(args['start-line'], 1, 1, 10000000);
  const endLine = boundedNumber(args['end-line'], 10000000, startLine, 10000000);
  const ttlHours = boundedNumber(args['ttl-hours'], 24, 1, 168);
  const source = fs.readFileSync(file, 'utf8');
  if (source.includes('\0') || SENSITIVE_TEXT.test(source)) die('Conteúdo binário ou potencialmente sensível: leitura seletiva bloqueada.');
  const sourceHash = digest(source);
  const key = digest(JSON.stringify({ relative, sourceHash, startLine, endLine, maxTokens, v: 1 }));
  const cacheFile = path.join(project, CACHE, `${key}.json`);
  const useCache = Boolean(args.cache);
  if (useCache && fs.existsSync(cacheFile) && !fs.lstatSync(cacheFile).isSymbolicLink() && Date.now() - fs.statSync(cacheFile).mtimeMs < ttlHours * 3600000) {
    const saved = JSON.parse(fs.readFileSync(cacheFile, 'utf8'));
    // Em cache hit, não repetir o excerto por defeito: evita reinjetar tokens já lidos.
    const { content, ...metadata } = saved;
    console.log(JSON.stringify({ ...metadata, cacheHit: true, contentOmitted: !args.replay, ...(args.replay ? { content } : {}) }, null, 2)); return;
  }
  const lines = source.split(/\r?\n/);
  const selected = lines.slice(startLine - 1, Math.min(endLine, lines.length));
  // Um token não corresponde a um número fixo de caracteres; isto é apenas limite heurístico.
  const maxChars = maxTokens * 3;
  const result = [];
  let chars = 0;
  for (const line of selected) {
    if (chars + line.length + 1 > maxChars) break;
    result.push(line); chars += line.length + 1;
  }
  if (!result.length && selected.length) die('Primeira linha ultrapassa o orçamento: aumenta --max-tokens ou seleciona um intervalo adequado.');
  const nextLine = startLine - 1 + result.length < Math.min(endLine, lines.length) ? startLine + result.length : null;
  const output = {
    file: relative, sourceHash, lineStart: startLine, lineEnd: startLine + result.length - 1,
    nextLine, totalLines: lines.length, maxApproxTokens: maxTokens,
    estimatedTokensUpperBound: Math.ceil(chars / 3), exactTokenCount: false,
    content: result.join('\n')
  };
  if (useCache) {
    fs.mkdirSync(path.dirname(cacheFile), { recursive: true });
    if (!fs.realpathSync(path.dirname(cacheFile)).startsWith(`${fs.realpathSync(project)}${path.sep}`)) die('Cache aponta para fora do projeto.');
    const ignore = path.join(project, '.chuck/cache/.gitignore');
    if (!fs.existsSync(ignore)) fs.writeFileSync(ignore, '*\n!.gitignore\n', { flag: 'wx' });
    const data = JSON.stringify(output);
    // Sem crescimento ilimitado: não criar novas entradas acima de 250 objetos locais.
    if (Buffer.byteLength(data) <= 20 * 1024 && (fs.existsSync(cacheFile) || fs.readdirSync(path.dirname(cacheFile)).filter(x => x.endsWith('.json')).length < 250)) {
      if (fs.existsSync(cacheFile) && fs.lstatSync(cacheFile).isSymbolicLink()) die('Cache aponta para symlink: acesso bloqueado.');
      fs.writeFileSync(cacheFile, data, { flag: 'w' });
    }
    // No persistent cache by default; content-addressed key prevents stale reads.
  }
  console.log(JSON.stringify({ ...output, cacheHit: false }, null, 2));
}
