/** Claude Code Cloud: ativação por repositório, sessão da VM, diagnóstico e dependências. Ver `docs/CLOUD.md`. */
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { claudePermissions, doctor as agents, mergeList, writeSettings } from './collab.mjs';

/** Prefixo de todos os hooks versionados: fora da Cloud terminam aqui e o comportamento local não muda. */
export const GATE = '[ "${CLAUDE_CODE_REMOTE:-}" = true ] || exit 0; ';
const MARKER = '<!-- chuck:cloud -->';
const END = '<!-- /chuck:cloud -->';
const ROOT_CLAUDE = 'CLAUDE.md';
const NESTED_CLAUDE = '.claude/CLAUDE.md';
const remote = () => process.env.CLAUDE_CODE_REMOTE === 'true';
const TOOLKIT = '"$CLAUDE_PROJECT_DIR/.chuck/tools/chuck-toolkit.mjs"';

const exists = file => fs.lstatSync(file, { throwIfNoEntry: false }) !== undefined;
const readText = file => (exists(file) ? fs.readFileSync(file, 'utf8') : '');
const readJson = file => (exists(file) ? JSON.parse(fs.readFileSync(file, 'utf8')) : null);
const jsonText = value => `${JSON.stringify(value, null, 2)}\n`;

function git(project, ...args) {
  return spawnSync('git', args, { cwd: project, encoding: 'utf8', timeout: 20000 });
}
const tracked = (project, relative) => git(project, 'ls-files', '--error-unmatch', '--', relative).status === 0;
const ignored = (project, relative) => git(project, 'check-ignore', '-q', '--no-index', '--', relative).status === 0;

function canonicalSettings(project, runtimeDir) {
  return JSON.parse(fs.readFileSync(path.join(project, runtimeDir, 'adapters', 'claude', 'settings.json'), 'utf8'));
}

/** Os hooks do adaptador canónico, condicionados à Cloud, mais o arranque da sessão na VM. Sem permissões: essas
 * valeriam também no VS Code. */
export function projection(canonical) {
  const hooks = {};
  for (const [event, entries] of Object.entries(canonical.hooks)) {
    hooks[event] = entries.map(entry => ({
      ...entry,
      // Na Cloud há ferramentas GitHub integradas: o guard também as vê.
      ...(event === 'PreToolUse' && { matcher: `${entry.matcher}|mcp__.*` }),
      hooks: entry.hooks.map(hook => ({ ...hook, command: GATE + hook.command }))
    }));
  }
  hooks.SessionStart = [...(hooks.SessionStart || []), {
    matcher: 'startup|resume|clear|compact',
    hooks: [{ type: 'command', command: `${GATE}node ${TOOLKIT} cloud session --project "$CLAUDE_PROJECT_DIR"`, shell: 'bash', timeout: 20 }]
  }];
  return { $schema: canonical.$schema, hooks };
}

/** Separa o que é da projeção (hooks condicionados) do que é do utilizador. */
function split(settings) {
  const own = {};
  const gated = {};
  for (const [event, entries] of Object.entries(settings.hooks || {})) {
    for (const entry of entries) {
      const cloud = (entry.hooks || []).filter(hook => String(hook.command || '').startsWith(GATE));
      const local = (entry.hooks || []).filter(hook => !cloud.includes(hook));
      if (cloud.length) (gated[event] ||= []).push({ ...entry, hooks: cloud });
      if (local.length || !entry.hooks?.length) (own[event] ||= []).push({ ...entry, hooks: local });
    }
  }
  const { hooks, $schema, ...rest } = settings;
  if (Object.keys(own).length) rest.hooks = own;
  return { own: rest, gated };
}

const plain = value => value !== null && typeof value === 'object' && !Array.isArray(value);

/** Une definições em profundidade: `over` prevalece nos valores, as listas juntam-se sem duplicar. */
export function mergeSettings(base, over) {
  const merged = { ...base };
  for (const [key, value] of Object.entries(over)) {
    const current = merged[key];
    if (plain(current) && plain(value)) merged[key] = mergeSettings(current, value);
    else if (Array.isArray(current) && Array.isArray(value)) merged[key] = mergeList(current, value);
    else merged[key] = value;
  }
  return merged;
}

/** O que um settings.json versionado traz além da projeção: isso valeria também no VS Code. */
const sharedConfig = settings => Object.keys(split(settings).own).filter(key => key !== '$schema');

/** O que o ficheiro tem além do bloco do Chuck: é do projeto. */
function outsideBlock(text) {
  const start = text.indexOf(MARKER);
  const end = text.indexOf(END);
  if (start < 0 || end < start) return text.trim();
  return [text.slice(0, start), text.slice(end + END.length)].map(part => part.trim()).filter(Boolean).join('\n\n');
}

/** Só um par ordenado, ou nenhum marcador, deixa saber o que é do Chuck e o que é do projeto. */
function broken(text) {
  const starts = text.split(MARKER).length - 1;
  const ends = text.split(END).length - 1;
  return starts !== ends || starts > 1 || text.indexOf(END) < text.indexOf(MARKER);
}

/** `.claude/CLAUDE.md` deixa a raiz limpa; um `CLAUDE.md` com texto do projeto fica onde está. */
const claudeFile = project => (outsideBlock(readText(path.join(project, ROOT_CLAUDE))) ? ROOT_CLAUDE : NESTED_CLAUDE);

/** O import resolve-se a partir da pasta do próprio ficheiro. */
const agentsImport = (project, file) => (tracked(project, 'AGENTS.md') ? (file === NESTED_CLAUDE ? '@../AGENTS.md' : '@AGENTS.md') : null);

export function claudeMd(current, importLine, runtimeDir = '.chuck') {
  const start = current.indexOf(MARKER);
  const end = current.indexOf(END);
  const before = start < 0 ? current : current.slice(0, start);
  const after = start >= 0 && end > start ? current.slice(end + END.length) : '';
  if (start >= 0 && end < start) return current;
  const block = [
    MARKER,
    '# Chuck',
    '',
    `Antes de desenvolver, lê \`${runtimeDir}/AGENTS.md\`, o contrato canónico, e segue o routing progressivo.`,
    '',
    'Só numa sessão Cloud (`CLAUDE_CODE_REMOTE=true`); fora dela ignora estes pontos:',
    '',
    `- Antes de escrever, corre \`node ${runtimeDir}/tools/chuck-toolkit.mjs cloud canary --project .\`: o guard tem de o recusar. Se o comando correr, os hooks não estão ativos: não escrevas e diz porquê.`,
    '- O trabalho é desenvolvimento isolado: não contactes produção. Sem o revisor independente que o perfil exige, o pedido fica pendente.',
    `- Antes de terminar, grava \`node ${runtimeDir}/tools/chuck-toolkit.mjs collab checkpoint export --project . --id <id> --next "..."\`, faz commit e pede a aprovação de \`git push -u origin claude/<nome>\`.`
  ];
  if (importLine && !`${before}${after}`.includes(importLine)) block.push('', importLine);
  block.push(END);
  const head = before.trimEnd();
  const tail = after.trim();
  return `${head ? `${head}\n\n` : ''}${block.join('\n')}\n${tail ? `\n${tail}\n` : ''}`;
}

/** Ponteiro para a skill canónica: sem cópia nem symlink, não há o que divergir. */
export function skillPointer(canonical, runtimeDir = '.chuck') {
  const frontmatter = /^---\r?\n([\s\S]*?)\r?\n---/.exec(canonical)?.[1];
  if (!frontmatter) throw new Error('A skill canónica /chuck não tem frontmatter.');
  return `---\n${frontmatter.replace(/\r\n/g, '\n')}\n---\n\n${MARKER}\nLê \`${runtimeDir}/adapters/claude/user-skills/chuck/SKILL.md\` na raiz do projeto e aplica as suas instruções a esta tarefa.\n\nTarefa: $ARGUMENTS\n`;
}

const allowlist = nested => ['/.claude/*', '!/.claude/settings.json', ...(nested ? [`!/${NESTED_CLAUDE}`] : []), '!/.claude/skills/',
  '/.claude/skills/*', '!/.claude/skills/chuck/', '/.claude/skills/chuck/*', '!/.claude/skills/chuck/SKILL.md'];

/** Troca a exclusão da pasta inteira pela lista exata do que se publica. */
export function allowIgnore(current, nested = true) {
  const wanted = allowlist(nested);
  const known = new Set(allowlist(true));
  const eol = current.includes('\r\n') ? '\r\n' : '\n';
  const drop = new Set(['/.claude/', '.claude/', '/.claude', '.claude', '/.claude/settings.json', '.claude/settings.json']);
  const lines = current.split(/\r?\n/);
  const settled = wanted.every(rule => lines.includes(rule)) && !lines.some(line => known.has(line) && !wanted.includes(line));
  if (settled && !lines.some(line => drop.has(line.trim()))) return current;
  const at = lines.findIndex(line => drop.has(line.trim()) || known.has(line));
  const kept = lines.filter(line => !drop.has(line.trim()) && !known.has(line));
  const position = at < 0 ? kept.length - (kept.at(-1) === '' ? 1 : 0) : Math.min(at, kept.length);
  kept.splice(position, 0, ...wanted);
  return `${kept.join(eol).replace(/(?:\r?\n)*$/, '')}${eol}`;
}

const published = claude => [claude, '.claude/settings.json', '.claude/skills/chuck/SKILL.md'];
const PRIVATE = ['.claude/settings.local.json', '.claude/settings.json.chuck-backup-1', '.claude/settings.local.json.chuck-backup-1',
  '.claude/scheduled_tasks.lock', '.claude/skills/pessoal/SKILL.md', '.claude/skills/chuck/notas.md'];

/** Os ficheiros da Cloud não entram em arquivos de publicação (`git archive`): um destino instalado, como um
 * executor sem Git com o seu próprio `.claude/settings.json`, ficaria com o da Cloud por cima. */
export function exportIgnore(current, files, removed = []) {
  const eol = current.includes('\r\n') ? '\r\n' : '\n';
  const rule = file => `/${file} export-ignore`;
  // Cada linha fica com o seu fim: num ficheiro misto, as outras não mudam.
  const gone = removed.map(rule);
  const kept = current.split(/(?<=\n)/).filter(line => !gone.includes(line.replace(/\r?\n$/, ''))).join('');
  const lines = kept.split(/\r?\n/);
  const missing = files.map(rule).filter(line => !lines.includes(line));
  if (!missing.length) return kept;
  return `${kept && !kept.endsWith('\n') ? `${kept}${eol}` : kept}${missing.join(eol)}${eol}`;
}

/** Estado dos ficheiros versionados face ao runtime. */
export function entrypoints(project, runtimeDir = '.chuck') {
  const canonical = canonicalSettings(project, runtimeDir);
  const state = (relative, matches) => {
    const file = path.join(project, relative);
    if (!exists(file)) return 'missing';
    if (!matches(fs.readFileSync(file, 'utf8'))) return 'drift';
    return tracked(project, relative) ? 'ok' : 'untracked';
  };
  const skill = skillPointer(fs.readFileSync(path.join(project, runtimeDir, 'adapters', 'claude', 'user-skills', 'chuck', 'SKILL.md'), 'utf8'), runtimeDir);
  const claude = claudeFile(project);
  const other = readText(path.join(project, claude === ROOT_CLAUDE ? NESTED_CLAUDE : ROOT_CLAUDE));
  return {
    // `ok` só quando a ativação não teria nada a mudar: um único bloco, inteiro e atual.
    claudeMd: state(claude, raw => {
      const text = raw.replace(/\r\n/g, '\n');
      return !other.includes(MARKER) && !broken(other) && !broken(text) && text.includes(MARKER) &&
        claudeMd(text, agentsImport(project, claude), runtimeDir) === text;
    }),
    settings: state('.claude/settings.json', text => {
      try {
        const current = JSON.parse(text);
        const { gated } = split(current);
        const wanted = split(projection(canonical)).gated;
        return !sharedConfig(current).length && Object.keys(gated).length === Object.keys(wanted).length &&
          Object.entries(wanted).every(([event, entries]) => JSON.stringify(gated[event]) === JSON.stringify(entries));
      } catch { return false; }
    }),
    skill: state('.claude/skills/chuck/SKILL.md', text => text.replace(/\r\n/g, '\n') === skill)
  };
}

/** Ativa a Cloud neste repositório. Sem `apply` apenas diz o que faria. */
export function enable(project, runtimeDir = '.chuck', apply = false) {
  if (git(project, 'rev-parse', '--is-inside-work-tree').status !== 0) throw new Error('A ativação Cloud precisa de um repositório Git.');
  if (!tracked(project, `${runtimeDir}/AGENTS.md`)) throw new Error(`${runtimeDir}/AGENTS.md tem de estar versionado: a Cloud só vê o que está no clone.`);
  const at = relative => path.join(project, relative);
  for (const relative of ['.claude', '.claude/skills', '.claude/skills/chuck', '.claude/settings.local.json', '.gitignore', '.gitattributes',
    ROOT_CLAUDE, ...published(NESTED_CLAUDE)]) {
    if (fs.lstatSync(at(relative), { throwIfNoEntry: false })?.isSymbolicLink()) throw new Error(`${relative} está ligado externamente; ativação recusada.`);
  }
  for (const relative of [ROOT_CLAUDE, NESTED_CLAUDE]) {
    if (broken(readText(at(relative)))) throw new Error(`${relative} tem os marcadores do bloco Chuck incompletos; corrige antes de ativar.`);
  }
  const claude = claudeFile(project);
  const nested = claude === NESTED_CLAUDE;
  // Fora do Git e com texto próprio é privado: publicá-lo ou reescrevê-lo não é decisão da ativação.
  const hidden = readText(at(NESTED_CLAUDE));
  if (!tracked(project, NESTED_CLAUDE) && outsideBlock(hidden) && (nested || hidden.includes(MARKER))) {
    throw new Error(`Já existe um ${NESTED_CLAUDE} próprio e fora do Git; revê antes de ativar.`);
  }
  const wanted = projection(canonicalSettings(project, runtimeDir));
  const actions = [];
  const writes = new Map();
  const plan = (relative, content, reason) => {
    if (readText(at(relative)).replace(/\r\n/g, '\n') === content.replace(/\r\n/g, '\n')) return;
    writes.set(relative, content);
    actions.push(`${exists(at(relative)) ? 'atualizar' : 'criar'} ${relative}${reason ? ` (${reason})` : ''}`);
  };

  const remove = relative => {
    writes.set(relative, null);
    actions.push(`remover ${relative}`);
  };

  if (tracked(project, '.claude/settings.local.json')) throw new Error('.claude/settings.local.json está versionado; retira-o do Git antes de ativar.');
  const current = readJson(at('.claude/settings.json'));
  // Um settings.json fora do Git é configuração desta máquina: passa para settings.local.json antes de se publicar.
  // Versionado e com regras próprias, a decisão é de quem o versionou: a ativação não o mistura com a projeção.
  if (current && sharedConfig(current).length) {
    if (tracked(project, '.claude/settings.json')) {
      throw new Error(`O .claude/settings.json versionado tem configuração própria (${sharedConfig(current).join(', ')}). ` +
        'Passa-a para .claude/settings.local.json ou retira-a do ficheiro, faz commit e volta a ativar.');
    }
    const local = readJson(at('.claude/settings.local.json')) || {};
    plan('.claude/settings.local.json', jsonText(mergeSettings(split(current).own, local)), 'configuração local preservada');
  }
  plan('.claude/settings.json', jsonText(wanted), 'hooks só na Cloud');

  plan(claude, claudeMd(readText(at(claude)), agentsImport(project, claude), runtimeDir));
  // Um bloco no outro local seria lido a dobrar: sai, e o ficheiro também se não tiver mais nada.
  const other = nested ? ROOT_CLAUDE : NESTED_CLAUDE;
  const left = readText(at(other));
  if (left.includes(MARKER)) {
    const rest = outsideBlock(left);
    if (rest) plan(other, `${rest}\n`, 'retira o bloco repetido');
    else remove(other);
  }
  const skillFile = '.claude/skills/chuck/SKILL.md';
  if (exists(at(skillFile)) && !readText(at(skillFile)).includes(MARKER)) throw new Error(`Já existe uma skill própria em ${skillFile}; revê antes de ativar.`);
  plan(skillFile, skillPointer(fs.readFileSync(at(`${runtimeDir}/adapters/claude/user-skills/chuck/SKILL.md`), 'utf8'), runtimeDir));
  plan('.gitignore', allowIgnore(readText(at('.gitignore')), nested), 'lista exata de ficheiros publicados');
  // Só o que a ativação cria: o que o projeto já versionava continua a seguir nos seus arquivos.
  const created = published(claude).filter(relative => !tracked(project, relative));
  const removed = [...writes].filter(([, content]) => content === null).map(([relative]) => relative);
  plan('.gitattributes', exportIgnore(readText(at('.gitattributes')), created, removed), 'fora dos arquivos de publicação');

  if (!apply) return { applied: false, actions };

  // Primeiro as exclusões, conferidas no próprio Git: nenhuma cópia de configuração privada nasce sem elas.
  // As cópias conferem-se com o nome que vão ter, e uma falha em qualquer escrita repõe o que estava.
  const stamp = Date.now();
  const copies = new Map([...writes.keys()].filter(relative => relative.startsWith('.claude/settings') && exists(at(relative)))
    .map(relative => [relative, `${relative}.chuck-backup-${stamp}`]));
  const originals = new Map([...writes.keys()].map(relative => [relative, exists(at(relative)) ? fs.readFileSync(at(relative)) : null]));
  const made = new Set();
  const restore = (relative) => {
    const content = originals.get(relative);
    try {
      if (content === null) { if (exists(at(relative))) fs.rmSync(at(relative), { force: true }); }
      else if (!exists(at(relative)) || !fs.readFileSync(at(relative)).equals(content)) fs.writeFileSync(at(relative), content);
      return true;
    } catch { return false; }
  };
  try {
    if (writes.has('.gitignore')) fs.writeFileSync(at('.gitignore'), writes.get('.gitignore'));
    const hidden = published(claude).filter(relative => ignored(project, relative));
    const leaked = [...PRIVATE, ...(nested ? [] : [NESTED_CLAUDE]), ...copies.values()].filter(relative => !ignored(project, relative));
    if (hidden.length || leaked.length) {
      throw new Error(`As regras do .gitignore não ficam certas (ignorados: ${hidden.join(', ') || 'nenhum'}; expostos: ${leaked.join(', ') || 'nenhum'}). Nada foi alterado.`);
    }
    for (const [relative, content] of writes) {
      if (relative === '.gitignore') continue;
      const file = at(relative);
      if (content === null) {
        fs.rmSync(file, { force: true });
        continue;
      }
      fs.mkdirSync(path.dirname(file), { recursive: true });
      if (copies.has(relative)) {
        fs.copyFileSync(file, at(copies.get(relative)), fs.constants.COPYFILE_EXCL);
        made.add(relative);
      }
      fs.writeFileSync(file, content);
    }
  } catch (error) {
    // O `.gitignore` é o último: só volta atrás depois da configuração privada. Só se apagam as cópias feitas agora.
    const failed = [...writes.keys()].filter(name => name !== '.gitignore' && !restore(name));
    for (const relative of made) {
      if (failed.includes(relative)) continue;
      try { fs.rmSync(at(copies.get(relative)), { force: true }); } catch { failed.push(copies.get(relative)); }
    }
    // Com configuração privada por recuperar, a pasta inteira fica ignorada em vez de voltar às regras anteriores.
    if (failed.some(name => name.startsWith('.claude/settings'))) {
      try {
        fs.writeFileSync(at('.gitignore'), `${originals.get('.gitignore') ?? readText(at('.gitignore'))}\n/.claude/\n`);
      } catch { failed.push('.gitignore'); }
    } else if (writes.has('.gitignore') && !restore('.gitignore')) failed.push('.gitignore');
    if (!failed.length) throw error;
    throw new Error(`${error.message}\nRECUPERAÇÃO INCOMPLETA, revê antes de fazer commit: ${failed.join(', ')}.`);
  }
  return { applied: true, actions };
}

/** As permissões da VM: as canónicas, com o push condicionado a aprovação em vez de recusado. */
export function cloudPermissions(canonical) {
  const deny = canonical.permissions.deny.filter(rule => rule !== 'Bash(git push *)');
  for (const target of ['--force *', '-f *', '--delete *', '--mirror *', '--all *', '--tags *', '* main', '* master']) deny.push(`Bash(git push ${target})`);
  return { deny, ask: ['Bash(git push *)'] };
}

/** O hook de auditoria só grava se `.local/` existir, e um clone novo não a traz. Onde o projeto não a ignore, a
 * exclusão fica no `info/exclude` deste clone, sem tocar em ficheiros versionados. */
function prepareAudit(project) {
  const directory = path.join(project, '.local');
  if (fs.lstatSync(directory, { throwIfNoEntry: false })?.isSymbolicLink()) throw new Error('.local está ligado externamente.');
  if (!ignored(project, '.local/audit.jsonl')) {
    // Só o registo é excluído: o resto de `.local/` continua como o projeto o quer ver.
    const exclude = path.resolve(project, git(project, 'rev-parse', '--git-path', 'info/exclude').stdout.trim());
    const line = '/.local/audit.jsonl';
    fs.mkdirSync(path.dirname(exclude), { recursive: true });
    if (!readText(exclude).split(/\r?\n/).includes(line)) {
      fs.appendFileSync(exclude, `${readText(exclude).endsWith('\n') || !exists(exclude) ? '' : '\n'}${line}\n`);
    }
  }
  // Um ficheiro versionado ou uma regra `!` ganham à exclusão: sem o Git o ignorar de facto, não se cria a pasta.
  if (hidden(project) && !exists(directory)) fs.mkdirSync(directory);
}

// Sem `--no-index`: um ficheiro versionado conta como não ignorado.
const hidden = project => git(project, 'check-ignore', '-q', '--', '.local/audit.jsonl').status === 0;

/** Pronta a gravar num ficheiro privado; que grava de facto só se vê numa sessão real. */
function auditReady(project, runtimeDir) {
  if (!exists(path.join(project, runtimeDir, 'hooks', 'audit.py'))) return false;
  const directory = path.join(project, '.local');
  const file = path.join(directory, 'audit.jsonl');
  const target = fs.lstatSync(file, { throwIfNoEntry: false });
  if (!fs.lstatSync(directory, { throwIfNoEntry: false })?.isDirectory() || (target && !target.isFile()) || !hidden(project)) return false;
  try { fs.accessSync(target ? file : directory, fs.constants.W_OK); return true; } catch { return false; }
}

/** Hook SessionStart na VM: junta os denies ao settings.local.json do clone, que é ignorado e desaparece com ela.
 * Usa as funções da ativação local; só muda o destino e a regra do push. */
export function session(project, runtimeDir = '.chuck') {
  if (!remote()) return null;
  const relative = '.claude/settings.local.json';
  const file = path.join(project, relative);
  if (fs.lstatSync(file, { throwIfNoEntry: false })?.isSymbolicLink()) throw new Error('Configuração local ligada externamente.');
  const versioned = tracked(project, relative);
  if (!versioned) {
    const current = readJson(file) || {};
    const permissions = claudePermissions(current.permissions, cloudPermissions(canonicalSettings(project, runtimeDir)));
    writeSettings(file, { ...current, permissions, disableAllHooks: false });
  }
  prepareAudit(project);
  return { hookSpecificOutput: { hookEventName: 'SessionStart', additionalContext: [
    ...(versioned ? ['ATENÇÃO: .claude/settings.local.json está versionado; as permissões da Cloud não foram aplicadas. Não escrevas e avisa o operador.'] : []),
    'Chuck na Cloud: antes de escrever, corre `node .chuck/tools/chuck-toolkit.mjs cloud canary --project .` (tem de ser recusado).',
    'Dependências só com `cloud bootstrap --project . --apply`. Publica apenas com `git push -u origin claude/<nome>`, que pede aprovação.',
    'Retoma um checkpoint com `collab checkpoint import --project . --file .chuck/state/checkpoints/<id>.json`.'
  ].join(' ') } };
}

function version(command, args) {
  const result = spawnSync(command, args, { encoding: 'utf8', timeout: 15000 });
  return result.status === 0 ? `${result.stdout}${result.stderr}`.trim().split(/\r?\n/)[0] : null;
}
const python = () => (process.platform === 'win32'
  ? version('py', ['-3', '--version']) || version('python', ['--version'])
  : version('python3', ['--version']));

/** O guard responde ao que deve? Exercita o script; não prova que o cliente carrega os hooks (isso é o canário). */
function guardSelfTest(project, runtimeDir) {
  const run = event => spawnSync('bash', [path.join(project, runtimeDir, 'hooks', 'run.sh').replaceAll('\\', '/'), 'guard'], {
    cwd: project, input: JSON.stringify(event), encoding: 'utf8', timeout: 15000,
    env: { ...process.env, CLAUDE_CODE_REMOTE: 'true', CLAUDE_PROJECT_DIR: path.resolve(project) }
  });
  const denied = run({ tool_name: 'Bash', tool_input: { command: 'git push origin main' } });
  const asked = run({ tool_name: 'Bash', tool_input: { command: 'git push -u origin claude/teste' } });
  const allowed = run({ tool_name: 'Bash', tool_input: { command: 'git status' } });
  return denied.status === 2 && asked.status === 0 && asked.stdout.includes('"ask"') && allowed.status === 0 ? 'ok' : 'failed';
}

/** O `graph doctor` do toolkit, que escolhe o ambiente virtual do grafo quando existe. */
function graphMode(project, runtimeDir) {
  const result = spawnSync(process.execPath, [path.join(project, runtimeDir, 'tools', 'chuck-toolkit.mjs'), 'graph', '--project', path.resolve(project), 'doctor'],
    { cwd: project, encoding: 'utf8', timeout: 60000 });
  try { return JSON.parse(result.stdout).mode; } catch { return 'unavailable'; }
}

/** Todas as regras esperadas estão na VM, e nada as desliga. */
export function vmPermissions(local, canonical) {
  const wanted = cloudPermissions(canonical);
  const has = key => wanted[key].every(rule => local?.permissions?.[key]?.includes(rule));
  const open = local?.disableAllHooks === true || local?.permissions?.defaultMode === 'bypassPermissions';
  if (!has('deny') || !has('ask') || open) return 'missing';
  // Uma recusa geral do push ganha à aprovação: o único envio autorizado ficaria indisponível.
  return local.permissions.deny.includes('Bash(git push *)') ? 'conflict' : 'applied';
}

export function doctor(project, runtimeDir = '.chuck') {
  const cloud = remote();
  const manifest = readJson(path.join(project, runtimeDir, 'manifest.json'));
  const lock = readJson(path.join(project, runtimeDir, 'toolkit-lock.json'));
  const local = readJson(path.join(project, '.claude', 'settings.local.json'));
  const report = {
    environment: cloud ? 'cloud' : 'local',
    checkedAt: new Date().toISOString(),
    head: git(project, 'rev-parse', 'HEAD').stdout.trim(),
    branch: git(project, 'branch', '--show-current').stdout.trim(),
    dirty: git(project, 'status', '--porcelain').stdout.trim() !== '',
    runtime: { manifest: manifest?.version || null, lock: lock?.version || null },
    entrypoints: entrypoints(project, runtimeDir),
    guard: guardSelfTest(project, runtimeDir),
    vmPermissions: cloud ? vmPermissions(local, canonicalSettings(project, runtimeDir)) : 'not-applicable',
    audit: cloud ? (auditReady(project, runtimeDir) ? 'configured' : 'inactive') : 'not-applicable',
    tools: { node: process.version, python: python(), php: version('php', ['--version']), docker: version('docker', ['--version']) ? 'present-blocked-in-cloud' : 'absent' },
    graph: graphMode(project, runtimeDir),
    independentReviewer: cloud ? 'pending: a revisão faz-se no PC' : (agents().adapters.codex.installed ? 'installed' : 'unavailable'),
    mcp: 'nenhum MCP é configurado pela ativação Cloud',
    notProven: ['o cliente carrega os hooks: corre `cloud canary` e confirma que é recusado']
  };
  const reasons = [];
  for (const [name, value] of Object.entries(report.entrypoints)) if (value !== 'ok') reasons.push(`${name}: ${value}`);
  if (report.guard !== 'ok') reasons.push('o guard não respondeu como esperado');
  if (cloud && report.vmPermissions === 'missing') reasons.push('a sessão não aplicou as permissões da VM');
  if (cloud && report.vmPermissions === 'conflict') reasons.push('há uma recusa geral de git push que impede o envio com aprovação');
  if (cloud && report.audit === 'inactive') reasons.push('a auditoria não grava: falta o hook, ou `.local/audit.jsonl` não é um ficheiro gravável e ignorado pelo Git');
  if (Number(report.runtime.manifest?.split('.')[0]) < 2 || report.runtime.manifest !== report.runtime.lock) reasons.push('manifesto e lock do runtime divergem');
  return { ...report, state: reasons.length ? 'pending' : 'ready', reasons };
}

export function canary() {
  if (!remote()) return { ok: true, message: 'Fora da Cloud: o canário só se aplica numa sessão Cloud.' };
  return { ok: false, message: 'O GUARD NÃO ESTÁ ATIVO: o cliente não carregou os hooks (Projects, várias pastas ou versão sem suporte). Não escrevas neste ambiente.' };
}

const PROFILES = ['auto', 'runtime', 'frontend', 'backend'];

/** Instala pelos lockfiles e requisitos versionados, fora do que o scanner publica. Repetir sem mudanças não instala. */
export function bootstrap(project, { profile = 'auto', apply = false, home = os.homedir(), runtimeDir = '.chuck' } = {}) {
  if (!PROFILES.includes(profile)) throw new Error(`--profile: ${PROFILES.join(', ')}.`);
  const root = path.resolve(project);
  const key = crypto.createHash('sha256').update(root).digest('hex').slice(0, 12);
  const venv = path.join(home, '.chuck', 'venvs', key);
  const markerFile = path.join(home, '.chuck', 'bootstrap', `${key}.json`);
  const marker = readJson(markerFile) || {};
  const tools = { node: process.version, python: python() };
  const steps = [];
  const listed = git(root, 'ls-files', '-z', '--', 'package-lock.json', '*/package-lock.json', 'requirements*.txt', '*/requirements*.txt').stdout
    .split('\0').filter(name => name && !name.startsWith(`${runtimeDir}/`));
  const digest = (files, extra) => crypto.createHash('sha256')
    .update(JSON.stringify([extra, files.map(name => [name, fs.readFileSync(path.join(root, name), 'utf8').replace(/\r\n/g, '\n')])])).digest('hex');

  if (profile === 'auto' || profile === 'frontend') {
    for (const lock of listed.filter(name => name.endsWith('package-lock.json'))) {
      const directory = path.posix.dirname(lock);
      steps.push({ id: `npm:${directory}`, hash: digest([lock], [tools.node]), installed: exists(path.join(root, directory, 'node_modules')),
        // Sem scripts de instalação de terceiros; um pacote que os exija instala-se à mão, depois de revisto.
        commands: [['npm', ['ci', '--prefix', directory, '--ignore-scripts', '--no-audit', '--no-fund']]] });
    }
  }
  const interpreter = directory => path.join(directory, process.platform === 'win32' ? 'Scripts/python.exe' : 'bin/python');
  // O LangGraph do runtime: o `graph setup` existente, com as versões fixadas.
  const graph = `${runtimeDir}/tools/graph/requirements.txt`;
  if ((profile === 'auto' || profile === 'runtime') && exists(path.join(root, graph))) {
    steps.push({ id: 'graph', hash: digest([graph], [tools.python]),
      installed: exists(interpreter(process.env.CHUCK_GRAPH_VENV || path.join(home, '.chuck', 'graph-venv'))),
      commands: [[process.execPath, [path.join(root, runtimeDir, 'tools', 'chuck-toolkit.mjs'), 'graph', '--project', root, 'setup']]] });
  }
  const requirements = listed.filter(name => /requirements[^/]*\.txt$/.test(name));
  if ((profile === 'auto' || profile === 'backend') && requirements.length) {
    const executable = interpreter(venv);
    steps.push({ id: 'python', hash: digest(requirements, [tools.python]), installed: exists(executable),
      commands: [[process.platform === 'win32' ? 'python' : 'python3', ['-m', 'venv', venv]],
        ...requirements.map(name => [executable, ['-m', 'pip', 'install', '--quiet', '-r', path.join(root, name)]])] });
  }

  const results = [];
  for (const step of steps) {
    const current = marker[step.id] === step.hash && step.installed;
    if (current) { results.push({ id: step.id, result: 'current' }); continue; }
    if (!apply) { results.push({ id: step.id, result: 'planned', commands: step.commands.map(([command, args]) => [command, ...args].join(' ')) }); continue; }
    delete marker[step.id];
    let failure = null;
    for (const [command, args] of step.commands) {
      const result = spawnSync(command, args, { cwd: root, encoding: 'utf8', timeout: 600000, shell: process.platform === 'win32' && command === 'npm', maxBuffer: 8 * 1024 * 1024 });
      if (result.status !== 0) { failure = `${command} ${args[0]} terminou com ${result.status ?? result.error?.code}: ${String(result.stderr || result.stdout || '').trim().slice(-400)}`; break; }
    }
    if (!failure) marker[step.id] = step.hash;
    results.push({ id: step.id, result: failure ? 'failed' : 'installed', ...(failure && { failure }) });
  }
  if (apply) {
    fs.mkdirSync(path.dirname(markerFile), { recursive: true });
    fs.writeFileSync(markerFile, jsonText(marker));
  }
  return { profile, applied: apply, tools, ...(requirements.length && { venv }), steps: results,
    notCovered: 'Docker, MySQL, PHP adicional e browsers verificam-se no PC ou no ambiente autorizado.' };
}

export function cloudCommand(project, args, runtimeDir) {
  const action = args._?.[0] || 'doctor';
  const print = value => console.log(JSON.stringify(value, null, 2));
  if (action === 'enable') return print(enable(project, runtimeDir, Boolean(args.apply)));
  if (action === 'session') { const output = session(project, runtimeDir); if (output) console.log(JSON.stringify(output)); return; }
  if (action === 'doctor') { const report = doctor(project, runtimeDir); print(report); if (report.state !== 'ready') process.exitCode = 2; return; }
  if (action === 'canary') { const result = canary(); console.log(result.message); if (!result.ok) process.exitCode = 2; return; }
  if (action === 'bootstrap') {
    const report = bootstrap(project, { profile: args.profile || 'auto', apply: Boolean(args.apply), runtimeDir });
    print(report);
    if (report.steps.some(step => step.result === 'failed')) process.exitCode = 1;
    return;
  }
  throw new Error('Usa cloud enable|doctor|canary|bootstrap.');
}
