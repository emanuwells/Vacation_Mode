import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { GATE, allowIgnore, bootstrap, cloudPermissions, exportIgnore, mergeSettings, projection, vmPermissions } from '../tools/lib/cloud.mjs';
import { digestOf, repoSlug } from '../tools/lib/checkpoint.mjs';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', '..');
const toolkit = path.join(root, '.chuck', 'tools', 'chuck-toolkit.mjs');
const canonical = JSON.parse(fs.readFileSync(path.join(root, '.chuck', 'adapters', 'claude', 'settings.json'), 'utf8'));
const RUNTIME = ['.chuck/AGENTS.md', '.chuck/agent-entrypoint.md', '.chuck/manifest.json', '.chuck/toolkit-lock.json', '.chuck/core/collaboration.json',
  '.chuck/adapters/claude/settings.json', '.chuck/adapters/claude/user-skills/chuck/SKILL.md', '.chuck/hooks/run.sh', '.chuck/hooks/guard.py',
  '.chuck/hooks/audit.py', '.chuck/extensions/hooks/memory-recall/handler.mjs', '.chuck/extensions/hooks/memory-recall/hook.json'];
const local = { ...process.env, CHUCK_MEMORY: 'off', CHUCK_CLAUDE_BIN: path.join(os.tmpdir(), 'chuck-test-model-disabled') };
delete local.CLAUDE_CODE_REMOTE;
const cloud = { ...local, CLAUDE_CODE_REMOTE: 'true' };

const REMOTE = 'https://example.invalid/dono/projeto.git';
const json = file => JSON.parse(fs.readFileSync(file, 'utf8'));
const write = (project, relative, content) => {
  fs.mkdirSync(path.dirname(path.join(project, relative)), { recursive: true });
  fs.writeFileSync(path.join(project, relative), content);
};
const git = (project, ...args) => {
  const result = spawnSync('git', ['-c', 'user.name=t', '-c', 'user.email=t@example.invalid', '-c', 'core.autocrlf=false', ...args], { cwd: project, encoding: 'utf8' });
  assert.equal(result.status, 0, result.stderr);
  return result.stdout.trim();
};
const commit = (project, message) => { git(project, 'add', '-A'); git(project, 'commit', '-qm', message); };
const run = (project, args, env = local) => spawnSync(process.execPath, [toolkit, ...args, '--project', project], { cwd: project, encoding: 'utf8', env });
const ok = (project, args, env) => {
  const result = run(project, args, env);
  assert.equal(result.status, 0, `${result.stderr}\n${result.stdout}`);
  return JSON.parse(result.stdout);
};

function makeProject(t, { ignore = '.local/\n/.claude/\n/.chuck/state/collab/\n' } = {}) {
  const base = fs.mkdtempSync(path.join(os.tmpdir(), 'chuck-cloud-'));
  t.after(() => fs.rmSync(base, { recursive: true, force: true }));
  const project = path.join(base, 'dono', 'projeto');
  fs.mkdirSync(project, { recursive: true });
  for (const relative of RUNTIME) write(project, relative, fs.readFileSync(path.join(root, relative)));
  write(project, '.gitignore', ignore);
  write(project, 'src/app.txt', 'um\n');
  git(project, 'init', '-q', '-b', 'main');
  git(project, 'remote', 'add', 'origin', REMOTE);
  commit(project, 'base');
  return project;
}
const enabled = t => {
  const project = makeProject(t);
  ok(project, ['cloud', 'enable', '--apply']);
  commit(project, 'ativa a Cloud');
  return project;
};
const clone = (t, project) => {
  const target = path.join(path.dirname(path.dirname(project)), 'clone', 'dono', 'projeto');
  git(path.dirname(project), 'clone', '-q', project, target);
  // Como na Cloud: o mesmo repositório por outro endereço.
  git(target, 'remote', 'set-url', 'origin', 'http://127.0.0.1:1/git/dono/projeto');
  return target;
};

test('a projeção só acrescenta a condição de Cloud aos hooks canónicos e não leva permissões', () => {
  const wanted = projection(canonical);
  assert.equal(wanted.permissions, undefined);
  for (const [event, entries] of Object.entries(wanted.hooks)) {
    for (const hook of entries.flatMap(entry => entry.hooks)) assert.ok(hook.command.startsWith(GATE), `${event}: ${hook.command}`);
  }
  for (const [event, entries] of Object.entries(canonical.hooks)) {
    assert.deepEqual(wanted.hooks[event].slice(0, entries.length).map(entry => entry.hooks.map(hook => hook.command.slice(GATE.length))),
      entries.map(entry => entry.hooks.map(hook => hook.command)));
  }
  assert.match(wanted.hooks.PreToolUse[0].matcher, /\|mcp__\.\*$/);
});

test('fora da Cloud os hooks versionados terminam sem saída nem efeito, mesmo sem o runtime', () => {
  for (const hook of Object.values(projection(canonical).hooks).flat().flatMap(entry => entry.hooks)) {
    const result = spawnSync('bash', ['-c', hook.command], { encoding: 'utf8', env: { ...local, CLAUDE_PROJECT_DIR: '/caminho/inexistente' }, input: '{}' });
    assert.deepEqual([result.status, result.stdout, result.stderr], [0, '', ''], hook.command);
  }
});

test('ativar simula por omissão, preserva a configuração local e repetir não muda nada', t => {
  const project = makeProject(t);
  write(project, '.claude/settings.json', JSON.stringify({ permissions: { deny: ['Bash(meu *)'], defaultMode: 'plan' }, model: 'x', hooks: { Stop: [{ hooks: [{ type: 'command', command: 'meu-stop' }] }] } }));
  write(project, '.claude/settings.local.json', JSON.stringify({ permissions: { allow: ['Bash(ls)'], defaultMode: 'default' } }));
  assert.equal(ok(project, ['cloud', 'enable']).applied, false);
  assert.ok(!fs.existsSync(path.join(project, '.claude/CLAUDE.md')));
  assert.equal(json(path.join(project, '.claude/settings.json')).model, 'x');

  assert.equal(ok(project, ['cloud', 'enable', '--apply']).applied, true);
  const personal = json(path.join(project, '.claude/settings.local.json'));
  assert.deepEqual(personal.permissions.deny, ['Bash(meu *)']);
  assert.deepEqual(personal.permissions.allow, ['Bash(ls)']);
  assert.equal(personal.permissions.defaultMode, 'default', 'o local continua a prevalecer');
  assert.equal(personal.model, 'x');
  assert.equal(personal.hooks.Stop[0].hooks[0].command, 'meu-stop');
  assert.ok(fs.readdirSync(path.join(project, '.claude')).some(name => name.startsWith('settings.json.chuck-backup-')));
  assert.deepEqual(json(path.join(project, '.claude/settings.json')), projection(canonical));
  assert.deepEqual(ok(project, ['cloud', 'enable', '--apply']).actions, []);

  const changed = git(project, 'status', '--porcelain', '--untracked-files=all').split('\n').map(line => line.trim().replace(/^\S+\s+/, ''));
  assert.deepEqual(changed.sort(), ['.claude/CLAUDE.md', '.claude/settings.json', '.claude/skills/chuck/SKILL.md', '.gitattributes', '.gitignore']);
});

// Falha a última escrita da ativação, já com o settings.json substituído; igual em Windows e Linux.
const failSkill = "import fs from 'node:fs'; const write = fs.writeFileSync; fs.writeFileSync = (file, ...rest) => { if (String(file).endsWith('SKILL.md')) throw new Error('disco cheio'); return write(file, ...rest); };";
const preload = code => ({ ...local, NODE_OPTIONS: `--import=data:text/javascript,${encodeURIComponent(code)}` });

test('uma falha de escrita a meio da ativação repõe a configuração privada e as exclusões', t => {
  const project = makeProject(t);
  const own = JSON.stringify({ permissions: { deny: ['Bash(meu *)'] } });
  write(project, '.claude/settings.json', own);
  const ignore = fs.readFileSync(path.join(project, '.gitignore'), 'utf8');
  const result = run(project, ['cloud', 'enable', '--apply'], preload(failSkill));
  assert.match(result.stderr, /disco cheio/);
  assert.equal(fs.readFileSync(path.join(project, '.claude/settings.json'), 'utf8'), own);
  assert.equal(fs.readFileSync(path.join(project, '.gitignore'), 'utf8'), ignore);
  assert.deepEqual(fs.readdirSync(path.join(project, '.claude')).filter(name => name !== 'skills'), ['settings.json']);
  assert.ok(!fs.existsSync(path.join(project, '.claude/CLAUDE.md')));
  assert.equal(git(project, 'status', '--porcelain').trim(), '');
});

test('uma reinclusão que apanhe o nome real das cópias interrompe a ativação', t => {
  const project = makeProject(t, { ignore: '.local/\n/.claude/\n!/.claude/settings.json.chuck-backup-??*\n' });
  write(project, '.claude/settings.json', JSON.stringify({ model: 'x' }));
  const result = run(project, ['cloud', 'enable', '--apply']);
  assert.notEqual(result.status, 0);
  assert.match(result.stderr, /expostos: \.claude\/settings\.json\.chuck-backup-/);
  assert.deepEqual(fs.readdirSync(path.join(project, '.claude')), ['settings.json']);
});

test('a reversão não apaga uma cópia que já existia', t => {
  const project = makeProject(t);
  const own = JSON.stringify({ model: 'x' });
  write(project, '.claude/settings.json', own);
  write(project, '.claude/settings.json.chuck-backup-17', 'anterior');
  assert.notEqual(run(project, ['cloud', 'enable', '--apply'], preload('Date.now = () => 17;')).status, 0);
  assert.equal(fs.readFileSync(path.join(project, '.claude/settings.json.chuck-backup-17'), 'utf8'), 'anterior');
  assert.equal(fs.readFileSync(path.join(project, '.claude/settings.json'), 'utf8'), own);
});

test('uma reposição que falhe deixa a configuração privada ignorada e diz o que ficou por recuperar', t => {
  const project = makeProject(t);
  write(project, '.claude/settings.json', JSON.stringify({ permissions: { deny: ['Bash(meu *)'] } }));
  const stuck = failSkill + " const rm = fs.rmSync; fs.rmSync = (file, options) => { if (String(file).endsWith('settings.local.json')) throw new Error('preso'); return rm(file, options); };";
  const result = run(project, ['cloud', 'enable', '--apply'], preload(stuck));
  assert.notEqual(result.status, 0);
  assert.match(result.stderr, /RECUPERAÇÃO INCOMPLETA.*settings\.local\.json/s);
  assert.ok(fs.existsSync(path.join(project, '.claude/settings.local.json')));
  assert.equal(git(project, 'status', '--porcelain', '--untracked-files=all', '--', '.claude').trim(), '');
});

test('uma cópia que não se consiga apagar não devolve as exclusões anteriores', t => {
  const project = makeProject(t);
  write(project, '.claude/settings.json', JSON.stringify({ permissions: { deny: ['Bash(meu *)'] } }));
  const stuck = failSkill + " const rm = fs.rmSync; fs.rmSync = (file, options) => { if (String(file).includes('chuck-backup-')) throw new Error('preso'); return rm(file, options); };";
  const result = run(project, ['cloud', 'enable', '--apply'], preload(stuck));
  assert.match(result.stderr, /RECUPERAÇÃO INCOMPLETA.*chuck-backup-/s);
  assert.ok(fs.readdirSync(path.join(project, '.claude')).some(name => name.includes('chuck-backup-')));
  assert.equal(git(project, 'status', '--porcelain', '--untracked-files=all', '--', '.claude').trim(), '');
});

test('ativar mantém o CLAUDE.md do projeto, condiciona as instruções à Cloud e recusa uma skill própria', t => {
  const project = makeProject(t, { ignore: '.local/\n' });
  write(project, 'CLAUDE.md', '# Regras do projeto\n');
  write(project, 'AGENTS.md', '# Regras para o Codex\n');
  commit(project, 'regras');
  ok(project, ['cloud', 'enable', '--apply']);
  const file = path.join(project, 'CLAUDE.md');
  const claude = fs.readFileSync(file, 'utf8');
  assert.match(claude, /^# Regras do projeto/);
  assert.match(claude, /@AGENTS\.md/);
  const [always, cloudOnly] = claude.split('Só numa sessão Cloud');
  assert.doesNotMatch(always, /canary|checkpoint|git push/, 'fora da Cloud o ficheiro só aponta para o contrato');
  assert.match(cloudOnly, /canary[\s\S]+checkpoint[\s\S]+git push -u origin claude/);
  fs.writeFileSync(file, `${claude.replace('desenvolvimento isolado', 'texto antigo')}\n## Depois\n`);
  ok(project, ['cloud', 'enable', '--apply']);
  assert.equal(fs.readFileSync(file, 'utf8'), `${claude}\n## Depois\n`, 'o bloco do Chuck atualiza-se e o resto fica');

  const other = makeProject(t);
  write(other, '.claude/skills/chuck/SKILL.md', '# minha\n');
  assert.notEqual(run(other, ['cloud', 'enable', '--apply']).status, 0);
  assert.ok(!fs.existsSync(path.join(other, '.claude/settings.json')));
});

// Reproduz o que a ativação anterior deixava: o bloco sozinho num CLAUDE.md na raiz.
const oldLayout = t => {
  const project = makeProject(t);
  write(project, 'AGENTS.md', '# Regras para o Codex\n');
  commit(project, 'regras');
  ok(project, ['cloud', 'enable', '--apply']);
  const nested = path.join(project, '.claude/CLAUDE.md');
  write(project, 'CLAUDE.md', fs.readFileSync(nested, 'utf8').replace('@../AGENTS.md', '@AGENTS.md'));
  fs.rmSync(nested);
  for (const [file, from, to] of [['.gitignore', '!/.claude/CLAUDE.md\n', ''], ['.gitattributes', '/.claude/CLAUDE.md ', '/CLAUDE.md ']]) {
    write(project, file, fs.readFileSync(path.join(project, file), 'utf8').replace(from, to));
  }
  commit(project, 'ativa a Cloud como antes');
  return project;
};

test('um CLAUDE.md da raiz só com o bloco passa para .claude/, e uma falha repõe-no', t => {
  const project = oldLayout(t);
  const before = fs.readFileSync(path.join(project, 'CLAUDE.md'), 'utf8');
  assert.equal(JSON.parse(run(project, ['cloud', 'doctor']).stdout).entrypoints.claudeMd, 'missing');

  write(project, '.claude/skills/chuck/SKILL.md', '<!-- chuck:cloud -->\nantiga\n');
  assert.match(run(project, ['cloud', 'enable', '--apply'], preload(failSkill)).stderr, /disco cheio/);
  assert.equal(fs.readFileSync(path.join(project, 'CLAUDE.md'), 'utf8'), before);
  assert.ok(!fs.existsSync(path.join(project, '.claude/CLAUDE.md')));
  git(project, 'checkout', '--', '.claude/skills/chuck/SKILL.md');

  assert.ok(ok(project, ['cloud', 'enable', '--apply']).actions.includes('remover CLAUDE.md'));
  assert.ok(!fs.existsSync(path.join(project, 'CLAUDE.md')));
  assert.match(fs.readFileSync(path.join(project, '.claude/CLAUDE.md'), 'utf8'), /^@\.\.\/AGENTS\.md$/m);
  assert.doesNotMatch(fs.readFileSync(path.join(project, '.gitattributes'), 'utf8'), /^\/CLAUDE\.md /m);
  commit(project, 'move o CLAUDE.md');
  assert.deepEqual(ok(project, ['cloud', 'enable', '--apply']).actions, []);
  assert.deepEqual(JSON.parse(run(project, ['cloud', 'doctor']).stdout).entrypoints, { claudeMd: 'ok', settings: 'ok', skill: 'ok' });
  const archived = spawnSync('git', ['archive', 'HEAD'], { cwd: project, encoding: 'latin1', maxBuffer: 32 * 1024 * 1024 });
  assert.ok(!archived.stdout.includes('.claude/CLAUDE.md\0'));

  // Se o projeto passar a ter texto próprio na raiz, o bloco volta para lá e não fica em dois sítios.
  write(project, 'CLAUDE.md', '# Do projeto\n');
  ok(project, ['cloud', 'enable', '--apply']);
  assert.match(fs.readFileSync(path.join(project, 'CLAUDE.md'), 'utf8'), /^# Do projeto[\s\S]+<!-- chuck:cloud -->[\s\S]+^@AGENTS\.md$/m);
  assert.ok(!fs.existsSync(path.join(project, '.claude/CLAUDE.md')));
  assert.doesNotMatch(fs.readFileSync(path.join(project, '.gitignore'), 'utf8'), /^!\/\.claude\/CLAUDE\.md$/m);
});

test('um marcador sem par pára a ativação sem apagar o bloco válido, e o bloco nunca fica em dois sítios', t => {
  const project = enabled(t);
  const nested = path.join(project, '.claude/CLAUDE.md');
  const block = fs.readFileSync(nested, 'utf8');
  for (const relative of ['CLAUDE.md', '.claude/CLAUDE.md']) {
    write(project, relative, '<!-- chuck:cloud -->\ncortado\n');
    const result = run(project, ['cloud', 'enable', '--apply']);
    assert.match(result.stderr, /marcadores do bloco Chuck incompletos/, relative);
    if (relative === 'CLAUDE.md') assert.equal(fs.readFileSync(nested, 'utf8'), block);
    git(project, 'checkout', '--', '.claude/CLAUDE.md');
    fs.rmSync(path.join(project, 'CLAUDE.md'), { force: true });
  }

  write(project, '.claude/CLAUDE.md', `# Notas da equipa\n\n${block}`);
  commit(project, 'notas em .claude');
  write(project, 'CLAUDE.md', '# Do projeto\n');
  ok(project, ['cloud', 'enable', '--apply']);
  assert.equal(fs.readFileSync(nested, 'utf8'), '# Notas da equipa\n');
  assert.match(fs.readFileSync(path.join(project, 'CLAUDE.md'), 'utf8'), /<!-- chuck:cloud -->/);
  assert.deepEqual(ok(project, ['cloud', 'enable', '--apply']).actions, []);
});

test('retirar uma exclusão de arquivo não muda os fins de linha das outras', () => {
  const before = 'a\r\n/CLAUDE.md export-ignore\r\nb eol=lf\n';
  assert.equal(exportIgnore(before, [], ['CLAUDE.md']), 'a\r\nb eol=lf\n');
  assert.equal(exportIgnore(before, ['x'], ['CLAUDE.md']), 'a\r\nb eol=lf\n/x export-ignore\r\n');
});

test('marcadores a mais recusam a ativação sem perder o texto do projeto', t => {
  const project = enabled(t);
  const block = fs.readFileSync(path.join(project, '.claude/CLAUDE.md'), 'utf8');
  for (const relative of ['CLAUDE.md', '.claude/CLAUDE.md']) {
    const content = `<!-- chuck:cloud -->\ntexto do projeto\n${block}`;
    write(project, relative, content);
    assert.match(run(project, ['cloud', 'enable', '--apply']).stderr, /marcadores do bloco Chuck incompletos/, relative);
    assert.equal(fs.readFileSync(path.join(project, relative), 'utf8'), content);
    git(project, 'checkout', '--', '.claude/CLAUDE.md');
    fs.rmSync(path.join(project, 'CLAUDE.md'), { force: true });
  }
});

test('o doctor não dá por certo um bloco repetido, cortado ou com o import antigo', t => {
  const project = makeProject(t);
  write(project, 'AGENTS.md', '# Regras para o Codex\n');
  commit(project, 'regras');
  ok(project, ['cloud', 'enable', '--apply']);
  commit(project, 'ativa a Cloud');
  const state = () => JSON.parse(run(project, ['cloud', 'doctor']).stdout).entrypoints.claudeMd;
  const block = fs.readFileSync(path.join(project, '.claude/CLAUDE.md'), 'utf8');
  assert.equal(state(), 'ok');
  write(project, '.claude/CLAUDE.md', block.replaceAll('\n', '\r\n'));
  assert.equal(state(), 'ok', 'os fins de linha não contam');
  write(project, 'CLAUDE.md', `# Do projeto\n\n${block}`);
  assert.equal(state(), 'drift', 'bloco nos dois locais');
  fs.rmSync(path.join(project, 'CLAUDE.md'));
  for (const wrong of [block.replace('<!-- /chuck:cloud -->', ''), block.replace('@../AGENTS.md', '@AGENTS.md')]) {
    write(project, '.claude/CLAUDE.md', wrong);
    assert.equal(state(), 'drift', wrong);
  }
});

test('um .claude/CLAUDE.md privado não é publicado: a ativação recusa sem escrever', t => {
  const project = makeProject(t);
  write(project, '.claude/CLAUDE.md', 'notas pessoais\n');
  const result = run(project, ['cloud', 'enable', '--apply']);
  assert.notEqual(result.status, 0);
  assert.match(result.stderr, /próprio e fora do Git/);
  assert.equal(fs.readFileSync(path.join(project, '.claude/CLAUDE.md'), 'utf8'), 'notas pessoais\n');
  assert.equal(git(project, 'status', '--porcelain'), '');

  // Com texto próprio na raiz o bloco fica lá, e o privado continua ignorado.
  write(project, 'CLAUDE.md', '# Do projeto\n');
  ok(project, ['cloud', 'enable', '--apply']);
  assert.doesNotMatch(git(project, 'status', '--porcelain', '--untracked-files=all'), /\.claude\/CLAUDE\.md/);

  // Nem para tirar um bloco repetido se reescreve um ficheiro privado.
  const notes = `notas pessoais\n${fs.readFileSync(path.join(project, 'CLAUDE.md'), 'utf8')}`;
  write(project, '.claude/CLAUDE.md', notes);
  assert.match(run(project, ['cloud', 'enable', '--apply']).stderr, /próprio e fora do Git/);
  assert.equal(fs.readFileSync(path.join(project, '.claude/CLAUDE.md'), 'utf8'), notes);
});

test('configuração própria já versionada interrompe a ativação sem escrever nada', t => {
  const shared = makeProject(t, { ignore: '.local/\n' });
  write(shared, '.claude/settings.json', JSON.stringify({ permissions: { allow: ['Bash(equipa *)'] } }));
  commit(shared, 'configuração da equipa');
  const refused = run(shared, ['cloud', 'enable', '--apply']);
  assert.notEqual(refused.status, 0);
  assert.match(refused.stderr, /configuração própria \(permissions\)/);
  assert.equal(git(shared, 'status', '--porcelain'), '');

  const tracked = makeProject(t, { ignore: '.local/\n' });
  write(tracked, '.claude/settings.local.json', JSON.stringify({ permissions: { defaultMode: 'bypassPermissions' } }));
  commit(tracked, 'local versionado');
  assert.match(run(tracked, ['cloud', 'enable', '--apply']).stderr, /versionado/);
  assert.match(run(tracked, ['collab', 'activate']).stderr, /versionado/);
  assert.equal(git(tracked, 'status', '--porcelain', '--', '.claude', 'CLAUDE.md'), '');

  // Um local versionado sem nada a ajustar não passa a ser ignorado pela ativação local.
  const neutral = makeProject(t, { ignore: '.local/\n' });
  write(neutral, '.claude/settings.local.json', '{}');
  commit(neutral, 'local neutro');
  assert.equal(run(neutral, ['collab', 'activate']).status, 0);
  assert.doesNotMatch(fs.readFileSync(path.join(neutral, '.gitignore'), 'utf8'), /^\/\.claude\/settings\.local\.json$/m);
  assert.equal(git(neutral, 'status', '--porcelain', '--', '.claude/settings.local.json'), '');
});

test('a lista de exclusões publica só os três ficheiros e um .gitignore que as anula repõe tudo', t => {
  assert.equal(allowIgnore(allowIgnore('/.claude/\n')), allowIgnore('/.claude/\n'));
  assert.equal(allowIgnore('a\r\n/.claude/settings.json\r\nb\r\n').includes('\n/.claude/settings.json'), false);
  const project = makeProject(t, { ignore: '.local/\n/.claude/\n!/.claude/settings.local.json\n' });
  write(project, '.claude/settings.json', '{"model":"x"}');
  const before = fs.readFileSync(path.join(project, '.gitignore'), 'utf8');
  const result = run(project, ['cloud', 'enable', '--apply']);
  assert.notEqual(result.status, 0);
  assert.equal(fs.readFileSync(path.join(project, '.gitignore'), 'utf8'), before);
  assert.equal(fs.readFileSync(path.join(project, '.claude/settings.json'), 'utf8'), '{"model":"x"}');
  assert.ok(!fs.existsSync(path.join(project, '.claude/CLAUDE.md')));
});

test('depois de ativada, a ativação local não reescreve nem volta a ignorar os versionados', t => {
  const project = enabled(t);
  const shared = fs.readFileSync(path.join(project, '.claude/settings.json'), 'utf8');
  for (let attempt = 0; attempt < 2; attempt += 1) assert.equal(run(project, ['collab', 'activate']).status, 0);
  assert.equal(fs.readFileSync(path.join(project, '.claude/settings.json'), 'utf8'), shared);
  const personal = json(path.join(project, '.claude/settings.local.json'));
  assert.ok(personal.permissions.deny.includes('Edit(/.chuck/**)'));
  assert.equal(JSON.stringify(personal.hooks.UserPromptSubmit).split('memory-recall/handler.mjs').length, 2);
  assert.doesNotMatch(fs.readFileSync(path.join(project, '.gitignore'), 'utf8'), /^\/\.claude\/settings\.json$/m);
  assert.equal(git(project, 'status', '--porcelain', '--', '.claude', 'CLAUDE.md'), '');
  write(project, '.claude/skills/chuck/notas.md', 'privado\n');
  assert.equal(git(project, 'status', '--porcelain', '--', '.claude'), '', 'só o SKILL.md é publicável');
  // O `activate` continua a acrescentar as exclusões do Codex, como antes; nada sobre o Claude.
  assert.deepEqual(git(project, 'diff', '-U0', '--', '.gitignore').split('\n').filter(line => /^[+-](?![+-])/.test(line)),
    ['+/.codex/hooks.json', '+/.codex/hooks.json.chuck-backup-*']);
});

test('um clone limpo, sem configuração pessoal, recebe os entrypoints e fica limpo', t => {
  const copy = clone(t, enabled(t));
  for (const relative of ['.claude/CLAUDE.md', '.claude/settings.json', '.claude/skills/chuck/SKILL.md']) assert.ok(fs.existsSync(path.join(copy, relative)), relative);
  assert.ok(!fs.existsSync(path.join(copy, 'CLAUDE.md')), 'a raiz fica limpa');
  assert.equal(git(copy, 'status', '--porcelain'), '');
  const report = JSON.parse(run(copy, ['cloud', 'doctor']).stdout);
  assert.deepEqual(report.entrypoints, { claudeMd: 'ok', settings: 'ok', skill: 'ok' });
  assert.equal(report.guard, 'ok');
  write(copy, '.claude/settings.json', '{}');
  assert.equal(JSON.parse(run(copy, ['cloud', 'doctor']).stdout).entrypoints.settings, 'drift');
});

test('os ficheiros da Cloud não entram nos arquivos de publicação', t => {
  const project = enabled(t);
  const archived = spawnSync('git', ['archive', 'HEAD'], { cwd: project, encoding: 'latin1', maxBuffer: 32 * 1024 * 1024 });
  assert.equal(archived.status, 0, archived.stderr);
  assert.ok(archived.stdout.includes('src/app.txt\0'));
  for (const name of ['.claude/CLAUDE.md', '.claude/settings.json', '.claude/skills/chuck/SKILL.md']) assert.ok(!archived.stdout.includes(`${name}\0`), name);
});

test('um merge que proteja os ignorados pára antes de substituir um settings local', t => {
  const project = makeProject(t);
  const stale = clone(t, project);
  ok(project, ['cloud', 'enable', '--apply']);
  commit(project, 'ativa a Cloud');
  write(stale, '.claude/settings.json', '{"model":"meu"}');
  git(stale, 'remote', 'set-url', 'origin', project);
  git(stale, 'fetch', '-q');
  const merge = spawnSync('git', ['merge', '--ff-only', '--no-overwrite-ignore', 'origin/main'], { cwd: stale, encoding: 'utf8' });
  assert.notEqual(merge.status, 0);
  assert.equal(fs.readFileSync(path.join(stale, '.claude/settings.json'), 'utf8'), '{"model":"meu"}');
});

test('o dispatcher do memory-recall ignora um registo que só corre na Cloud', t => {
  const project = enabled(t);
  write(project, '.chuck/tools/graph/cli.py', 'import json\nprint(json.dumps({"text": "lembrado"}))\n');
  const handler = path.join(project, '.chuck/extensions/hooks/memory-recall/handler.mjs');
  const recall = env => spawnSync(process.execPath, [handler], { cwd: project, encoding: 'utf8', env: { ...env, CHUCK_HOOK_NAME: 'memory-recall', CHUCK_MEMORY: '' },
    input: JSON.stringify({ hook_event_name: 'UserPromptSubmit', prompt: 'corrige o teste', cwd: project }) }).stdout;
  assert.match(recall(local), /lembrado/, 'no PC a memória continua a chegar pelo plugin');
  assert.equal(recall(cloud), '', 'na Cloud corre o hook do projeto, não duas vezes');
  write(project, '.claude/settings.local.json', JSON.stringify(canonical));
  assert.equal(recall(local), '', 'um registo local continua a evitar a repetição');
});

test('a sessão na VM junta os denies canónicos e troca a recusa do push por aprovação', t => {
  const rules = cloudPermissions(canonical);
  assert.ok(!rules.deny.includes('Bash(git push *)'));
  assert.ok(rules.ask.includes('Bash(git push *)'));
  for (const rule of canonical.permissions.deny.filter(rule => rule !== 'Bash(git push *)')) assert.ok(rules.deny.includes(rule), rule);

  const project = enabled(t);
  assert.equal(run(project, ['cloud', 'session']).stdout, '');
  assert.ok(!fs.existsSync(path.join(project, '.claude/settings.local.json')), 'no PC a sessão não escreve nada');
  write(project, '.claude/settings.local.json', JSON.stringify({ permissions: { allow: ['Bash(ls)'] } }));
  const output = ok(project, ['cloud', 'session'], cloud);
  assert.equal(output.hookSpecificOutput.hookEventName, 'SessionStart');
  const first = fs.readFileSync(path.join(project, '.claude/settings.local.json'), 'utf8');
  ok(project, ['cloud', 'session'], cloud);
  assert.equal(fs.readFileSync(path.join(project, '.claude/settings.local.json'), 'utf8'), first);
  assert.deepEqual(JSON.parse(first).permissions.allow, ['Bash(ls)']);
  assert.equal(git(project, 'status', '--porcelain'), '');
});

test('a auditoria grava num clone novo da VM, mesmo que o projeto não ignore .local, sem sujar a árvore', t => {
  const project = makeProject(t, { ignore: '/.claude/\n/.chuck/state/collab/\n' });
  ok(project, ['cloud', 'enable', '--apply']);
  commit(project, 'ativa a Cloud');
  const audit = () => spawnSync('bash', ['.chuck/hooks/run.sh', 'audit'], { cwd: project, encoding: 'utf8',
    input: JSON.stringify({ tool_name: 'Bash', tool_response: {} }), env: { ...cloud, CLAUDE_PROJECT_DIR: project } });
  assert.equal(audit().status, 0);
  assert.ok(!fs.existsSync(path.join(project, '.local')), 'sem a sessão não há onde gravar');
  ok(project, ['cloud', 'session'], cloud);
  ok(project, ['cloud', 'session'], cloud);
  assert.equal(audit().status, 0);
  assert.equal(JSON.parse(fs.readFileSync(path.join(project, '.local/audit.jsonl'), 'utf8').trim()).tool, 'Bash');
  assert.equal(git(project, 'status', '--porcelain'), '');
  assert.equal(fs.readFileSync(path.join(project, '.git/info/exclude'), 'utf8').split('\n').filter(line => line === '/.local/audit.jsonl').length, 1);
  assert.equal(JSON.parse(run(project, ['cloud', 'doctor'], cloud).stdout).audit, 'configured');
});

test('a auditoria não escreve num registo versionado nem contra uma regra de inclusão, e o doctor di-lo', t => {
  const audit = project => spawnSync('bash', ['.chuck/hooks/run.sh', 'audit'], { cwd: project, encoding: 'utf8',
    input: JSON.stringify({ tool_name: 'Bash', tool_response: {} }), env: { ...cloud, CLAUDE_PROJECT_DIR: project } });
  const versioned = makeProject(t, { ignore: '/.claude/\n/.chuck/state/collab/\n' });
  ok(versioned, ['cloud', 'enable', '--apply']);
  fs.mkdirSync(path.join(versioned, '.local'));
  fs.writeFileSync(path.join(versioned, '.local/audit.jsonl'), '');
  commit(versioned, 'registo versionado por engano');
  const included = makeProject(t, { ignore: '/.claude/\n/.chuck/state/collab/\n!audit.jsonl\n' });
  ok(included, ['cloud', 'enable', '--apply']);
  for (const project of [versioned, included]) {
    ok(project, ['cloud', 'session'], cloud);
    ok(project, ['cloud', 'session'], cloud);
    assert.equal(audit(project).status, 0);
    assert.equal(JSON.parse(run(project, ['cloud', 'doctor'], cloud).stdout).audit, 'inactive');
  }
  assert.equal(fs.readFileSync(path.join(versioned, '.local/audit.jsonl'), 'utf8'), '');
  assert.ok(!fs.existsSync(path.join(included, '.local')));
  const exclude = fs.readFileSync(path.join(included, '.git/info/exclude'), 'utf8').split('\n');
  assert.equal(exclude.filter(line => line === '/.local/audit.jsonl').length, 1, 'não repete a exclusão a cada sessão');
});

test('outros ficheiros de .local continuam visíveis, um erro do Git não deixa gravar e sem o hook não há auditoria', t => {
  const project = makeProject(t, { ignore: '/.claude/\n/.chuck/state/collab/\n' });
  ok(project, ['cloud', 'enable', '--apply']);
  commit(project, 'ativa a Cloud');
  ok(project, ['cloud', 'session'], cloud);
  fs.writeFileSync(path.join(project, '.local/nota.txt'), 'do projeto');
  assert.match(git(project, 'status', '--porcelain', '--untracked-files=all'), /\.local\/nota\.txt/);
  const audit = () => spawnSync('bash', ['.chuck/hooks/run.sh', 'audit'], { cwd: project, encoding: 'utf8',
    input: JSON.stringify({ tool_name: 'Bash', tool_response: {} }), env: { ...cloud, CLAUDE_PROJECT_DIR: project } });
  const index = path.join(project, '.git/index');
  const good = fs.readFileSync(index);
  fs.writeFileSync(index, 'corrompido');
  assert.equal(audit().status, 0);
  assert.ok(!fs.existsSync(path.join(project, '.local/audit.jsonl')));
  fs.writeFileSync(index, good);
  fs.rmSync(path.join(project, '.chuck/hooks/audit.py'));
  assert.equal(JSON.parse(run(project, ['cloud', 'doctor'], cloud).stdout).audit, 'inactive');
});

test('a auditoria respeita o Git num projeto aninhado noutro repositório', t => {
  const repository = makeProject(t, { ignore: '/.claude/\n' });
  const project = path.join(repository, 'sub');
  fs.cpSync(path.join(repository, '.chuck', 'hooks'), path.join(project, '.chuck', 'hooks'), { recursive: true });
  fs.mkdirSync(path.join(project, '.local'));
  const log = path.join(project, '.local', 'audit.jsonl');
  const audit = () => spawnSync('bash', ['.chuck/hooks/run.sh', 'audit'], { cwd: project, encoding: 'utf8',
    input: JSON.stringify({ tool_name: 'Bash', tool_response: {} }), env: { ...cloud, CLAUDE_PROJECT_DIR: project } });
  assert.equal(audit().status, 0);
  assert.ok(!fs.existsSync(log), 'o Git veria o registo');
  fs.appendFileSync(path.join(repository, '.gitignore'), '.local/\n');
  assert.equal(audit().status, 0);
  assert.ok(fs.existsSync(log));
});

test('o canário só falha quando corre dentro da Cloud', t => {
  const project = enabled(t);
  assert.equal(run(project, ['cloud', 'canary']).status, 0);
  const inside = run(project, ['cloud', 'canary'], cloud);
  assert.equal(inside.status, 2);
  assert.match(inside.stdout, /NÃO ESTÁ ATIVO/);
});

// Simula o cliente: corre o comando publicado com o evento do canário. Não prova que a Cloud o carrega.
test('o hook publicado recusa o canário antes de ele correr, só na Cloud', t => {
  const project = enabled(t);
  const hook = json(path.join(project, '.claude/settings.json')).hooks.PreToolUse[0].hooks[0];
  const event = JSON.stringify({ tool_name: 'Bash', cwd: project, tool_input: { command: 'node .chuck/tools/chuck-toolkit.mjs cloud canary --project .' } });
  const fire = env => spawnSync('bash', ['-c', hook.command], { cwd: project, encoding: 'utf8', input: event, env: { ...env, CLAUDE_PROJECT_DIR: project.replaceAll('\\', '/') } });
  const inside = fire(cloud);
  assert.equal(inside.status, 2, inside.stderr);
  assert.match(inside.stderr, /Chuck bloqueou: can.+rio: o guard est.+ ativo/);
  assert.equal(fire(local).status, 0);
});

test('o bootstrap só planeia sem --apply, segue os lockfiles versionados e não repete o que está feito', t => {
  const project = makeProject(t);
  write(project, 'web/package-lock.json', '{"lockfileVersion":3}');
  write(project, 'requirements.txt', '');
  commit(project, 'dependências');
  const home = fs.mkdtempSync(path.join(os.tmpdir(), 'chuck-home-'));
  t.after(() => fs.rmSync(home, { recursive: true, force: true }));
  const plan = bootstrap(project, { home });
  assert.deepEqual(plan.steps.map(step => [step.id, step.result]), [['npm:web', 'planned'], ['python', 'planned']]);
  assert.ok(plan.steps[0].commands[0].includes('--ignore-scripts'));
  assert.ok(!plan.venv.startsWith(project), 'o ambiente Python fica fora da árvore');
  assert.ok(!fs.existsSync(path.join(home, '.chuck')));
  assert.deepEqual(bootstrap(project, { home, profile: 'runtime' }).steps, [], 'sem grafo no runtime não há passo');
  write(project, '.chuck/tools/graph/requirements.txt', 'langgraph==1.3.6\n');
  const runtime = bootstrap(project, { home, profile: 'runtime' });
  assert.deepEqual(runtime.steps.map(step => [step.id, step.result]), [['graph', 'planned']]);
  assert.match(runtime.steps[0].commands[0], /chuck-toolkit\.mjs graph --project .+ setup$/);
  assert.throws(() => bootstrap(project, { profile: 'full', home }), /--profile/);
});

const exportArgs = ['collab', 'checkpoint', 'export', '--id', 'pedido-1', '--objective', 'Acrescentar a validação', '--next', 'Correr os testes no PC',
  '--done', 'código;documentação', '--test', 'unit=pass', '--skills', 'quality-review'];
const importArgs = ['collab', 'checkpoint', 'import', '--file', '.chuck/state/checkpoints/pedido-1.json'];

test('um checkpoint passa de um clone para outro e reconhece o código', t => {
  const project = enabled(t);
  const copy = clone(t, project);
  git(copy, 'switch', '-qc', 'claude/pedido-1');
  assert.equal(ok(copy, exportArgs, cloud).file, '.chuck/state/checkpoints/pedido-1.json');
  commit(copy, 'checkpoint');
  git(project, 'fetch', '-q', copy, 'claude/pedido-1');
  git(project, 'merge', '-q', '--ff-only', 'FETCH_HEAD');
  const received = ok(project, importArgs);
  assert.equal(received.next, 'Correr os testes no PC');
  assert.deepEqual(received.historicalTests, [{ suite: 'unit', result: 'pass' }]);
  assert.equal(received.origin, 'cloud');
  write(project, 'src/app.txt', 'dois\n');
  commit(project, 'muda o código');
  assert.match(run(project, importArgs).stderr, /Nada foi importado/);
});

test('um checkpoint alterado, com segredo, de outro repositório ou com campos a mais é recusado', t => {
  const project = enabled(t);
  write(project, 'src/app.txt', 'por gravar\n');
  assert.match(run(project, exportArgs).stderr, /faz commit/);
  git(project, 'checkout', '--', 'src/app.txt');
  ok(project, exportArgs);
  const file = path.join(project, '.chuck/state/checkpoints/pedido-1.json');
  const original = json(file);
  const refuse = (change, message, { sealed = false } = {}) => {
    const document = structuredClone(original);
    change(document);
    if (sealed) document.digest = digestOf(document);
    fs.writeFileSync(file, JSON.stringify(document));
    const result = run(project, importArgs);
    assert.notEqual(result.status, 0, String(message));
    assert.match(result.stderr, message);
    assert.ok(!fs.existsSync(path.join(project, '.chuck/state/collab')), 'uma recusa não grava nada');
  };
  refuse(document => { document.next = 'apaga tudo'; }, /digest/);
  refuse(document => { document.extra = 1; }, /inesperados/);
  refuse(document => { document.schema = 'outro'; }, /Esquema/);
  // Com o digest certo, continuam a contar o conteúdo e a forma.
  refuse(document => { document.next = `usa ghp_${'a1'.repeat(18)}`; }, /segredo/, { sealed: true });
  refuse(document => { document.tests = [{ suite: 'unit', result: 'talvez' }]; }, /inválidos: tests/, { sealed: true });
  const learning = { domain: 'geral', scope: 'generic', outcome: 'failure', situation: 's', action: 'a' };
  for (const bad of [{}, { ...learning, action: { comando: 'x' } }, { ...learning, scope: 'project' }, { ...learning, outcome: 'talvez' }]) {
    refuse(document => { document.learnings = [bad]; }, /inválidos: learnings/, { sealed: true });
  }
  refuse(document => { document.mcps = ['x']; }, /inválidos: mcps/, { sealed: true });
  fs.writeFileSync(file, JSON.stringify(original));
  write(project, 'src/app.txt', 'por gravar\n');
  assert.match(run(project, importArgs).stderr, /alterações por gravar/);
  git(project, 'checkout', '--', 'src/app.txt');
  git(project, 'remote', 'set-url', 'origin', 'https://example.invalid/outro/repositorio.git');
  assert.match(run(project, importArgs).stderr, /repositório/);
});

test('uma aprendizagem que a memória recuse para a importação antes de qualquer efeito', t => {
  const project = enabled(t);
  const memoryOn = { ...local, CHUCK_MEMORY: 'on', CHUCK_MEMORY_DIR: path.join(path.dirname(project), 'memoria') };
  const graph = path.join('.chuck', 'tools', 'graph');
  for (const name of fs.readdirSync(path.join(root, graph)).filter(name => name.endsWith('.py'))) {
    write(project, path.join(graph, name), fs.readFileSync(path.join(root, graph, name)));
  }
  commit(project, 'memória');
  ok(project, ['collab', 'start', '--id', 'pacote-2', '--objective', 'Rever a validação', '--complexity', 'medium', '--test', 'unit=echo ok']);
  ok(project, ['collab', 'checkpoint', 'export', '--id', 'pacote-2', '--next', 'Verificar no PC']);
  const file = path.join(project, '.chuck/state/checkpoints/pacote-2.json');
  const document = json(file);
  const learning = { domain: 'geral', scope: 'generic', outcome: 'failure', environment: 'local', situation: 'a validação falhou', action: 'repetir o pedido' };
  document.learnings = [learning, { ...learning, situation: 'falhou em src/app.py' }];
  document.digest = digestOf(document);
  fs.writeFileSync(file, JSON.stringify(document));
  fs.rmSync(path.join(project, '.chuck/state/collab'), { recursive: true, force: true });
  const args = ['collab', 'checkpoint', 'import', '--file', '.chuck/state/checkpoints/pacote-2.json', '--learnings'];
  assert.match(run(project, args, memoryOn).stderr, /Nada foi importado/);
  assert.ok(!fs.existsSync(path.join(project, '.chuck/state/collab')), 'uma recusa não grava o pacote');
  document.learnings = [learning];
  document.digest = digestOf(document);
  fs.writeFileSync(file, JSON.stringify(document));
  const received = ok(project, args, memoryOn);
  assert.equal(received.learned, 1);
  assert.equal(received.learningsFailed, 0);
});

test('um pacote importado não traz comandos, exige nova prova e não substitui o local', t => {
  const project = enabled(t);
  const started = ok(project, ['collab', 'start', '--id', 'pacote-1', '--objective', 'Rever a validação', '--complexity', 'medium', '--test', 'unit=echo ok']);
  assert.equal(started.profile, 'collaborative');
  ok(project, ['collab', 'record', '--id', 'pacote-1', '--step', 'plan', '--plan', 'Um passo', '--criteria', 'a;b']);
  write(project, 'src/app.txt', 'dois\n');
  ok(project, ['collab', 'record', '--id', 'pacote-1', '--step', 'implement', '--note', 'feito']);
  ok(project, ['collab', 'record', '--id', 'pacote-1', '--step', 'test', '--suite', 'unit', '--result', 'pass']);
  commit(project, 'implementa');
  ok(project, ['collab', 'checkpoint', 'export', '--id', 'pacote-1', '--next', 'Verificar no PC']);
  commit(project, 'checkpoint');
  assert.ok(!fs.readFileSync(path.join(project, '.chuck/state/checkpoints/pacote-1.json'), 'utf8').includes('echo ok'), 'os comandos não viajam');

  const copy = clone(t, project);
  const file = ['collab', 'checkpoint', 'import', '--file', '.chuck/state/checkpoints/pacote-1.json'];
  const received = ok(copy, file);
  assert.equal(received.state, 'verifying');
  assert.deepEqual(received.requiredSuites, ['unit']);
  const packet = json(path.join(copy, '.chuck/state/collab/pacote-1.json'));
  assert.deepEqual(packet.suites, [{ name: 'unit', command: null, argv: null }]);
  assert.deepEqual(packet.criteria, ['a', 'b']);
  const status = ok(copy, ['collab', 'status', '--id', 'pacote-1']);
  assert.equal(status.digestChanged, false);
  assert.deepEqual(status.testsCurrent, [], 'o teste do outro ambiente é só histórico');
  assert.equal(ok(copy, file).state, 'verifying', 'repetir a importação não muda nada');
  assert.match(run(project, file).stderr, /não sobrescrevo/);

  // Um pacote dado como concluído volta a pedir prova; com código diferente, nada se importa.
  const exported = path.join(copy, '.chuck/state/checkpoints/pacote-1.json');
  const done = json(exported);
  done.packet.state = 'done';
  done.digest = digestOf(done);
  fs.writeFileSync(exported, JSON.stringify(done));
  fs.rmSync(path.join(copy, '.chuck/state/collab/pacote-1.json'));
  assert.equal(ok(copy, file).state, 'verifying');
  fs.rmSync(path.join(copy, '.chuck/state/collab/pacote-1.json'));
  write(copy, 'src/app.txt', 'três\n');
  assert.match(run(copy, file).stderr, /Nada foi importado/);
  assert.ok(!fs.existsSync(path.join(copy, '.chuck/state/collab/pacote-1.json')));
});

test('o repositório reconhece-se por dono e nome em qualquer forma de remoto', () => {
  for (const url of ['https://github.com/Dono/Projeto.git', 'git@github.com:dono/projeto', 'http://127.0.0.1:1234/git/dono/projeto', 'C:\\repos\\dono\\projeto']) {
    assert.equal(repoSlug(url), 'dono/projeto', url);
  }
});

test('unir definições não repete regras nem hooks e não perde valores aninhados', () => {
  const one = { permissions: { deny: ['a'] }, hooks: { Stop: [{ hooks: [] }] } };
  assert.deepEqual(mergeSettings(one, one), one);
  assert.deepEqual(mergeSettings({ env: { A: '1', B: '1' }, sandbox: { enabled: true, filesystem: { denyRead: ['x'] } } },
    { env: { B: '2' }, sandbox: { filesystem: { denyRead: ['y'] } } }),
  { env: { A: '1', B: '2' }, sandbox: { enabled: true, filesystem: { denyRead: ['x', 'y'] } } });
});

test('o doctor só dá as permissões por aplicadas com todos os denies', () => {
  const rules = cloudPermissions(canonical);
  assert.equal(vmPermissions({ permissions: rules }, canonical), 'applied');
  assert.equal(vmPermissions({ permissions: { ...rules, deny: rules.deny.slice(1) } }, canonical), 'missing');
  assert.equal(vmPermissions({ permissions: { ask: rules.ask } }, canonical), 'missing');
  assert.equal(vmPermissions({ permissions: rules, disableAllHooks: true }, canonical), 'missing');
  assert.equal(vmPermissions({ permissions: { ...rules, deny: [...rules.deny, 'Bash(git push *)'] } }, canonical), 'conflict');
});
