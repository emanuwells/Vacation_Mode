import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { MAX_OBJECTIVE_BYTES, normalizeRoute, redactSecrets, hasSecret, checkObjective } from '../tools/lib/inputs.mjs';
import { selectProfile } from '../tools/lib/collab.mjs';

// Os testes nunca escrevem na memória partilhada do utilizador.
process.env.CHUCK_MEMORY_DIR = fs.mkdtempSync(path.join(os.tmpdir(), 'wells-memory-suite-'));
process.on('exit', () => fs.rmSync(process.env.CHUCK_MEMORY_DIR, { recursive: true, force: true }));

const toolkit = fileURLToPath(new URL('../../', import.meta.url));
// Fictícios, montados em execução para não parecerem segredos ao scanner.
const FAKE = 'Ficticio' + '-9f3Kq7';
const ALPHA = 'Ficticio' + 'SemDigitos';
const SECRETS = [`password=${FAKE}`, `CHUCK_PIPELINES_API_TOKEN: ${FAKE}`, `Authorization: Bearer ${'abc123'.repeat(4)}`,
  `mysql://leitor:${FAKE}@db.local/x`, 'gh' + 'p_' + 'a1'.repeat(18), `"api_key": "${FAKE}"`,
  `password=${ALPHA}`, `Authorization: Bearer ${ALPHA}`, `usar bearer ${ALPHA}`, `password: ${ALPHA}`, `token=${ALPHA} e seguir`,
  `password: ${ALPHA} usada no servidor`, `{"password": "${'abc' + 'defg'}"}`, `password="%${ALPHA}"`,
  'password=' + 'Zq7', `mysql --password ${ALPHA}`, `password:\n  ${ALPHA}`];
const HARMLESS = ['token: string', 'password=$DB_PASSWORD', 'o segredo fica em secrets/overseer.local.json',
  'authorization obrigatória', 'max_tokens: 4000',
  'secret=process.env.CHAVE', 'password=%DB_PASSWORD%', 'CHUCK_DSN_FILE=/etc/chuck/x.dsn', 'usar --password $DB_PASSWORD', 'token:\n- rodar todos os meses', '--password-stdin no docker login', 'autenticação basic authentication', 'mysql://leitor:<password>@db/x', 'token=[omitido]'];

function project(t) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'chuck-inputs-'));
  t.after(() => fs.rmSync(root, { recursive: true, force: true }));
  for (const part of ['core', 'tools', 'adapters', 'manifest.json']) fs.cpSync(path.join(toolkit, '.chuck', part), path.join(root, '.chuck', part), { recursive: true });
  fs.writeFileSync(path.join(root, 'app.txt'), 'base\n');
  for (const args of [['init', '-q'], ['add', '-A'], ['-c', 'user.name=t', '-c', 'user.email=t@example.invalid', 'commit', '-qm', 'base']]) {
    assert.equal(spawnSync('git', args, { cwd: root }).status, 0);
  }
  return root;
}
const collab = (root, args, env = {}) => spawnSync(process.execPath, ['.chuck/tools/chuck-toolkit.mjs', 'collab', ...args, '--project', '.'],
  { cwd: root, encoding: 'utf8', env: { ...process.env, ...env } });
const written = directory => fs.readdirSync(directory, { recursive: true, withFileTypes: true }).filter(entry => entry.isFile())
  .map(entry => fs.readFileSync(path.join(entry.parentPath, entry.name), 'latin1')).join('\n');

test('HIGH e CRITICAL pesam como as formas canónicas; valores desconhecidos são recusados', () => {
  for (const risk of ['HIGH', ' Critical ', 'high']) assert.equal(selectProfile({ risk, complexity: 'simple' }), 'critical', risk);
  assert.equal(selectProfile({ environment: 'Prod' }), 'critical');
  assert.equal(selectProfile({ environment: 'Produção' }), 'critical');
  assert.deepEqual(normalizeRoute({ risk: 'LOW', complexity: 'Medium', intent: ' Feature', environment: 'DEV' }),
    { risk: 'low', complexity: 'medium', intent: 'feature', environment: 'development' });
  for (const route of [{ risk: 'alto' }, { complexity: 'enorme' }, { intent: 'qualquer' }, { environment: 'prd-1' }, { risk: true }, { risk: '' }]) {
    assert.throws(() => selectProfile(route), /usa /, JSON.stringify(route));
  }
});

test('deteta segredos sem recusar texto técnico normal', () => {
  for (const text of SECRETS) {
    assert.ok(hasSecret(text), text);
    assert.ok(![FAKE, ALPHA, 'abc' + 'defg', 'Zq7'].some(value => redactSecrets(text).includes(value)), text);
  }
  for (const text of HARMLESS) assert.ok(!hasSecret(text), text);
  assert.throws(() => checkObjective('x'.repeat(MAX_OBJECTIVE_BYTES + 1)), /excede/);
  assert.throws(() => checkObjective('texto \ud800 cortado'), /Unicode/);
});

test('um objetivo longo com Unicode chega inteiro ao planeador Codex e ao implementador Claude', t => {
  const root = project(t);
  const objective = `  \n Requisitos «fecho»:\n${'— manter ã, ç, 漢字 e 🚀 em cada linha\n'.repeat(300)}REQUISITO-FINAL-Ω🚀 \n\n`;
  const source = path.join(root, '..', `${path.basename(root)}-objective.txt`);
  const seen = `${source}.stdin`;
  const fake = `${source}.mjs`;
  t.after(() => { for (const file of [source, seen, `${seen}.plan`, fake]) fs.rmSync(file, { force: true }); });
  fs.writeFileSync(source, objective);
  fs.writeFileSync(fake, `import fs from 'node:fs';
if (process.argv.includes('--version')) { console.log('fake'); process.exit(0); }
const a = process.argv.slice(2);
if (a.includes('--help')) { console.log('--sandbox --output-schema --ephemeral'); process.exit(0); }
if (a[0] === 'exec') {
  fs.writeFileSync(${JSON.stringify(`${seen}.plan`)}, fs.readFileSync(0));
  fs.writeFileSync(a[a.indexOf('--output-last-message') + 1], JSON.stringify({ plan: 'usar password=${FAKE}', criteria: ['um'] }));
} else {
  fs.writeFileSync(${JSON.stringify(seen)}, fs.readFileSync(0));
  fs.writeFileSync('app.txt', 'done\\n');
  console.log(JSON.stringify({structured_output:{note:'feito password=${FAKE}'}}));
}`);
  let result = collab(root, ['start', '--id', 'LONG', '--objective-file', source, '--profile', 'collaborative',
    '--reference', '[Skills a ler: bugfix-diagnostics]']);
  assert.equal(result.status, 0, result.stderr);
  const file = path.join(root, '.chuck/state/collab/LONG.json');
  assert.equal(JSON.parse(fs.readFileSync(file, 'utf8')).objective, objective);
  assert.match(JSON.parse(result.stdout).next.prompt, /só o início/);
  result = collab(root, ['run', '--id', 'LONG', '--execute'], { CHUCK_CODEX_BIN: fake });
  assert.equal(result.status, 0, result.stderr);
  const delimited = text => text.slice(text.indexOf('<objetivo>\n') + 11, text.lastIndexOf('\n</objetivo>'));
  assert.equal(delimited(fs.readFileSync(`${seen}.plan`, 'utf8')), objective, 'o planeador não recebeu o objetivo tal como é');
  result = collab(root, ['run', '--id', 'LONG', '--execute'], { CHUCK_CLAUDE_BIN: fake });
  assert.equal(result.status, 0, result.stderr);
  assert.equal(delimited(fs.readFileSync(seen, 'utf8')), objective, 'o implementador não recebeu o objetivo tal como é');
  assert.match(fs.readFileSync(seen, 'utf8'), /<referencia[^>]*>\n\[Skills a ler/);
  assert.ok(!written(path.join(root, '.chuck/state')).includes(FAKE), 'o segredo ficou persistido');
});

test('uma opção vazia é recusada pela linha de comandos do grafo e do collab', t => {
  const root = project(t);
  for (const option of ['--risk=', '--complexity=', '--intent=', '--target-environment=']) {
    const result = spawnSync(process.platform === 'win32' ? 'python' : 'python3', ['.chuck/tools/graph/cli.py', '--project', '.',
      'run', '--id', 'V1', '--objective', 'x', option], { cwd: root, encoding: 'utf8' });
    assert.match(`${result.stdout}${result.stderr}`, /usa |degradado/, option);
  }
  assert.throws(() => selectProfile({ risk: '' }), /usa /);
});

test('a forma --opção=valor conta: nunca baixa o perfil nem aceita um valor inválido', t => {
  const root = project(t);
  for (const option of ['--risk=HIGH', '--environment=production', '--intent=deploy']) {
    assert.equal(JSON.parse(collab(root, ['route', option]).stdout).profile, 'critical', option);
  }
  assert.equal(JSON.parse(collab(root, ['route', '--complexity=complex']).stdout).profile, 'collaborative');
  for (const name of ['risk', 'complexity', 'intent', 'environment']) {
    for (const option of [`--${name}=`, `--${name}=invalido`]) {
      for (const action of [['route'], ['start', '--id', 'O1', '--objective', 'x']]) {
        const result = collab(root, [...action, option]);
        assert.equal(result.status, 1, `${action[0]} ${option}`);
        assert.match(result.stderr, /usa /);
      }
    }
  }
});

test('--execute=false nunca chama um agente e outro valor é recusado', t => {
  const root = project(t);
  collab(root, ['start', '--id', 'B1', '--objective', 'x', '--profile', 'collaborative']);
  const result = collab(root, ['run', '--id', 'B1', '--execute=false', '--all=false']);
  assert.equal(JSON.parse(result.stdout).executes, false, result.stderr);
  assert.match(collab(root, ['run', '--id', 'B1', '--execute=no']).stderr, /true ou false/);
});

test('uma resposta de agente que não é JSON nunca sai na mensagem de erro', t => {
  const root = project(t);
  const fake = path.join(root, '..', `${path.basename(root)}-broken.mjs`);
  t.after(() => fs.rmSync(fake, { force: true }));
  fs.writeFileSync(fake, `const a = process.argv.slice(2);
if (a[0] === '--version') { console.log('fake'); process.exit(0); }
if (a.includes('--help')) { console.log('--sandbox --output-schema --ephemeral'); process.exit(0); }
if (a[0] === 'exec') (await import('node:fs')).writeFileSync(a[a.indexOf('--output-last-message') + 1], '${FAKE} isto não é JSON');
else console.log('${FAKE} isto não é JSON');`);
  collab(root, ['start', '--id', 'J1', '--objective', 'x', '--profile', 'collaborative']);
  for (const [step, env] of [['planner', { CHUCK_CODEX_BIN: fake }], ['implementer', { CHUCK_CLAUDE_BIN: fake }]]) {
    if (step === 'implementer') collab(root, ['record', '--id', 'J1', '--step', 'plan', '--plan', 'p']);
    const result = collab(root, ['run', '--id', 'J1', '--execute'], env);
    assert.equal(result.status, 1, step);
    assert.match(result.stderr, /não devolveu JSON válido/, step);
    assert.ok(!`${result.stdout}${result.stderr}${written(path.join(root, '.chuck/state'))}`.includes(FAKE.slice(0, 8)), step);
  }
});

test('um segredo no objetivo, contrato ou teste é recusado antes de gravar e não é repetido', t => {
  const root = project(t);
  for (const extra of [['--objective', `ligar com password=${FAKE}`], ['--objective', 'x', '--contract', `token=${FAKE}`],
    ['--objective', 'x', '--test', `unit=curl -H "token: ${FAKE}" x`]]) {
    const result = collab(root, ['start', '--id', 'S1', '--profile', 'collaborative', ...extra]);
    assert.equal(result.status, 1);
    assert.match(result.stderr, /segredo/);
    assert.ok(!`${result.stdout}${result.stderr}`.includes(FAKE));
  }
  assert.ok(!fs.existsSync(path.join(root, '.chuck/state/collab/S1.json')));
});

test('a saída de um teste falhado grava-se sem o segredo', t => {
  const root = project(t);
  collab(root, ['start', '--id', 'T1', '--objective', 'x', '--profile', 'collaborative']);
  collab(root, ['record', '--id', 'T1', '--step', 'plan', '--plan', 'p']);
  fs.writeFileSync(path.join(root, 'app.txt'), 'novo\n');
  collab(root, ['record', '--id', 'T1', '--step', 'implement']);
  // O segredo fica na fronteira dos 600 caracteres guardados: ocultar tem de vir antes de cortar.
  const result = collab(root, ['record', '--id', 'T1', '--step', 'test', '--suite', 'unit', '--result', 'fail',
    '--note', `password=${FAKE} ${'y'.repeat(592)}`]);
  assert.equal(result.status, 0, result.stderr);
  assert.ok(!written(path.join(root, '.chuck/state')).includes(FAKE.slice(-6)));
});
