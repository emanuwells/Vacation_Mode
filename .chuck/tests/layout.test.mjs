import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import test from 'node:test';

const tool = fileURLToPath(new URL('../tools/chuck-layout.mjs', import.meta.url));
const run = (...args) => spawnSync(process.execPath, [tool, 'migrate', ...args], { encoding: 'utf8' });
function fixture(t, legacy) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'chuck-layout-test-'));
  t.after(() => fs.rmSync(root, { recursive: true, force: true }));
  fs.mkdirSync(path.join(root, legacy, 'state'), { recursive: true });
  fs.writeFileSync(path.join(root, legacy, 'state', 'TODO.md'), 'estado original\n');
  fs.writeFileSync(path.join(root, legacy, 'toolkit-lock.json'), JSON.stringify({files:{}}));
  return root;
}
for (const legacy of ['.agents', '.wells']) test(`migra ${legacy}, preserva e repete`, t => {
  const root = fixture(t, legacy);
  assert.equal(run(root).status, 0);
  assert.equal(fs.existsSync(path.join(root, '.chuck')), false);
  const applied = run(root, '--apply');
  assert.equal(applied.status, 0, applied.stderr);
  assert.equal(fs.readFileSync(path.join(root, '.chuck', 'state', 'TODO.md'), 'utf8'), 'estado original\n');
  assert.equal(fs.existsSync(path.join(root, legacy)), false);
  // O contrato distribuído é o genérico, sem regras próprias do Chuck.
  assert.doesNotMatch(fs.readFileSync(path.join(root, '.chuck', 'AGENTS.md'), 'utf8'), /painel|docs\/OPERACOES/);
  const backup = fs.readdirSync(path.join(root, 'workspaces'))[0];
  assert.equal(fs.readFileSync(path.join(root, 'workspaces', backup, 'legacy', 'state', 'TODO.md'), 'utf8'), 'estado original\n');
  if (process.platform === 'win32') {
    for (const relative of ['state', 'state/TODO.md']) {
      const acl = spawnSync('pwsh.exe', ['-NoProfile', '-NonInteractive', '-Command',
        'if ((Get-Acl -LiteralPath $env:CHUCK_ACL_TEST_OLD).Sddl -ne (Get-Acl -LiteralPath $env:CHUCK_ACL_TEST_NEW).Sddl) { exit 1 }'],
      {encoding:'utf8', env: {...process.env,
        CHUCK_ACL_TEST_OLD: path.join(root, 'workspaces', backup, 'legacy', relative),
        CHUCK_ACL_TEST_NEW: path.join(root, '.chuck', relative)}});
      assert.equal(acl.status, 0, acl.stderr);
    }
  }
  assert.equal(run(root, '--apply').status, 0);
});
test('atualiza extensions distribuídas e preserva as personalizadas', t => {
  const root = fixture(t, '.agents');
  const hook = 'extensions/hooks/safe-output-hygiene/handler.mjs';
  const own = 'extensions/hooks/proprio/handler.mjs';
  const files = { [hook]: "const tool = '.agents/tools/x.mjs';\n", 'knowledge/README.md': 'node .agents/tools/x.mjs\n', [own]: '// meu\n' };
  const lock = {};
  for (const [name, text] of Object.entries(files)) {
    fs.mkdirSync(path.dirname(path.join(root, '.agents', name)), { recursive: true });
    fs.writeFileSync(path.join(root, '.agents', name), text);
    if (name !== own) lock[`.agents/${name}`] = createHash('sha256').update(text).digest('hex');
  }
  fs.writeFileSync(path.join(root, '.agents', 'toolkit-lock.json'), JSON.stringify({ files: lock }));
  const result = run(root, '--apply');
  assert.equal(result.status, 0, result.stderr);
  for (const name of [hook, 'knowledge/README.md']) assert.doesNotMatch(fs.readFileSync(path.join(root, '.chuck', name), 'utf8'), /\.agents\//);
  assert.equal(fs.readFileSync(path.join(root, '.chuck', own), 'utf8'), '// meu\n');
});
test('deteta conflito de estado sem modificar a origem nem o destino', t => {
  const root = fixture(t, '.wells');
  fs.mkdirSync(path.join(root, '.chuck', 'state'), {recursive:true});
  fs.writeFileSync(path.join(root, '.chuck', 'state', 'TODO.md'), 'outro estado\n');
  const result = run(root, '--apply');
  assert.notEqual(result.status, 0);
  assert.match(result.stderr, /Conflitos/);
  assert.equal(fs.readFileSync(path.join(root, '.wells', 'state', 'TODO.md'), 'utf8'), 'estado original\n');
  assert.equal(fs.readFileSync(path.join(root, '.chuck', 'state', 'TODO.md'), 'utf8'), 'outro estado\n');
});
test('recusa substituir contrato Chuck existente com conteúdo divergente', t => {
  const root = fixture(t, '.wells');
  fs.mkdirSync(path.join(root, '.chuck'));
  fs.writeFileSync(path.join(root, '.chuck', 'AGENTS.md'), 'contrato local\n');
  const result = run(root, '--apply');
  assert.notEqual(result.status, 0);
  assert.match(result.stderr, /\.chuck\/AGENTS\.md/);
  assert.equal(fs.readFileSync(path.join(root, '.chuck', 'AGENTS.md'), 'utf8'), 'contrato local\n');
  assert.ok(fs.existsSync(path.join(root, '.wells', 'state', 'TODO.md')));
});
test('migra referências de documentação e workflow com backup dos originais', t => {
  const root = fixture(t, '.agents');
  const readme = path.join(root,'README.md');
  const workflow = path.join(root,'.github/workflows/test.yml');
  fs.mkdirSync(path.dirname(workflow),{recursive:true});
  fs.mkdirSync(path.join(root,'docs/history'),{recursive:true});
  fs.writeFileSync(path.join(root,'docs/history/old.md'),'histórico: .agents/AGENTS.md\n');
  fs.mkdirSync(path.join(root,'.agents/integrations'),{recursive:true});
  fs.writeFileSync(path.join(root,'.agents/integrations/LOCK.json'),JSON.stringify({generatedFrom:'.agents/integrations/registry.json',integrations:[{id:'wells-knowledge-graph'},{id:'outro',testedVersion:'1'}]}));
  fs.writeFileSync(readme, 'runtime WELLS: `.agents/AGENTS.md`\n');
  fs.writeFileSync(workflow, 'run: node .agents/tools/wells-toolkit.mjs audit --project .\n');
  const preview=run(root); assert.equal(preview.status,0,preview.stderr); assert.match(preview.stdout,/README\.md/);
  assert.match(fs.readFileSync(readme,'utf8'),/\.agents/);
  const result=run(root,'--apply'); assert.equal(result.status,0,result.stderr);
  assert.match(fs.readFileSync(readme,'utf8'),/\.chuck\/AGENTS\.md/);
  assert.match(fs.readFileSync(workflow,'utf8'),/\.chuck\/tools\/chuck-toolkit\.mjs/);
  assert.equal(fs.readFileSync(path.join(root,'docs/history/old.md'),'utf8'),'histórico: .agents/AGENTS.md\n');
  const lock=JSON.parse(fs.readFileSync(path.join(root,'.chuck/integrations/LOCK.json'),'utf8'));
  assert.equal(lock.generatedFrom,'.chuck/integrations/registry.json');
  assert.deepEqual(lock.integrations,[{id:'chuck-knowledge-graph'},{id:'outro',testedVersion:'1'}]);
  const backup=fs.readdirSync(path.join(root,'workspaces'))[0];
  assert.equal(fs.readFileSync(path.join(root,'workspaces',backup,'project-files','README.md'),'utf8'), 'runtime WELLS: `.agents/AGENTS.md`\n');
  assert.match(fs.readFileSync(path.join(root,'workspaces',backup,'project-files','.github/workflows/test.yml'),'utf8'), /\.agents/);
});
test('instalação em projeto novo cria estado genérico e passa auditoria', t => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'chuck-install-test-'));
  t.after(() => fs.rmSync(root, {recursive:true, force:true}));
  const cli = fileURLToPath(new URL('../tools/chuck-toolkit.mjs', import.meta.url));
  const installed = spawnSync(process.execPath, [cli, 'apply', '--project', root, '--apply'], {encoding:'utf8'});
  assert.equal(installed.status, 0, installed.stderr);
  const audit = spawnSync(process.execPath, [path.join(root,'.chuck/tools/chuck-toolkit.mjs'), 'audit', '--project', root], {encoding:'utf8'});
  assert.equal(audit.status, 0, audit.stderr);
  assert.ok(fs.existsSync(path.join(root,'.chuck/state/TODO.md')));
  assert.equal(fs.existsSync(path.join(root,'.agents')), false);
  assert.equal(fs.existsSync(path.join(root,'.wells')), false);
});
test('auditoria tolera apenas a conversão de fins de linha no contrato', t => {
  const parent = fs.mkdtempSync(path.join(os.tmpdir(), 'chuck-eol-test-'));
  t.after(() => fs.rmSync(parent, {recursive:true, force:true}));
  const root = path.join(parent, 'pacote');
  const packed = spawnSync(process.execPath, [tool, 'pack', root, '--apply'], {encoding:'utf8'});
  assert.equal(packed.status, 0, packed.stderr);
  const file = path.join(root,'.chuck/INDEX.md');
  const original = fs.readFileSync(file, 'utf8').replace(/\r\n/g, '\n');
  fs.writeFileSync(file, original.replace(/\n/g, '\r\n'));
  const cli = path.join(root,'.chuck/tools/chuck-toolkit.mjs');
  const audit = () => spawnSync(process.execPath, [cli,'audit','--project',root], {encoding:'utf8'});
  const same = audit(); assert.equal(same.status, 0, same.stderr);
  fs.appendFileSync(file, '\nconteúdo alterado\n');
  const changed = audit(); assert.notEqual(changed.status, 0); assert.match(changed.stderr, /CANÓNICO ALTERADO/);
});
test('distribuição offline usa runtime, configuração Claude gerada e estado genérico', t => {
  const parent = fs.mkdtempSync(path.join(os.tmpdir(), 'chuck-pack-test-'));
  t.after(() => fs.rmSync(parent, { recursive: true, force: true }));
  const destination = path.join(parent, 'distribuicao');
  const result = spawnSync(process.execPath, [tool, 'pack', destination, '--apply'], {encoding:'utf8'});
  assert.equal(result.status, 0, result.stderr);
  assert.deepEqual(fs.readdirSync(destination).sort(), ['.chuck', '.claude', '.codex', '.gitignore', 'AGENTS.md']);
  assert.match(fs.readFileSync(path.join(destination, '.codex/hooks.json'), 'utf8'), /memory-recall\/handler\.mjs.*--client codex/);
  const runtime = path.join(destination, '.chuck');
  assert.equal(fs.existsSync(path.join(runtime, 'adapters/claude/settings.executor.json')), false);
  assert.equal(fs.existsSync(path.join(runtime, 'history')), false);
  assert.ok(JSON.parse(fs.readFileSync(path.join(destination, '.claude/settings.json'), 'utf8')).permissions.deny.includes('Edit(/.chuck/**)'));
  assert.ok(fs.existsSync(path.join(runtime, 'manifest.json')));
  assert.equal(fs.readFileSync(path.join(runtime, 'state', 'TODO.md'), 'utf8'),
    fs.readFileSync(path.join(runtime, 'templates', 'runtime-defaults', 'state', 'TODO.md'), 'utf8'));
});


test('lista de distribuição exclui configurações e extensões privadas', async t => {
  const { distributionFiles } = await import('../tools/lib/distribution.mjs');
  const parent = fs.mkdtempSync(path.join(os.tmpdir(), 'chuck-private-test-'));
  t.after(() => fs.rmSync(parent, { recursive: true, force: true }));
  const files = ['manifest.json', 'templates/.env.example', 'state/HANDOFF.md',
    'adapters/claude/settings.executor.json', 'adapters/claude/settings.local.json',
    'extensions/hooks/private-hook/handler.mjs', 'extensions/hooks/safe-output-hygiene/handler.mjs',
    'integrations/LOCK.json', 'cache/private.json', 'tools/.credentials.json'];
  for (const relative of files) {
    const target = path.join(parent, relative);
    fs.mkdirSync(path.dirname(target), { recursive: true });
    fs.writeFileSync(target, 'fixture');
  }
  assert.deepEqual(distributionFiles(parent).sort(), [
    'extensions/hooks/safe-output-hygiene/handler.mjs', 'manifest.json', 'templates/.env.example'
  ]);
});
