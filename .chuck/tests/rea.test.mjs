import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { routeRea } from '../tools/lib/rea.mjs';

const root = process.cwd();
const command = path.join(root, '.chuck/tools/chuck-toolkit.mjs');
const run = (...args) => spawnSync(process.execPath, [command, ...args, '--project', root], {cwd:root, encoding:'utf8'});

test('REA usa um alvo funcional identificável sem executar ferramentas externas', () => {
  const result = routeRea({request:'Faz um website semelhante a https://example.com com os mesmos filtros e pesquisa'});
  assert.equal(result.decision,'rea-candidate');
  assert.equal(result.reaRecommended,true);
  assert.equal(result.execution,'not-executed');
  assert.match(result.next,/recipe REA/);
});

test('REA usa referência de app identificada e pede investigação apenas por comportamento', () => {
  const result = routeRea({request:'Recriar o fluxo de login desta app',reference:'ExampleApp'});
  assert.equal(result.decision,'rea-candidate');
});

test('Screenshot e imitação visual seguem image-to-code, não REA', () => {
  const a = routeRea({request:'Replica o design da página de https://example.com, sem funcionalidades'});
  const b = routeRea({request:'Replica este screenshot',reference:'./referencia.png'});
  assert.equal(a.decision,'visual-reference');
  assert.equal(b.decision,'visual-reference');
  assert.equal(b.reaRecommended,false);
});

test('Nova app sem referência não ativa REA', () => {
  for (const prompt of ['Cria uma app de gestão de tarefas','Constrói um website moderno com login','Cria um site semelhante a uma aplicação de reservas','Cria um dashboard com métricas']) {
    assert.equal(routeRea({request:prompt}).decision,'standard-build',prompt);
  }
});

test('Referência nomeada como produto recomenda REA em pedidos de comportamento', () => {
  for (const prompt of ['Cria um site igual ao Spotify com pesquisa offline', 'Quero clonar a experiência do Notion com filtros','Faz uma app tipo Trello com a mesma interação de cartões', 'Quero um site semelhante ao Notion com os mesmos filtros', 'Quero um site à semelhança do Google Maps com o mesmo comportamento']) {
    assert.equal(routeRea({request:prompt}).decision,'rea-candidate',prompt);
  }
});

test('Investigação sem alvo requer referência, em vez de presumir análise', () => {
  const result = routeRea({request:'Quero usar engenharia inversa para analisar como funciona este programa'});
  assert.equal(result.decision,'reference-required');
  assert.equal(result.requiresReference,true);
});

test('Entradas excessivas e pedido vazio são recusados', () => {
  assert.throws(()=>routeRea({}),/Indica/);
  assert.throws(()=>routeRea({request:'x'.repeat(9000)}),/extenso/);
});

test('CLI local devolve JSON estável e não executa REA', () => {
  const result=run('rea','route','--request','Replica o comportamento de https://example.com');
  assert.equal(result.status,0,result.stderr);
  const answer=JSON.parse(result.stdout);
  assert.equal(answer.decision,'rea-candidate');
  assert.equal(answer.execution,'not-executed');
});

test('Doctor nunca interpreta ausência de CLI como ausência definitiva de MCP', () => {
  const result=run('rea','doctor');
  assert.equal(result.status,0,result.stderr);
  const answer=JSON.parse(result.stdout);
  assert.equal(typeof answer.availableCli,'boolean');
  assert.equal(answer.mcpRegistration,'not-verified');
  assert.equal(answer.functionalExecution,'not-tested');
});

test('Registry contém REA opt-in e docs/manifest estão coerentes', () => {
  const registry=JSON.parse(fs.readFileSync('.chuck/integrations/registry.json','utf8'));
  const item=registry.integrations.find(x=>x.id==='rea-reverse-engineer-anything');
  assert.ok(item);
  assert.equal(item.autoInstall,false);
  assert.equal(item.source,'https://github.com/morluto/rea');
  assert.deepEqual(registry.profiles['reverse-engineering'],[item.id]);
  const manifest=JSON.parse(fs.readFileSync('.chuck/manifest.json','utf8'));
  assert.equal(manifest.version,JSON.parse(fs.readFileSync('.chuck/package.json','utf8')).version);
  assert.equal(manifest.reverseEngineering.autoInstall,false);
  assert.ok(fs.existsSync('.chuck/integrations/recipes/rea-reverse-engineer-anything.md'));
  assert.match(fs.readFileSync('.chuck/INDEX.md','utf8'),/rea route/);
});

test('Plano de integração não instala software ou altera a configuração', () => {
  const result=run('integrations','plan','--name','rea-reverse-engineer-anything');
  assert.equal(result.status,0,result.stderr);
  assert.match(result.stdout,/npx rea-agents setup/);
  assert.match(result.stdout,/Nenhuma integração externa é instalada automaticamente/);
});
