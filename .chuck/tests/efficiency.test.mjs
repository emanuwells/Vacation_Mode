import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';

const root = process.cwd();
// No Windows, criar links simbólicos exige privilégios; sem eles, os casos de symlink não se aplicam.
const canSymlink = (() => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'wells-sym-'));
  try { fs.symlinkSync(dir, path.join(dir, 'l')); return true; } catch { return false; } finally { fs.rmSync(dir, { recursive: true, force: true }); }
})();
const cmd = path.join(root, '.chuck/tools/chuck-toolkit.mjs');
function project() {
  const p = fs.mkdtempSync(path.join(os.tmpdir(), 'wells-eff-test-'));
  fs.mkdirSync(path.join(p, '.chuck/state'), { recursive: true });
  return p;
}
function run(p, args) {
  const result = spawnSync(process.execPath, [cmd, ...args, '--project', p], { cwd: p, encoding: 'utf8', timeout: 15000 });
  return { ...result, json: (() => { try { return JSON.parse(result.stdout); } catch { return null; } })() };
}
function record(p, task, variant, index, opts={}) {
  return run(p, ['efficiency','record', '--task', task, '--run', `${task}-${variant}-${index}`, '--variant', variant,
    '--input-tokens', `${variant==='direct'?1000:700}`, '--output-tokens','200', '--duration-ms','5000',
    '--success', opts.success === undefined ? 'true' : String(opts.success), ...(opts.quality === undefined ? ['--quality','92'] : opts.quality === null ? [] : ['--quality', String(opts.quality)])]);
}

test('efficiency doctor é local, sem telemetria oculta e ledger só aparece após record', () => {
  const p=project();const result=run(p,['efficiency','doctor']);
  assert.equal(result.status,0,result.stderr);assert.equal(result.json.providerUsageAutomaticallyCollected,false);
  assert.equal(fs.existsSync(path.join(p,'.chuck/state/efficiency/metrics.jsonl')),false);
});

test('record exige contadores, sucesso explícito e não aceita IDs potencialmente privados', () => {
  const p=project();
  assert.notEqual(run(p,['efficiency','record','--task','auth','--variant','chuck','--duration-ms','1','--success','true']).status,0);
  assert.notEqual(run(p,['efficiency','record','--task','my task','--variant','chuck','--input-tokens','1','--output-tokens','1','--duration-ms','1','--success','true']).status,0);
  assert.notEqual(run(p,['efficiency','record','--task','auth','--variant','chuck','--input-tokens','1','--output-tokens','1','--duration-ms','1']).status,0);
  assert.notEqual(run(p,['efficiency','record','--task','auth','--variant','chuck','--input-tokens','-1','--output-tokens','1','--duration-ms','1','--success','true']).status,0);
});

test('record agrega só allowlist, sem conteúdo de usage e recusa duplicados', () => {
  const p=project();
  fs.writeFileSync(path.join(p,'usage.json'),JSON.stringify({usage:{input_tokens:850,output_tokens:120,cache_read_input_tokens:400,cache_creation_input_tokens:80,tool_tokens:21},messages:[{text:'PRIVATE-TRANSCRIPT'}]}));
  const args=['efficiency','record','--task','auth','--run','auth-chuck-1','--variant','chuck','--source','provider','--usage-file','usage.json','--duration-ms','2000','--success','true','--quality','90'];
  const first=run(p,args);assert.equal(first.status,0,first.stderr);
  assert.notEqual(run(p,args).status,0);
  const stored=fs.readFileSync(path.join(p,'.chuck/state/efficiency/metrics.jsonl'),'utf8');
  assert.doesNotMatch(stored,/PRIVATE-TRANSCRIPT/);assert.doesNotMatch(stored,/messages/);
  const item=JSON.parse(stored.trim());assert.equal(item.inputTokens,850);assert.equal(item.cacheReadTokens,400);assert.equal(item.toolTokens,21);
  assert.deepEqual(Object.keys(item).sort(), ['timestamp','task','run','variant','source','inputTokens','outputTokens','cacheReadTokens','cacheWriteTokens','toolTokens','toolCalls','durationMs','success','quality'].sort());
});

test('benchmark não declara poupança sem qualidade e telemetria do fornecedor', () => {
  const p=project();for(let i=0;i<3;i++){assert.equal(record(p,`task${i}`,'chuck',1).status,0);assert.equal(record(p,`task${i}`,'direct',1).status,0);}
  let report=run(p,['efficiency','benchmark']);
  assert.equal(report.status,0);assert.equal(report.json.pairedTasks,3);assert.equal(report.json.measurementCriteriaMet,false);
  assert.ok(report.json.medianTokenReductionPercent>0);
  assert.equal(report.json.source[0],'manual');
  assert.equal(report.json.source.length,1);
});

test('benchmark exige número mínimo de pares e sucesso dos dois lados', () => {
  const p=project();assert.equal(record(p,'a','chuck',1).status,0);assert.equal(record(p,'a','direct',1,{success:false}).status,0);
  const report=run(p,['efficiency','benchmark','--min-pairs','1']);assert.equal(report.status,0);assert.equal(report.json.successfulPairs,0);assert.equal(report.json.measurementCriteriaMet,false);
  assert.notEqual(run(p,['efficiency','benchmark','--min-pairs','0']).status,0);
});

test('benchmark com dados provider exigidos dá estatística etiquetada e exclui payload bruto', () => {
  const p=project();
  for(let i=0;i<3;i++)for(const variant of ['chuck','direct']){
    const usage=`${variant}-${i}.json`;
    fs.writeFileSync(path.join(p,usage),JSON.stringify({usage:{input_tokens:variant==='chuck'?600:900,output_tokens:150}}));
    const result=run(p,['efficiency','record','--task',`job${i}`,'--variant',variant,'--source','provider','--usage-file',usage,'--duration-ms','1200','--success','true','--quality','95']);
    assert.equal(result.status,0,result.stderr);
  }
  const report=run(p,['efficiency','benchmark']);
  assert.equal(report.json.measurementCriteriaMet,true);assert.equal(report.json.qualityCheckedPairs,3);assert.equal(report.json.efficiencyProven,false);
  assert.ok(report.json.medianTokenReductionPercent>20);
});

test('context read respeita limite e devolve linha seguinte para continuação', () => {
  const p=project();fs.mkdirSync(path.join(p,'docs'));
  fs.writeFileSync(path.join(p,'docs/manual.md'),Array.from({length:90},(_,i)=>`Linha-${i+1}: `+'abc '.repeat(6)).join('\n'));
  const first=run(p,['context','read','--file','docs/manual.md','--start-line','3','--max-tokens','64']);
  assert.equal(first.status,0,first.stderr);assert.equal(first.json.lineStart,3);assert.equal(first.json.cacheHit,false);
  assert.ok(first.json.nextLine>3);assert.ok(first.json.nextLine<90);
  const continued=run(p,['context','read','--file','docs/manual.md','--start-line',String(first.json.nextLine),'--max-tokens','64']);
  assert.equal(continued.status,0);assert.ok(continued.json.content.startsWith(`Linha-${first.json.nextLine}:`));
});

test('context opt-in cache reutiliza e invalida quando fonte muda', () => {
  const p=project();fs.mkdirSync(path.join(p,'docs'));
  const document=path.join(p,'docs/readme.md');fs.writeFileSync(document,'Olá documentação');
  const args=['context','read','--file','docs/readme.md','--cache'];
  assert.equal(run(p,args).json.cacheHit,false);
  const hit=run(p,args).json;assert.equal(hit.cacheHit,true);assert.equal(hit.contentOmitted,true);assert.equal(Object.hasOwn(hit,'content'),false);
  assert.match(run(p,[...args,'--replay']).json.content,/documentação/);
  fs.writeFileSync(document,'Olá documentação atualizada');
  const updated=run(p,args);assert.equal(updated.json.cacheHit,false);assert.match(updated.json.content,/atualizada/);
  assert.equal(run(p,['context','read','--file','docs/readme.md']).json.cacheHit,false);
});

test('context recusa traversal, ficheiros sensíveis, symlinks externos e strings secretas', () => {
  const p=project();fs.mkdirSync(path.join(p,'docs'));
  fs.writeFileSync(path.join(p,'docs/secret.md'),'-----BEGIN PRIVATE' + ' KEY-----\nabc');
  fs.writeFileSync(path.join(p,'.env'),'token=foo');
  for (const f of ['../etc/passwd','.env','.chuck/state/TODO.md','docs/secret.md']) {
    const response=run(p,['context','read','--file',f]);assert.notEqual(response.status,0,f);
  }
  if (!canSymlink) return;
  const outside=path.join(os.tmpdir(),'wells-outside-test.md');fs.writeFileSync(outside,'outside');
  fs.symlinkSync(outside,path.join(p,'docs/link.md'));
  assert.notEqual(run(p,['context','read','--file','docs/link.md']).status,0);
});

test('context não elimina silenciosamente linhas que excedem orçamento', () => {
  const p=project();fs.writeFileSync(path.join(p,'README.md'),'x'.repeat(300));
  const result=run(p,['context','read','--file','README.md','--max-tokens','64']);
  assert.notEqual(result.status,0);assert.match(result.stderr,/ultrapassa o orçamento/);
});

test('review plan expõe decisão adaptativa sem chamadas externas automáticas', () => {
  const p=project();
  const git=(...args)=>spawnSync('git',args,{cwd:p,encoding:'utf8'});
  if(git('init','-q').status!==0)return;
  fs.writeFileSync(path.join(p,'README.md'),'alteração documental');
  const low=run(p,['review','plan']);assert.equal(low.status,0,low.stderr);assert.equal(low.json.adaptiveDecision,'local-only');assert.equal(low.json.externalCallAutomatic,false);
  fs.mkdirSync(path.join(p,'auth'));fs.writeFileSync(path.join(p,'auth/login.js'),'export const x = 1;');
  const high=run(p,['review','plan']);assert.equal(high.status,0,high.stderr);assert.equal(high.json.adaptiveDecision,'required');assert.equal(high.json.reviewRequired,true);
  const blocked=run(p,['review','run']);assert.equal(blocked.status,2);
});


test('métricas e cache criam proteção Git local em projetos sem .gitignore WELLS', () => {
  const p=project();
  assert.equal(record(p,'safe','chuck',1).status,0);
  assert.match(fs.readFileSync(path.join(p,'.chuck/state/efficiency/.gitignore'),'utf8'),/\*/);
  fs.writeFileSync(path.join(p,'README.md'),'text');
  assert.equal(run(p,['context','read','--file','README.md','--cache']).status,0);
  assert.match(fs.readFileSync(path.join(p,'.chuck/cache/.gitignore'),'utf8'),/\*/);
});

test('context recusa symlink local que aponta para memória privada', { skip: !canSymlink && 'links simbólicos exigem privilégios' }, () => {
  const p=project();fs.mkdirSync(path.join(p,'docs'));
  fs.writeFileSync(path.join(p,'.chuck/state/NOTE.md'),'SECRET');
  fs.symlinkSync(path.join(p,'.chuck/state/NOTE.md'),path.join(p,'docs/alias.md'));
  assert.notEqual(run(p,['context','read','--file','docs/alias.md']).status,0);
});

test('sync WELLS não apaga ledger e cache próprios de um projeto consumidor', () => {
  const p=project();
  fs.cpSync(path.join(root,'.chuck'),path.join(p,'.chuck'),{recursive:true,force:true});
  assert.equal(record(p,'isolated','chuck',1).status,0);
  fs.writeFileSync(path.join(p,'README.md'),'manual local');
  assert.equal(run(p,['context','read','--file','README.md','--cache']).status,0);
  const ledger=path.join(p,'.chuck/state/efficiency/metrics.jsonl');
  const cacheDir=path.join(p,'.chuck/cache/context');
  const before=fs.readFileSync(ledger,'utf8');
  const keys=fs.readdirSync(cacheDir);
  const synced=run(p,['sync','--apply']);
  assert.equal(synced.status,0,synced.stderr);
  assert.equal(fs.readFileSync(ledger,'utf8'),before);
  assert.deepEqual(fs.readdirSync(cacheDir),keys);
});
