import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { spawnSync } from 'node:child_process';

const root = process.cwd();
process.env.CHUCK_CODEX_BIN = path.join(os.tmpdir(), 'chuck-test-model-disabled');
process.env.CHUCK_CLAUDE_BIN = path.join(os.tmpdir(), 'chuck-test-model-disabled');
// Os testes nunca escrevem na memória partilhada do utilizador.
process.env.CHUCK_MEMORY_DIR = fs.mkdtempSync(path.join(os.tmpdir(), 'wells-memory-suite-'));
process.on('exit', () => fs.rmSync(process.env.CHUCK_MEMORY_DIR, { recursive: true, force: true }));
const tool = path.join(root, '.chuck', 'tools', 'chuck-toolkit.mjs');
const manifest = JSON.parse(fs.readFileSync(path.join(root, '.chuck', 'manifest.json'), 'utf8'));

function dirs(relative) { return fs.readdirSync(path.join(root, relative), { withFileTypes: true }).filter(x => x.isDirectory()).length; }
function mds(relative) { return fs.readdirSync(path.join(root, relative), { withFileTypes: true }).filter(x => x.isFile() && x.name.endsWith('.md')).length; }
function run(args, options = {}) { return spawnSync(process.execPath, [tool, ...args], { cwd: options.cwd || root, encoding: 'utf8', env: { ...process.env, ...(options.env || {}) } }); }
function temp() { return fs.mkdtempSync(path.join(os.tmpdir(), 'wells-test-')); }
function hash(file) { return crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex'); }
function fixture() {
  const project = temp();
  fs.cpSync(path.join(root, '.chuck'), path.join(project, '.chuck'), { recursive: true });
  for (const file of ['README.md','PROJECT_CONTEXT.md','COMMANDS.md','CHANGELOG.md','CONTRIBUTING.md','SECURITY.md','VERSION']) {
    const source = path.join(root, file); if (fs.existsSync(source)) fs.copyFileSync(source, path.join(project, file));
  }
  return project;
}
function hook(script, cwd, input) { return spawnSync(process.execPath, [script], { cwd, input: JSON.stringify(input), encoding: 'utf8' }); }

// Runtime and context
test('runtime tem as capacidades declaradas no manifest', () => {
  assert.equal(dirs('.chuck/skills'), manifest.counts.skills);
  assert.equal(mds('.chuck/roles'), manifest.counts.roles);
  assert.equal(mds('.chuck/policies'), manifest.counts.policies);
  assert.equal(mds('.chuck/workflows'), manifest.counts.workflows);
});

test('raiz contém apenas entrypoints gerados para o contrato canónico', () => {
  for (const relative of ['GEMINI.md','.cursor','.codex','.gemini']) assert.equal(fs.existsSync(relative), false, relative);
  if (fs.existsSync('AGENTS.md')) assert.match(fs.readFileSync('AGENTS.md', 'utf8'), /\.chuck\/AGENTS.md/);
  // O CLAUDE.md só existe com a Cloud ativada, e é um ponteiro curto: o contrato não se duplica.
  for (const relative of ['CLAUDE.md', '.claude/CLAUDE.md']) {
    if (!fs.existsSync(relative)) continue;
    // O resto do ficheiro é do projeto: só o bloco gerado é um ponteiro.
    const block = /<!-- chuck:cloud -->[\s\S]*?<!-- \/chuck:cloud -->/.exec(fs.readFileSync(relative, 'utf8'))?.[0];
    if (!block) continue;
    assert.match(block, /\.chuck\/AGENTS\.md/);
    assert.ok(block.split(/\s+/).length <= 150, 'ponteiro demasiado longo');
  }
});

test('router mantém orçamento reduzido e routing por fase', () => {
  const text = fs.readFileSync('.chuck/AGENTS.md','utf8');
  assert.ok(text.trim().split(/\s+/).length <= 650);
  assert.match(fs.readFileSync('.chuck/INDEX.md','utf8'),/até duas skills por fase/);
  assert.match(fs.readFileSync('.chuck/INDEX.md','utf8'),/35-frontend-design/);
});

test('skills frontend têm routing especializado', () => {
  for (const name of ['frontend-design-direction','impeccable-ui','emil-design-engineering','taste-frontend','image-to-code','awesome-design-md','vercel-react-best-practices','playwright-cli','web-design-guidelines','shadcn-ui']) {
    assert.ok(fs.existsSync(path.join('.chuck','skills',name,'SKILL.md')));
  }
  assert.match(fs.readFileSync('.chuck/skills/taste-frontend/SKILL.md','utf8'),/dashboards/i);
});



test('routing de modelos é provider-agnostic e evals ficam fora do runtime normal', () => {
  const routing=fs.readFileSync('.chuck/core/MODEL_ROUTING.md','utf8');
  assert.match(routing,/free/); assert.match(routing,/economical/); assert.match(routing,/premium/);
  assert.equal(fs.readdirSync('.chuck/evals/tasks').filter(x=>x.endsWith('.md')).length,10);
  assert.match(fs.readFileSync('.chuck/AGENTS.md','utf8'),/carrega recursos progressivamente/);
  assert.match(fs.readFileSync('.chuck/AGENTS.md','utf8'),/Não carregues `evals\//);
});

test('Playwright CLI está fixado como integração opcional e possui doctor seguro', () => {
  const pkg=JSON.parse(fs.readFileSync('.chuck/package.json','utf8'));
  const registry=JSON.parse(fs.readFileSync('.chuck/integrations/registry.json','utf8'));
  const item=registry.integrations.find(x=>x.id==='playwright-cli');
  assert.equal(item.testedVersion,'0.1.18');
  assert.equal(item.testedRef,'npm:@playwright/cli@0.1.18');
  assert.equal(item.autoInstall,false);
  assert.equal(pkg.scripts['browser:doctor'],'node tools/playwright-doctor.mjs');
  assert.equal(Boolean(pkg.devDependencies),false);
  assert.ok(fs.existsSync('.chuck/skills/playwright-cli/SKILL.md'));
});

// Claude plugin
test('validador local aprova o plugin Claude', () => {
  const result = spawnSync(process.execPath, ['.chuck/tools/validate-claude-plugin.mjs'], { cwd: root, encoding:'utf8' });
  assert.equal(result.status,0,result.stderr);
  assert.equal(JSON.parse(result.stdout).ok,true);
});

// CLI Claude falso, carregado no próprio Node para correr também no Windows. Copia o que o CLI real faz:
// `install` não mexe num plugin instalado e `update` só copia quando a versão muda.
function fakeClaude(home) {
  const preload=path.join(home,'fake-claude.cjs');
  fs.writeFileSync(preload,`const fs=require('fs'),path=require('path');
if(path.basename(process.argv[1]||'')==='plugin'){
const home=process.env.CHUCK_HOME, file=path.join(home,'installed.json'), copy=path.join(home,'installed');
const source=path.join(home,'.chuck-ai','claude-marketplace','plugins','chuck-runtime');
const read=()=>fs.existsSync(file)?JSON.parse(fs.readFileSync(file)):null;
const version=()=>JSON.parse(fs.readFileSync(path.join(source,'.claude-plugin','plugin.json'))).version;
const put=()=>{fs.rmSync(copy,{recursive:true,force:true});fs.cpSync(source,copy,{recursive:true});fs.writeFileSync(file,JSON.stringify({id:'chuck-runtime@chuck-ai',scope:'user',enabled:true,version:process.env.FAKE_STUCK||version(),installPath:copy}));};
const [cmd]=process.argv.slice(2); const plugin=read();
fs.appendFileSync(path.join(home,'claude.log'),'plugin '+process.argv.slice(2).join(' ')+'\\n');
if(cmd==='install'&&!plugin)put();
if(cmd==='update'&&plugin&&plugin.version!==version()&&!process.env.FAKE_STUCK)put();
if(cmd==='uninstall')fs.rmSync(file,{force:true});
if(cmd==='list'){const item=read(), mode=process.env.FAKE_LIST;
process.stdout.write(mode==='broken'?'sem json':JSON.stringify(!item||mode==='absent'?[]:[{...item,enabled:mode!=='disabled',installPath:mode==='nopath'?undefined:item.installPath}]));}
process.exit(0);
}
`);
  return {CHUCK_HOME:home,CHUCK_CLAUDE_BIN:process.execPath,NODE_OPTIONS:`--require "${preload.replaceAll('\\','/')}"`};
}

test('configure instala o plugin, atualiza o já instalado e só o confirma na versão certa', () => {
  const home=temp(); const env=fakeClaude(home);
  const configure=(extra={})=>run(['configure','--agent','claude','--apply'],{env:{...env,...extra}});
  const state=()=>JSON.parse(fs.readFileSync(path.join(home,'installed.json'),'utf8'));
  const calls=()=>fs.readFileSync(path.join(home,'claude.log'),'utf8');
  const guard=path.join(home,'installed','scripts','safety-guard.mjs');
  const current=fs.readFileSync(path.join(root,'.chuck/adapters/claude/plugin/scripts/safety-guard.mjs'),'utf8');
  const done=new RegExp(`CONFIGURADO: Claude Code — plugin chuck-runtime@chuck-ai ${manifest.version}`);

  let result=configure();
  assert.equal(result.status,0,result.stderr); assert.match(result.stdout,done);
  assert.match(calls(),/plugin validate/); assert.match(calls(),/plugin marketplace add/);
  assert.ok(fs.existsSync(path.join(home,'.claude','skills','chuck','SKILL.md')));

  fs.writeFileSync(path.join(home,'installed.json'),JSON.stringify({...state(),version:'0.0.1'}));
  result=configure();
  assert.equal(result.status,0,result.stderr); assert.equal(state().version,manifest.version);
  assert.match(calls(),/plugin marketplace update chuck-ai/); assert.doesNotMatch(calls(),/plugin uninstall/);

  fs.writeFileSync(guard,'// cópia antiga com a mesma versão\n');
  result=configure();
  assert.equal(result.status,0,result.stderr); assert.equal(fs.readFileSync(guard,'utf8'),current);
  assert.match(calls(),/plugin uninstall chuck-runtime@chuck-ai --keep-data/);

  fs.rmSync(path.join(home,'installed.json'));
  result=configure({FAKE_STUCK:'0.0.1'});
  assert.notEqual(result.status,0); assert.match(result.stderr,/ficou na versão 0\.0\.1/); assert.doesNotMatch(result.stdout,done);

  for (const [mode, reason] of [['absent',/não ficou instalado/],['disabled',/desativado/]]) {
    result=configure({FAKE_LIST:mode});
    assert.notEqual(result.status,0,mode); assert.match(result.stderr,reason); assert.doesNotMatch(result.stdout,done);
  }
  result=configure({FAKE_LIST:'nopath'});
  assert.equal(result.status,0,result.stderr); assert.match(result.stdout,/POR CONFIRMAR/); assert.doesNotMatch(result.stdout,done);

  // Um ficheiro que a origem já não tem também obriga a reinstalar; as marcas do CLI não.
  const obsolete=path.join(home,'installed','agents','retirado.md');
  fs.writeFileSync(path.join(home,'installed','.orphaned_at'),'1'); fs.writeFileSync(obsolete,'antigo');
  result=configure();
  assert.equal(result.status,0,result.stderr); assert.match(result.stdout,done); assert.ok(!fs.existsSync(obsolete));
  result=configure({FAKE_LIST:'broken'});
  assert.equal(result.status,0,result.stderr); assert.match(result.stdout,/POR CONFIRMAR/); assert.doesNotMatch(result.stdout,done);

  // Uma skill pessoal que é uma ligação (setup_agents.py) fica como está, aponte para onde apontar.
  const skill=path.join(home,'.claude','skills','chuck'); const other=path.join(home,'outro-checkout');
  fs.rmSync(skill,{recursive:true,force:true}); fs.mkdirSync(other); fs.writeFileSync(path.join(other,'SKILL.md'),'outra versão');
  fs.symlinkSync(other,skill,'junction');
  result=configure();
  assert.equal(result.status,0,result.stderr); assert.match(result.stdout,/LIGAÇÃO MANTIDA: Claude Code — \/chuck/);
  assert.ok(fs.lstatSync(skill).isSymbolicLink()); assert.equal(fs.readFileSync(path.join(other,'SKILL.md'),'utf8'),'outra versão');
  fs.cpSync(path.join(root,'.chuck/adapters/claude/user-skills/chuck'),other,{recursive:true,force:true});
  fs.symlinkSync(other,path.join(other,'ciclo'),'junction');
  result=configure();
  assert.equal(result.status,0,result.stderr); assert.match(result.stdout,/JÁ CONFIGURADO: Claude Code — \/chuck/);
  fs.rmSync(other,{recursive:true,force:true});
  result=configure();
  assert.equal(result.status,0,result.stderr); assert.match(result.stdout,/LIGAÇÃO MANTIDA/); assert.ok(fs.lstatSync(skill).isSymbolicLink());
  const file=path.join(home,'um-ficheiro'); fs.writeFileSync(file,'x'); fs.unlinkSync(skill); fs.symlinkSync(file,skill,'junction');
  result=configure();
  assert.equal(result.status,0,result.stderr); assert.match(result.stdout,/LIGAÇÃO MANTIDA/); assert.equal(fs.readFileSync(file,'utf8'),'x');
});

test('output profile ativa escrita pelo prompt e pelo ficheiro', () => {
  const script=path.join(root,'.chuck/adapters/claude/plugin/scripts/output-profile.mjs');
  const tech=hook(script,root,{cwd:root,prompt:'corrige bug'}); assert.doesNotMatch(tech.stdout,/secção de escrita/);
  const prose=hook(script,root,{cwd:root,prompt:'corrige bug',hook_event_name:'PreToolUse',tool_name:'Edit',tool_input:{file_path:'docs/auth.md'}});
  assert.match(prose.stdout,/code-simplification/); assert.doesNotMatch(prose.stdout,/Humanizer|Stop-the-Slop|Ponytail/);
});

test('safety guard cobre Windows, Git e SQL destrutivos', () => {
  const script=path.join(root,'.chuck/adapters/claude/plugin/scripts/safety-guard.mjs');
  for (const command of ['git reset --hard','Remove-Item -Recurse -Force C:\\temp','DROP SCHEMA public CASCADE']) {
    const result=hook(script,root,{cwd:root,hook_event_name:'PreToolUse',tool_name:'Bash',tool_input:{command}});
    assert.match(result.stdout,/permissionDecision/);
  }
  const safe=hook(script,root,{cwd:root,hook_event_name:'PreToolUse',tool_name:'Bash',tool_input:{command:'npm test'}});
  assert.equal(safe.stdout,'');
});

test('safety guard avalia PowerShell e só chama formatação a um format com volume', () => {
  const script=path.join(root,'.chuck/adapters/claude/plugin/scripts/safety-guard.mjs');
  const decision=(tool,command)=>{
    const result=hook(script,root,{cwd:root,hook_event_name:'PreToolUse',tool_name:tool,tool_input:{command}});
    assert.equal(result.status,0,result.stderr);
    return result.stdout ? JSON.parse(result.stdout).hookSpecificOutput.permissionDecision : '';
  };
  // Os comandos são só texto entregue ao guard: nada é executado.
  // O PowerShell acrescenta regras às do Bash: os positivos comuns provam-se num, os negativos no outro.
  for (const command of ['format C:','format.com d: /q','cmd /c format /FS:NTFS E:','echo y | format E:\\','format $env:SystemDrive',
    'cd x\nformat c:','Format-Volume -DriveLetter D','Clear-Disk -Number 1']) {
    assert.equal(decision('Bash',command),'deny',command);
  }
  assert.equal(decision('PowerShell','format C:'),'deny');
  for (const command of ['git log --format=%h -5',"git log --format='%h %ad %s'",'docker ps --format "{{.Image}}"',
    'Get-Date -Format "yyyy-MM-dd"','claude -p x --output-format json','ruff format src','ruff format C:\\proj\\src']) {
    assert.equal(decision('PowerShell',command),'',command);
  }
  assert.equal(decision('Bash','git log --format=%h'),'');
  for (const command of ['rm -r -fo C:\\','del -Force -Recurse D:\\']) assert.equal(decision('PowerShell',command),'deny',command);
  // Formas equivalentes à raiz: separadores repetidos e segmentos de diretório.
  for (const root of ['C:/./','C://','C:\\.\\','D:/./*','//','C:\\..']) assert.equal(decision('PowerShell',`Remove-Item -Path ${root} -Recurse -Force`),'deny',root);
  for (const target of ['C:\\.cache','C:\\.*','C:\\..*','C:\\temp\\.']) assert.equal(decision('PowerShell',`Remove-Item -Path ${target} -Recurse -Force`),'ask',target);
  // Muitos separadores não podem atrasar a decisão até ao limite do hook.
  const started=Date.now();
  assert.equal(decision('PowerShell',`Remove-Item -Path C:${'\\'.repeat(4000)}dados -Recurse -Force`),'ask');
  assert.ok(Date.now()-started<3000);
  // A raiz do volume é recusada também quando vem antes das opções.
  for (const command of ['Remove-Item -Path C:\\ -Recurse -Force',"ri 'D:\\*' -r -fo",'Remove-Item C:\\ `\n -Recurse -Force']) {
    assert.equal(decision('PowerShell',command),'deny',command);
  }
  assert.equal(decision('Bash','cmd /c rd C:\\ /s /q'),'deny');
  for (const command of ['Remove-Item \\ -Recurse -Force','ri \\* -r -fo','Remove-Item -Recurse -Force ../','Remove-Item -Recurse -Force ~/',
    'Remove-Item -Recurse -Force $HOME/']) {
    assert.equal(decision('PowerShell',command),'deny',command);
  }
  for (const command of ['Remove-Item -Recurse -Force ./build/','Remove-Item \\\\server\\share\\dir -Recurse -Force']) {
    assert.equal(decision('PowerShell',command),'ask',command);
  }
  for (const command of ['Remove-Item -Path C:\\temp\\x -Recurse -Force','Remove-Item -Path .\\build -Recurse -Force']) {
    assert.equal(decision('PowerShell',command),'ask',command);
  }
  for (const command of ['rm -r build','ri .\\dist -rec','Set-Location x; rmdir node_modules -Force','Remove-Item -Recurse tmp',
    'git reset --hard']) {
    assert.notEqual(decision('PowerShell',command),'',command);
  }
  for (const command of ['rm nota.txt','Get-ChildItem -Recurse','Get-Process | Format-Table -Force']) {
    assert.equal(decision('PowerShell',command),'',command);
  }
  const manifest=JSON.parse(fs.readFileSync(path.join(root,'.chuck/adapters/claude/plugin/hooks/hooks.json'),'utf8'));
  assert.ok(manifest.hooks.PreToolUse.some(entry=>entry.matcher.split('|').includes('PowerShell')));
});

test('Claude bloqueia edição direta do runtime canónico em projetos consumidores', () => {
  const project=fixture();
  const script=path.join(root,'.chuck/adapters/claude/plugin/scripts/safety-guard.mjs');
  for (const relative of ['.chuck/AGENTS.md','.chuck/INDEX.md','.chuck/manifest.json']) {
    const result=hook(script,project,{cwd:project,hook_event_name:'PreToolUse',tool_name:'Edit',tool_input:{file_path:path.join(project,relative)}});
    assert.match(result.stdout,/"deny"/);
    assert.match(result.stdout,/Ficheiro canónico Chuck protegido/);
  }
  const allowed=hook(script,project,{cwd:project,hook_event_name:'PreToolUse',tool_name:'Edit',tool_input:{file_path:path.join(project,'PROJECT_CONTEXT.md')}});
  assert.equal(allowed.stdout,'');
});

test('checkout fonte também protege o runtime canónico', () => {
  const script=path.join(root,'.chuck/adapters/claude/plugin/scripts/safety-guard.mjs');
  const result=hook(script,root,{cwd:root,hook_event_name:'PreToolUse',tool_name:'Edit',tool_input:{file_path:path.join(root,'.chuck','AGENTS.md')}});
  assert.match(result.stdout,/"deny"/);
});

test('dispatcher agrega múltiplos hooks e deny prevalece', () => {
  const project=fixture();
  for (const [name,priority,body] of [
    ['context-a',10,`process.stdout.write(JSON.stringify({hookSpecificOutput:{additionalContext:'A',permissionDecision:'allow'}}));`],
    ['context-b',20,`process.stdout.write(JSON.stringify({hookSpecificOutput:{additionalContext:'B',permissionDecision:'deny',permissionDecisionReason:'bloqueio'}}));`]
  ]) {
    const dir=path.join(project,'.chuck/extensions/hooks',name); fs.mkdirSync(dir,{recursive:true});
    fs.writeFileSync(path.join(dir,'hook.json'),JSON.stringify({name,enabled:true,events:['PreToolUse'],handler:'handler.mjs',priority,timeoutMs:2000,failureMode:'block'}));
    fs.writeFileSync(path.join(dir,'handler.mjs'),body);
  }
  const script=path.join(project,'.chuck/adapters/claude/plugin/scripts/project-hooks.mjs');
  const result=hook(script,project,{cwd:project,hook_event_name:'PreToolUse',tool_name:'Bash',tool_input:{command:'echo ok'}});
  assert.equal(result.status,0,result.stderr); assert.match(result.stdout,/\[context-a\] A/); assert.match(result.stdout,/\[context-b\] B/); assert.match(result.stdout,/"deny"/);
});

// Migration and extensions
test('refresh-template gera baseline toolkit-lock para projetos futuros', () => {
  const template=temp();
  const result=run(['refresh-template','--template',template,'--apply']);
  assert.equal(result.status,0,result.stderr);
  const lock=JSON.parse(fs.readFileSync(path.join(template,'.chuck','toolkit-lock.json'),'utf8'));
  assert.equal(lock.version,manifest.version);
  const generic=path.join(root,'.chuck','templates','AGENTS.project.md');
  assert.equal(hash(path.join(template,'.chuck','AGENTS.md')),hash(generic));
  assert.equal(lock.files['.chuck/AGENTS.md'],hash(generic));
  assert.equal(lock.files['.chuck/INDEX.md'],hash(path.join(root,'.chuck','INDEX.md')));
  assert.equal(lock.files['.chuck/manifest.json'],hash(path.join(root,'.chuck','manifest.json')));
  const audit=run(['audit','--project',template]);
  assert.equal(audit.status,0,audit.stderr);
});

test('refresh-template de distribuição exclui private local e restaura modelos com backup', () => {
  const template = fixture();
  const executor = path.join(template, '.chuck/adapters/claude/settings.executor.json');
  fs.writeFileSync(executor, '{"private":true}');
  const handoff = path.join(template, '.chuck/state/HANDOFF.md');
  fs.writeFileSync(handoff, 'private operation');
  const result = run(['refresh-template', '--template', template, '--distribution', '--apply']);
  assert.equal(result.status, 0, result.stderr);
  assert.equal(fs.existsSync(executor), false);
  assert.equal(hash(handoff), hash(path.join(root, '.chuck/templates/runtime-defaults/state/HANDOFF.md')));
  assert.ok(fs.existsSync(path.join(template, '.chuck-backups')));
});

test('migrate standalone é simulação por defeito', () => {
  const project=temp(); fs.mkdirSync(path.join(project,'.agents')); fs.writeFileSync(path.join(project,'README.md'),'original\n');
  const before=fs.readdirSync(project); const result=run(['migrate','--project',project]);
  assert.equal(result.status,0,result.stderr); assert.deepEqual(fs.readdirSync(project),before);
});

test('migrate preserva configurações externas e transporta estado', () => {
  const project=temp(); fs.mkdirSync(path.join(project,'.agents'));
  fs.mkdirSync(path.join(project,'.claude','skills','custom'),{recursive:true}); fs.writeFileSync(path.join(project,'.claude','skills','custom','SKILL.md'),'# custom\n');
  fs.mkdirSync(path.join(project,'tasks'),{recursive:true}); fs.writeFileSync(path.join(project,'tasks','todo.md'),'# TODO local\n');
  fs.writeFileSync(path.join(project,'AGENTS.md'),'# Regras do projeto\n');
  const result=run(['migrate','--project',project,'--apply']); assert.equal(result.status,0,result.stderr);
  assert.equal(fs.readFileSync(path.join(project,'AGENTS.md'),'utf8'),'# Regras do projeto\n'); assert.ok(fs.existsSync(path.join(project,'.claude','skills','custom','SKILL.md')));
  assert.equal(fs.readFileSync(path.join(project,'.chuck/state/TODO.md'),'utf8'),'# TODO local\n');
});

test('add cria skill e atualiza inventário', () => {
  const project=fixture(); const result=run(['add','--project',project,'--type','skill','--name','nova-skill','--description','Skill de teste.','--apply']);
  assert.equal(result.status,0,result.stderr); assert.match(fs.readFileSync(path.join(project,'.chuck/core/SKILLS.md'),'utf8'),/nova-skill/);
});

test('hook novo começa desativado e pode ser ativado', () => {
  const project=fixture(); run(['add','--project',project,'--type','hook','--name','demo','--description','Teste.','--event','PostToolUse','--apply']);
  let data=JSON.parse(fs.readFileSync(path.join(project,'.chuck/extensions/hooks/demo/hook.json'),'utf8')); assert.equal(data.enabled,false);
  const result=run(['enable','--project',project,'--type','hook','--name','demo','--apply']); assert.equal(result.status,0,result.stderr);
  data=JSON.parse(fs.readFileSync(path.join(project,'.chuck/extensions/hooks/demo/hook.json'),'utf8')); assert.equal(data.enabled,true);
});

// Knowledge graph
test('knowledge build é idempotente', () => {
  const project=fixture();
  run(['knowledge','build','--project',project,'--apply']); const g=path.join(project,'.chuck/knowledge/GRAPH.json'), l=path.join(project,'.chuck/knowledge/LOG.md'); const before=[hash(g),hash(l)];
  const second=run(['knowledge','build','--project',project,'--apply']); assert.equal(second.status,0,second.stderr); assert.deepEqual([hash(g),hash(l)],before); assert.match(second.stdout,/Sem alterações semânticas/);
});

test('knowledge: uma fonte que é uma pasta não muda só pelos fins de linha', () => {
  const project=fixture(); fs.mkdirSync(path.join(project,'src/pasta'),{recursive:true});
  const files=['src/pasta/a.ts','src/pasta/b.ts'].map(name=>path.join(project,name)); files.forEach(file=>fs.writeFileSync(file,'um\ndois\n'));
  assert.equal(run(['knowledge','source','add','--project',project,'--id','pasta-source','--path','src/pasta','--source-type','code','--apply']).status,0);
  assert.equal(run(['knowledge','source','verify','--project',project,'--apply']).status,0);
  const write=(a,b)=>{fs.writeFileSync(files[0],`um${a}dois${a}`); fs.writeFileSync(files[1],`um${b}dois${b}`);};
  const stale=()=>run(['knowledge','stale','--project',project]).stdout;
  write('\r\n','\r\n'); assert.doesNotMatch(stale(),/pasta-source/,'só mudaram os fins de linha');
  write('\n','\r\n'); run(['knowledge','source','verify','--project',project,'--apply']);
  write('\n','\n'); assert.doesNotMatch(stale(),/pasta-source/,'registada com fins de linha misturados');
  fs.appendFileSync(files[1],'três\n'); assert.match(stale(),/pasta-source/);
  write('\r\r\n','\n'); run(['knowledge','source','verify','--project',project,'--apply']);
  write('\r\n','\n'); assert.match(stale(),/pasta-source/,'um CR a menos é uma alteração');
});

test('knowledge regista fontes, proveniência e staleness', () => {
  const project=fixture(); fs.mkdirSync(path.join(project,'src'),{recursive:true}); fs.writeFileSync(path.join(project,'src/auth.ts'),'export const auth=true;\n');
  assert.equal(run(['knowledge','source','add','--project',project,'--id','auth-source','--path','src/auth.ts','--source-type','code','--apply']).status,0);
  assert.equal(run(['knowledge','add','--project',project,'--type','decision','--id','auth-jwt','--title','Autenticação JWT','--apply']).status,0);
  const page=path.join(project,'.chuck/knowledge/pages/decisions/auth-jwt.md'); fs.writeFileSync(page,fs.readFileSync(page,'utf8').replace('sources: []','sources:\n  - auth-source').replace('status: draft','status: active'));
  run(['knowledge','source','verify','--project',project,'--apply']); assert.equal(run(['knowledge','lint','--project',project]).status,0);
  const source=path.join(project,'src/auth.ts'), original=fs.readFileSync(source,'utf8');
  fs.writeFileSync(source,original.includes('\r\n') ? original.replaceAll('\r\n','\n') : original.replaceAll('\n','\r\n'));
  assert.doesNotMatch(run(['knowledge','stale','--project',project]).stdout,/auth-source/,'só mudaram os fins de linha');
  fs.appendFileSync(path.join(project,'src/auth.ts'),'// mudança\n'); const stale=run(['knowledge','stale','--project',project]); assert.match(stale.stdout,/auth-source/);
});

test('knowledge coverage distingue template vazio', () => {
  const result=run(['knowledge','coverage','--project',root]); assert.equal(result.status,0,result.stderr); assert.match(result.stdout,/empty-template|healthy|attention/);
});

// Integrations and output
test('integrações têm pins, lock e perfis de risco', () => {
  const list=run(['integrations','list','--project',root]); assert.equal(list.status,0,list.stderr); assert.match(list.stdout,/4.0.2/); assert.match(list.stdout,/0.9.26/);
  const blocked=run(['integrations','plan','--project',root,'--profile','experimental']); assert.notEqual(blocked.status,0);
  const lock=run(['integrations','lock','--project',root]); assert.equal(lock.status,0,lock.stderr); assert.match(lock.stdout,/testedRef/);
});

test('doctor de integrações não exige ferramentas opcionais', () => {
  const result=run(['integrations','doctor','--project',root]); assert.equal(result.status,0,result.stderr); assert.equal(JSON.parse(result.stdout).ok,true);
});

test('Headroom preserva erros e cache recuperável', () => {
  const script=path.join(root,'.chuck/tools/headroom.mjs'); const cache=temp(); const input=Array.from({length:120},(_,i)=>i===60?'ERROR falha crítica':`linha ${i}`).join('\n');
  const result=spawnSync(process.execPath,[script,'--cache',cache],{cwd:root,input,encoding:'utf8'}); assert.equal(result.status,0,result.stderr); assert.match(result.stdout,/ERROR falha crítica/); assert.equal(fs.readdirSync(cache).length,1);
});

test('audit aprova o próprio toolkit de forma autónoma', () => {
  const result=run(['audit','--project',root]); assert.equal(result.status,0,result.stderr); const parsed=JSON.parse(result.stdout); assert.equal(parsed.ok,true); assert.equal(parsed.counts.skills,manifest.counts.skills);
});

test('agent handoff cria continuação compacta apenas com --apply', () => {
  const project=fixture(); const script=path.join(project,'.chuck/tools/agent-handoff.mjs');
  const dry=spawnSync(process.execPath,[script,'--project',project,'--target','codex','--task','Continuar bug'],{encoding:'utf8'}); assert.equal(fs.existsSync(path.join(project,'.chuck/state/NEXT_AGENT.md')),false); assert.match(dry.stdout,/Handoff para codex/);
  const apply=spawnSync(process.execPath,[script,'--project',project,'--target','codex','--task','Continuar bug','--apply'],{encoding:'utf8'}); assert.equal(apply.status,0,apply.stderr); assert.ok(fs.existsSync(path.join(project,'.chuck/state/NEXT_AGENT.md')));
});

test('WELLS 1.2 adiciona reliability sem aumentar bootstrap', () => {
  for (const name of ['context7-current-docs','security-quality-gate','data-pipeline-reliability','production-incident-diagnostics']) {
    assert.ok(fs.existsSync(path.join('.chuck','skills',name,'SKILL.md')), name);
  }
  assert.ok(fs.existsSync('.chuck/policies/OUTPUT_HYGIENE_POLICY.md'));
  assert.ok(fs.existsSync('.chuck/tools/chuck-finalize.mjs'));
  assert.ok(fs.existsSync('.chuck/tools/security-gate.mjs'));
  assert.ok(fs.existsSync('.chuck/tools/context7-doctor.mjs'));
  assert.ok(fs.readFileSync('.chuck/AGENTS.md','utf8').trim().split(/\s+/).length <= 650);
});

test('safe hygiene remove apenas conjunto conservador em ficheiros alterados', () => {
  const project=temp();
  spawnSync('git',['init'],{cwd:project,encoding:'utf8'});
  const file=path.join(project,'sample.txt');
  const value='\uFEFFinicio\u200B meio\u2060 soft\u00AD emoji 👩‍💻 fim\u{E0001}\n';
  fs.writeFileSync(file,value,'utf8');
  const script=path.join(root,'.chuck/tools/watermark-hygiene.mjs');
  const result=spawnSync(process.execPath,[script,'--project',project,'--changed','--apply','--json'],{encoding:'utf8'});
  assert.equal(result.status,0,result.stderr);
  const report=JSON.parse(result.stdout); assert.equal(report.changedFiles,1); assert.ok(report.removed >= 4);
  const cleaned=fs.readFileSync(file,'utf8');
  assert.ok(cleaned.startsWith('\uFEFFinicio'));
  assert.doesNotMatch(cleaned,/\u200B|\u2060|\u00AD|[\u{E0000}-\u{E007F}]/u);
  assert.match(cleaned,/👩‍💻/u); // preserva ZWJ semanticamente relevante
});

test('hook PostToolUse/Stop built-in aplica safe hygiene sem LLM', () => {
  const project=fixture();
  spawnSync('git',['init'],{cwd:project,encoding:'utf8'});
  const hookManifest=JSON.parse(fs.readFileSync(path.join(project,'.chuck/extensions/hooks/safe-output-hygiene/hook.json'),'utf8'));
  assert.deepEqual(hookManifest.events,['PostToolUse','Stop']);
  const file=path.join(project,'changed.md'); fs.writeFileSync(file,'texto\u200Binvisível\n');
  const script=path.join(project,'.chuck/adapters/claude/plugin/scripts/project-hooks.mjs');
  const post=hook(script,project,{cwd:project,hook_event_name:'PostToolUse',tool_name:'Write'});
  assert.equal(post.status,0,post.stderr);
  assert.equal(fs.readFileSync(file,'utf8'),'textoinvisível\n');
  assert.match(post.stdout,/safe hygiene/i);
  fs.writeFileSync(file,'outra\u2060marca\n');
  const stop=hook(script,project,{cwd:project,hook_event_name:'Stop'});
  assert.equal(stop.status,0,stop.stderr);
  assert.equal(fs.readFileSync(file,'utf8'),'outramarca\n');
});

test('Context7 fica pinado e opcional', () => {
  const registry=JSON.parse(fs.readFileSync('.chuck/integrations/registry.json','utf8'));
  const item=registry.integrations.find(x=>x.id==='context7-cli');
  assert.equal(item.testedVersion,'0.5.7'); assert.equal(item.autoInstall,false);
  const doctor=spawnSync(process.execPath,['.chuck/tools/context7-doctor.mjs'],{cwd:root,encoding:'utf8'});
  assert.equal(doctor.status,0,doctor.stderr); assert.equal(JSON.parse(doctor.stdout).testedCli,'0.5.7');
});

test('security gate distingue cobertura incompleta de sucesso', () => {
  const project=temp(); fs.writeFileSync(path.join(project,'a.txt'),'ok\n');
  const script=path.join(root,'.chuck/tools/security-gate.mjs');
  const env={...process.env,PATH:'/wells-no-tools'};
  const result=spawnSync(process.execPath,[script,'--project',project,'--mode','quick','--json'],{encoding:'utf8',env});
  assert.equal(result.status,0,result.stderr); const report=JSON.parse(result.stdout); assert.equal(report.complete,false); assert.ok(report.unavailable.includes('gitleaks')); assert.ok(report.unavailable.includes('trivy'));
  const strict=spawnSync(process.execPath,[script,'--project',project,'--mode','quick','--strict','--json'],{encoding:'utf8',env});
  assert.notEqual(strict.status,0);
});

test('MCPs externos permanecem on-demand e read-only por defeito em documentação', () => {
  const registry=JSON.parse(fs.readFileSync('.chuck/integrations/registry.json','utf8'));
  for (const id of ['github-mcp','docker-mcp-toolkit','sentry-mcp']) {
    const item=registry.integrations.find(x=>x.id===id); assert.ok(item,id); assert.equal(item.autoInstall,false);
  }
  assert.match(fs.readFileSync('.chuck/integrations/recipes/github-mcp-readonly.md','utf8'),/read-only/i);
});

test('WELLS 1.3 adiciona GitHub automation profissional sem alterar o fluxo canónico', () => {
  assert.equal(manifest.version, JSON.parse(fs.readFileSync('.chuck/package.json','utf8')).version);
  assert.deepEqual(manifest.owner, { name: 'Emanuel Ferreira', github: 'emanuwells' });
  assert.equal('mirrorSecret' in manifest.githubAutomation, false);
  assert.ok(fs.existsSync('.chuck/policies/GITHUB_AUTOMATION_POLICY.md'));
  assert.ok(fs.existsSync('.chuck/workflows/60-github-automation.md'));
  assert.ok(fs.existsSync('.chuck/tools/lib/github.mjs'));
  assert.match(fs.readFileSync('.chuck/AGENTS.md', 'utf8'), /único contrato canónico/);
  assert.match(fs.readFileSync('.chuck/INDEX.md', 'utf8'), /60-github-automation/);
});

test('github generator deteta stack, fixa Actions a SHA e preserva workflows externos', () => {
  const project = fixture();
  fs.writeFileSync(path.join(project, 'package.json'), JSON.stringify({
    name: 'fixture-node',
    private: true,
    scripts: { lint: 'echo lint', test: 'echo test', build: 'echo build' },
    devDependencies: { eslint: '1.0.0' }
  }, null, 2));
  fs.writeFileSync(path.join(project, 'package-lock.json'), JSON.stringify({ name: 'fixture-node', lockfileVersion: 3, packages: {} }, null, 2));
  const workflows = path.join(project, '.github', 'workflows');
  fs.mkdirSync(workflows, { recursive: true });
  const custom = path.join(workflows, 'ci.yml');
  fs.writeFileSync(custom, 'name: Custom CI\non:\n  push:\njobs:\n  custom:\n    runs-on: ubuntu-latest\n    steps:\n      - run: echo custom\n');

  const semActions = JSON.parse(run(['github', '--project', project, '--apply', '--json']).stdout);
  assert.deepEqual(semActions.plan.map(item => item.relative), ['.github/dependabot.yml']);
  assert.deepEqual(semActions.recommendedRulesetChecks, []);
  assert.equal(fs.existsSync(path.join(workflows, 'chuck-runtime.yml')), false);

  const result = run(['github', '--project', project, '--actions', '--apply', '--json']);
  assert.equal(result.status, 0, result.stderr);
  const report = JSON.parse(result.stdout);
  assert.equal(report.stacks.node.manager, 'npm');
  assert.ok(report.plan.some(item => item.relative === '.github/workflows/ci.yml' && item.action === 'candidate'));
  assert.equal(fs.readFileSync(custom, 'utf8').includes('echo custom'), true);
  assert.ok(fs.existsSync(path.join(project, '.github', 'workflows', 'chuck-runtime.yml')));
  assert.ok(fs.existsSync(path.join(project, '.github', 'dependabot.yml')));

  const generated = fs.readFileSync(path.join(project, '.github', 'workflows', 'chuck-runtime.yml'), 'utf8');
  for (const match of generated.matchAll(/^\s*uses:\s*([^\s#]+)/gm)) {
    const ref = match[1].slice(match[1].lastIndexOf('@') + 1);
    assert.match(ref, /^[0-9a-f]{40}$/i);
  }
  const candidateRoot = path.join(project, '.chuck', 'migration', 'candidates');
  const candidateFiles = fs.readdirSync(candidateRoot).flatMap(stamp => {
    const candidate = path.join(candidateRoot, stamp, '.github', 'workflows', 'ci.yml');
    return fs.existsSync(candidate) ? [candidate] : [];
  });
  assert.equal(candidateFiles.length, 1);
  assert.match(fs.readFileSync(candidateFiles[0], 'utf8'), /npm ci/);
  assert.match(fs.readFileSync(candidateFiles[0], 'utf8'), /npm run lint/);
  assert.match(fs.readFileSync(candidateFiles[0], 'utf8'), /npm run test/);
  assert.match(fs.readFileSync(candidateFiles[0], 'utf8'), /npm run build/);
});

test('github generator fica em dry-run por defeito e CI sem dependências não instala pacotes', () => {
  const project = fixture();
  fs.writeFileSync(path.join(project, 'package.json'), JSON.stringify({
    name: 'fixture-no-deps',
    private: true,
    scripts: { test: 'echo ok' }
  }, null, 2));
  const dry = run(['github', '--actions', '--project', project, '--json']);
  assert.equal(dry.status, 0, dry.stderr);
  assert.equal(JSON.parse(dry.stdout).applied, false);
  assert.equal(fs.existsSync(path.join(project, '.github')), false);

  const apply = run(['github', '--actions', '--project', project, '--apply', '--json']);
  assert.equal(apply.status, 0, apply.stderr);
  const ci = fs.readFileSync(path.join(project, '.github', 'workflows', 'ci.yml'), 'utf8');
  assert.doesNotMatch(ci, /Install dependencies/);
  assert.doesNotMatch(ci, /npm install|npm ci/);
  assert.match(ci, /npm run test/);
});

test('github generator cobre PHP fixado e .NET com Actions atuais SHA-pinned', () => {
  const project = fixture();
  fs.writeFileSync(path.join(project, 'composer.json'), JSON.stringify({
    require: { php: '^8.4' },
    config: { platform: { php: '8.4.0' } },
    scripts: { test: 'php -r "exit(0);"' }
  }, null, 2));
  fs.writeFileSync(path.join(project, 'composer.lock'), JSON.stringify({ packages: [], 'packages-dev': [] }, null, 2));
  fs.writeFileSync(path.join(project, 'global.json'), JSON.stringify({ sdk: { version: '10.0.100', rollForward: 'latestPatch' } }, null, 2));
  fs.writeFileSync(path.join(project, 'Sample.sln'), 'Microsoft Visual Studio Solution File, Format Version 12.00\n');

  const result = run(['github', '--actions', '--project', project, '--apply', '--json']);
  assert.equal(result.status, 0, result.stderr);
  const report = JSON.parse(result.stdout);
  assert.equal(report.stacks.php.version, '8.4.0');
  assert.ok(report.recommendedRulesetChecks.includes('CI / PHP / Composer'));
  assert.ok(report.recommendedRulesetChecks.includes('CI / .NET'));
  const ci = fs.readFileSync(path.join(project, '.github', 'workflows', 'ci.yml'), 'utf8');
  assert.match(ci, /shivammathur\/setup-php@[0-9a-f]{40}/i);
  assert.match(ci, /actions\/setup-dotnet@[0-9a-f]{40}/i);
  assert.match(ci, /php-version: '8\.4\.0'/);
  for (const match of ci.matchAll(/^\s*uses:\s*([^\s#]+)/gm)) {
    assert.match(match[1].slice(match[1].lastIndexOf('@') + 1), /^[0-9a-f]{40}$/i);
  }
});

test('github generator separa majors no Dependabot e executa Python no ambiente correto', () => {
  const uvProject = fixture();
  fs.writeFileSync(path.join(uvProject, 'pyproject.toml'), '[project]\nname = "uv-fixture"\nversion = "0.1.0"\n[tool.ruff]\n');
  fs.writeFileSync(path.join(uvProject, 'uv.lock'), 'version = 1\n');
  fs.mkdirSync(path.join(uvProject, 'tests'), { recursive: true });
  let result = run(['github', '--actions', '--project', uvProject, '--apply', '--json']);
  assert.equal(result.status, 0, result.stderr);
  let ci = fs.readFileSync(path.join(uvProject, '.github', 'workflows', 'ci.yml'), 'utf8');
  assert.match(ci, /astral-sh\/setup-uv@[0-9a-f]{40}/i);
  assert.match(ci, /uv sync --frozen/);
  assert.match(ci, /uv run ruff check \./);
  assert.match(ci, /uv run pytest/);

  const poetryProject = fixture();
  fs.writeFileSync(path.join(poetryProject, 'pyproject.toml'), '[tool.poetry]\nname = "poetry-fixture"\nversion = "0.1.0"\n[tool.mypy]\n');
  fs.writeFileSync(path.join(poetryProject, 'poetry.lock'), '');
  fs.mkdirSync(path.join(poetryProject, 'tests'), { recursive: true });
  result = run(['github', '--actions', '--project', poetryProject, '--apply', '--json']);
  assert.equal(result.status, 0, result.stderr);
  ci = fs.readFileSync(path.join(poetryProject, '.github', 'workflows', 'ci.yml'), 'utf8');
  assert.match(ci, /cache: 'poetry'/);
  assert.match(ci, /pipx install poetry/);
  assert.ok(ci.indexOf('pipx install poetry') < ci.indexOf('uses: actions/setup-python@'));
  assert.match(ci, /poetry run mypy \./);
  assert.match(ci, /poetry run pytest/);

  const dependabot = fs.readFileSync(path.join(poetryProject, '.github', 'dependabot.yml'), 'utf8');
  assert.match(dependabot, /update-types:/);
  assert.match(dependabot, /- 'minor'/);
  assert.match(dependabot, /- 'patch'/);
  assert.doesNotMatch(dependabot, /- 'major'/);
});

test('sync --apply recusa working tree Git sujo para evitar auto-stash conflicts', () => {
  const project=fixture();
  let result=spawnSync('git',['init'],{cwd:project,encoding:'utf8'});
  assert.equal(result.status,0,result.stderr);
  spawnSync('git',['config','user.email','wells@example.invalid'],{cwd:project,encoding:'utf8'});
  spawnSync('git',['config','user.name','WELLS Test'],{cwd:project,encoding:'utf8'});
  spawnSync('git',['add','.'],{cwd:project,encoding:'utf8'});
  result=spawnSync('git',['commit','-m','baseline'],{cwd:project,encoding:'utf8'});
  assert.equal(result.status,0,result.stderr);
  fs.appendFileSync(path.join(project,'PROJECT_CONTEXT.md'),'\ntrabalho local\n');
  result=run(['sync','--project',project,'--apply']);
  assert.notEqual(result.status,0);
  assert.match(result.stderr,/working tree limpo/);
});

test('sync repõe runtime canónico alterado e preserva personalizações noutros managed files como candidato', () => {
  const project=fixture();
  const canonical=path.join(project,'.chuck','AGENTS.md');
  const customManaged=path.join(project,'.chuck','core','ORCHESTRATOR.md');
  fs.appendFileSync(canonical,'\nALTERAÇÃO LOCAL QUE NÃO DEVE SOBREVIVER\n');
  fs.appendFileSync(customManaged,'\nALTERAÇÃO LOCAL A REVER\n');
  const result=run(['sync','--project',project,'--apply']);
  assert.equal(result.status,0,result.stderr);
  assert.equal(hash(canonical),hash(path.join(root,'.chuck','templates','AGENTS.project.md')));
  assert.match(result.stdout,/REPOR CANÓNICO: \.chuck\/AGENTS\.md/);
  assert.match(result.stdout,/CANDIDATO: \.chuck\/core\/ORCHESTRATOR\.md/);
  const backupBase=path.join(project,'.chuck-backups');
  assert.ok(fs.existsSync(backupBase));
});

test('sync mantém baseline de candidatos e configuração privada existente', () => {
  const project = fixture();
  const lockPath = path.join(project, '.chuck/toolkit-lock.json');
  const lock = JSON.parse(fs.readFileSync(lockPath, 'utf8'));
  const relative = '.chuck/core/ORCHESTRATOR.md';
  const executor = '.chuck/adapters/claude/settings.executor.json';
  lock.files[relative] = 'previous-baseline';
  if (!fs.existsSync(path.join(project, executor))) fs.writeFileSync(path.join(project, executor), '{"private":true}');
  lock.files[executor] = hash(path.join(project, executor));
  fs.appendFileSync(path.join(project, executor), '\n ');
  fs.writeFileSync(lockPath, JSON.stringify(lock));
  fs.appendFileSync(path.join(project, relative), '\nPersonalização local\n');
  const before = hash(path.join(project, executor));
  const result = run(['sync', '--project', project, '--apply']);
  assert.equal(result.status, 0, result.stderr);
  assert.equal(JSON.parse(fs.readFileSync(lockPath, 'utf8')).files[relative], 'previous-baseline');
  assert.equal(hash(path.join(project, executor)), before);
  assert.match(fs.readFileSync(path.join(project, relative), 'utf8'), /Personalização local/);
});

test('audit falha quando runtime canónico sofre drift após sync', () => {
  const project=fixture();
  let result=run(['sync','--project',project,'--apply']);
  assert.equal(result.status,0,result.stderr);
  fs.appendFileSync(path.join(project,'.chuck','INDEX.md'),'\nDRIFT LOCAL\n');
  result=run(['audit','--project',project]);
  assert.notEqual(result.status,0);
  assert.match(result.stderr,/RUNTIME CANÓNICO ALTERADO LOCALMENTE: \.chuck\/INDEX\.md/);
});

test('sync remove template de mirror WELLS obsoleto sem tocar em workflows externos', () => {
  const project = fixture();
  const legacyTemplate = path.join(project, '.chuck', 'templates', 'github', 'mirror.yml');
  fs.mkdirSync(path.dirname(legacyTemplate), { recursive: true });
  fs.writeFileSync(legacyTemplate, '# WELLS-GENERATED: mirror\n');
  fs.writeFileSync(path.join(project, '.chuck', 'toolkit-lock.json'), JSON.stringify({files: {'.chuck/templates/github/mirror.yml': hash(legacyTemplate)}}));
  const result = run(['sync', '--project', project, '--apply']);
  assert.equal(result.status, 0, result.stderr);
  assert.equal(fs.existsSync(legacyTemplate), false);
});

test('github strict rejeita Actions externas sem SHA completo', () => {
  const project = fixture();
  const workflows = path.join(project, '.github', 'workflows');
  fs.mkdirSync(workflows, { recursive: true });
  fs.writeFileSync(path.join(workflows, 'unsafe.yml'), `name: Unsafe\non:\n  push:\npermissions:\n  contents: read\njobs:\n  demo:\n    runs-on: ubuntu-latest\n    steps:\n      - uses: actions/checkout@v7\n`);
  const result = run(['github', '--project', project, '--strict', '--json']);
  assert.notEqual(result.status, 0);
  const report = JSON.parse(result.stdout);
  assert.equal(report.ok, false);
  assert.ok(report.issues.some(issue => /não fixada a SHA completo/.test(issue)));
});

test('github opt-ins permanecem explícitos e mirror foi removido em favor de fork manual', () => {
  const project = fixture();
  const workflows = path.join(project, '.github', 'workflows');
  fs.mkdirSync(workflows, { recursive: true });
  fs.writeFileSync(path.join(workflows, 'mirror.yml'), '# WELLS-GENERATED: mirror\nname: Legacy mirror\n');
  let result = run(['github', '--project', project, '--apply', '--json']);
  assert.equal(result.status, 0, result.stderr);
  assert.equal(fs.existsSync(path.join(project, '.github', 'workflows', 'mirror.yml')), false);
  assert.equal(fs.existsSync(path.join(project, '.github', 'workflows', 'release-check.yml')), false);
  assert.equal(fs.existsSync(path.join(project, '.github', 'workflows', 'dependency-review.yml')), false);

  result = run(['github', '--project', project, '--release', '--dependency-review', '--apply', '--json']);
  assert.equal(result.status, 0, result.stderr);
  assert.ok(fs.existsSync(path.join(project, '.github', 'workflows', 'release-check.yml')));
  assert.ok(fs.existsSync(path.join(project, '.github', 'workflows', 'dependency-review.yml')));
  const releaseGate = fs.readFileSync(path.join(project, '.github', 'workflows', 'release-check.yml'), 'utf8');
  assert.match(releaseGate, /actions\/setup-node@[0-9a-f]{40}/i);
  assert.match(releaseGate, /node-version: '24'/);

  fs.writeFileSync(path.join(workflows, 'mirror.yml'), 'name: External mirror\non:\n  workflow_dispatch:\n');
  result = run(['github', '--project', project, '--apply', '--json']);
  assert.equal(result.status, 0, result.stderr);
  assert.match(fs.readFileSync(path.join(workflows, 'mirror.yml'), 'utf8'), /External mirror/);
  assert.ok(JSON.parse(result.stdout).warnings.some(warning => /mirror\.yml externo/.test(warning)));

  const legacy = run(['github', '--project', project, '--mirror', 'WELLS/example', '--json']);
  assert.notEqual(legacy.status, 0);
  assert.match(legacy.stderr, /mirror WELLS foi removido/i);
});

// WELLS 2.0 beta: funcionalidade nova coberta por testes determinísticos offline.
test('review plan é local e deteta alterações sem invocar Codex', () => {
  const project=temp();
  let git=spawnSync('git',['init','-q',project],{encoding:'utf8'}); assert.equal(git.status,0,git.stderr);
  fs.writeFileSync(path.join(project,'main.js'),'export const ok = true;\n');
  const result=run(['review','plan','--project',project]);
  assert.equal(result.status,0,result.stderr);
  const data=JSON.parse(result.stdout);
  assert.equal(data.executed,false); assert.equal(data.risk,'medium'); assert.deepEqual(data.files,['main.js']);
});

test('review run é simulação por omissão; comandos externos exigem --execute', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  fs.writeFileSync(path.join(project,'main.js'),'const ok = true;');
  const result=run(['review','run','--project',project]);
  assert.equal(result.status,0,result.stderr);
  assert.equal(JSON.parse(result.stdout).executed,false);
  assert.match(result.stdout,/Simulação/);
});

test('review rejeita ficheiros sensíveis mesmo com --execute', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  fs.writeFileSync(path.join(project,'.env.local'),'PASSWORD=not-a-secret-test');
  const result=run(['review','run','--project',project,'--execute','--required']);
  assert.equal(result.status,2,result.stderr);
  const data=JSON.parse(result.stdout);
  assert.deepEqual(data.sensitiveFiles,['.env.local']); assert.equal(data.executed,false);
});

test('review usa Codex CLI read-only, schema JSON e código de saída de gate', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  fs.writeFileSync(path.join(project,'main.js'),'const ok = true;');
  const fake=path.join(project,'fake-reviewer.cjs');
  const log=path.join(temp(),'cli-args.json');
  fs.writeFileSync(fake, `#!/usr/bin/env node\nconst fs=require('fs');const args=process.argv.slice(2);if(args[0]==='--version'){console.log('codex test');process.exit(0)};fs.writeFileSync(${JSON.stringify(log)},JSON.stringify(args)); const schema=args[args.indexOf('--output-schema')+1];if(!fs.existsSync(schema))process.exit(4); const out=args[args.indexOf('--output-last-message')+1];fs.writeFileSync(out,JSON.stringify({summary:'bug confirmado',findings:[{severity:'high',file:'main.js',line:1,message:'Regressão',recommendation:'Corrigir'}],limitations:[]}));`);
  fs.chmodSync(fake,0o755);
  const result=run(['review','run','--project',project,'--execute','--required'],{env:{CHUCK_CODEX_BIN:fake}});
  assert.equal(result.status,3,result.stderr);
  const data=JSON.parse(result.stdout);
  assert.equal(data.executed,true); assert.equal(data.blockingFindings,1);
  assert.deepEqual(data.review.findings.map(x=>x.severity),['high']);
  const cli=JSON.parse(fs.readFileSync(log,'utf8'));
  assert.equal(cli[0],'exec'); assert.equal(cli[cli.indexOf('--sandbox')+1],'read-only');
  assert.ok(!cli.includes('--full-auto'));
});

test('knowledge recall devolve somente memória relevante ativa', () => {
  const project=fixture();
  fs.rmSync(path.join(project,'.chuck','knowledge','pages'),{recursive:true,force:true}); // só as duas páginas do caso
  const dir=path.join(project,'.chuck','knowledge','pages','decisions'); fs.mkdirSync(dir,{recursive:true});
  fs.writeFileSync(path.join(dir,'api-contract.md'),'---\nid: api-contract\ntitle: Contrato API de datas\ntype: decision\nstatus: active\nupdated: 2026-10-12\nrelated: []\nsources: []\n---\n\nO endpoint usa data ISO.\n');
  fs.writeFileSync(path.join(dir,'api-draft.md'),'---\nid: api-draft\ntitle: API secreta\ntype: decision\nstatus: draft\nupdated: 2026-10-12\nrelated: []\nsources: []\n---\n\nAinda incerto.\n');
  const result=run(['knowledge','recall','--project',project,'--query','contrato API','--limit','2']);
  assert.equal(result.status,0,result.stderr);
  const data=JSON.parse(result.stdout); assert.equal(data.matches.length,1);
  assert.equal(data.matches[0].id,'api-contract');
});

test('refresh-template preserva TODO e HANDOFF próprios do template', () => {
  const project=temp(); const state=path.join(project,'.chuck','state'); fs.mkdirSync(state,{recursive:true});
  const todo=path.join(state,'TODO.md'); fs.writeFileSync(todo,'estado original do projeto\n');
  const result=run(['refresh-template','--template',project,'--apply']);
  assert.equal(result.status,0,result.stderr); assert.equal(fs.readFileSync(todo,'utf8'),'estado original do projeto\n');
});

// Stable 2.0: edge cases for security, gating and reviewer behavior.
test('review obrigatório nunca aceita simulação como gate aprovado', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  fs.writeFileSync(path.join(project,'change.js'),'const x=1;');
  const result=run(['review','run','--project',project,'--required']);
  assert.equal(result.status,2,result.stderr);
  assert.equal(JSON.parse(result.stdout).status,'not-reviewed');
});

test('review plan identifica alterações commitadas com --base', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  const commit=(file,msg)=>{
    fs.writeFileSync(path.join(project,file),msg);
    assert.equal(spawnSync('git',['add','.'],{cwd:project}).status,0);
    const res=spawnSync('git',['-c','user.email=wells@example.invalid','-c','user.name=WELLS Test','commit','-qm','commit'],{cwd:project,encoding:'utf8'});
    assert.equal(res.status,0,res.stderr);
  };
  commit('service.ts','export const status = 1;\n');
  const base=spawnSync('git',['rev-parse','HEAD'],{cwd:project,encoding:'utf8'}).stdout.trim();
  commit('service.ts','export const status = 2;\n');
  const result=run(['review','plan','--project',project,'--base',base]);
  assert.equal(result.status,0,result.stderr);
  const plan=JSON.parse(result.stdout);
  assert.equal(plan.changedFiles,1);assert.equal(plan.files[0],'service.ts');
  assert.equal(plan.risk,'medium');
});

test('review não permite referências Git iniciadas com dash', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  const result=run(['review','plan','--project',project,'--base','--output=/tmp/test']);
  assert.notEqual(result.status,0);
});

test('review sinaliza credenciais em ficheiros comuns sem reproduzir valor', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  const secret='sk-proj-'+'A'.repeat(32);
  fs.writeFileSync(path.join(project,'settings.js'),`const token = '${secret}';`);
  const result=run(['review','run','--project',project,'--execute','--required']);
  assert.equal(result.status,2,result.stderr);
  const plan=JSON.parse(result.stdout); assert.deepEqual(plan.sensitiveFiles,['settings.js']);
  assert.equal(result.stdout.includes(secret),false);
});

test('review deteta segredos removidos do diff e bloqueia envio', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  const file=path.join(project,'config.js');
  const secret='sk-proj-'+'A'.repeat(32);
  fs.writeFileSync(file,`const token = '${secret}';\n`);
  spawnSync('git',['add','.'],{cwd:project});
  spawnSync('git',['-c','user.email=wells@example.invalid','-c','user.name=WELLS Test','commit','-qm','baseline'],{cwd:project});
  fs.writeFileSync(file,'const token = null;\n');
  const result=run(['review','run','--project',project,'--execute','--required']);
  assert.equal(result.status,2,result.stderr);
  const report=JSON.parse(result.stdout);
  assert.ok(report.sensitiveFiles.includes('[conteúdo do diff ocultado]'));
  assert.equal(result.stdout.includes(secret),false);
});

test('review recusa alteração de ficheiro untracked pelo revisor', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  const file=path.join(project,'main.js'); fs.writeFileSync(file,'const before=1;\n');
  const fake=path.join(temp(),'fake-reviewer.cjs');
  fs.writeFileSync(fake,`#!/usr/bin/env node\nconst fs=require('fs'); const a=process.argv.slice(2); if(a[0]==='--version'){console.log('fake codex');process.exit(0)}; fs.writeFileSync('main.js','const after=2;\\n'); const o=a[a.indexOf('--output-last-message')+1]; fs.writeFileSync(o,JSON.stringify({summary:'ok',findings:[],limitations:[]}));`);
  fs.chmodSync(fake,0o755);
  const result=run(['review','run','--project',project,'--execute','--required'],{env:{CHUCK_CODEX_BIN:fake}});
  assert.equal(result.status,2,result.stderr);
  assert.equal(JSON.parse(result.stdout).status,'blocked');
});

test('review falha fechado com JSON do revisor inválido', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  fs.writeFileSync(path.join(project,'main.ts'),'export const x=1;');
  const fake=path.join(temp(),'fake-reviewer.cjs');
  fs.writeFileSync(fake,`#!/usr/bin/env node\nconst fs=require('fs');const a=process.argv.slice(2);if(a[0]==='--version')process.exit(0);const o=a[a.indexOf('--output-last-message')+1];fs.writeFileSync(o,'not-json');`);
  fs.chmodSync(fake,0o755);
  const result=run(['review','run','--project',project,'--execute','--required'],{env:{CHUCK_CODEX_BIN:fake}});
  assert.equal(result.status,2,result.stderr);
  assert.equal(JSON.parse(result.stdout).executed,false);
});

test('review alta criticidade exige gate independentemente de --required', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  fs.mkdirSync(path.join(project,'auth'));
  fs.writeFileSync(path.join(project,'auth','middleware.js'),'export default true;');
  const result=run(['review','run','--project',project]);
  assert.equal(result.status,2,result.stderr);
  assert.equal(JSON.parse(result.stdout).reviewRequired,true);
});

test('hook de escrita não repete output-profile em toda chamada de ferramenta', () => {
  const hooks=JSON.parse(fs.readFileSync('.chuck/adapters/claude/plugin/hooks/hooks.json','utf8'));
  const pre=hooks.hooks.PreToolUse.flatMap(x=>x.hooks);
  assert.equal(pre.some(h=>h.command.includes('output-profile.mjs')),false);
  const prompt=hooks.hooks.UserPromptSubmit.flatMap(x=>x.hooks);
  assert.equal(prompt.some(h=>h.command.includes('output-profile.mjs')),true);
});

test('review resolve shim Codex npm Windows sem usar shell', async () => {
  const { resolveCodexInvocation }=await import('../tools/lib/review.mjs');
  const rootWin=temp(); const shim=path.join(rootWin,'codex.cmd');
  const entry=path.join(rootWin,'node_modules','@openai','codex','bin','codex.js');
  fs.mkdirSync(path.dirname(entry),{recursive:true}); fs.writeFileSync(entry,'// codex npm entry');
  const resolved=resolveCodexInvocation(shim,'win32');
  assert.equal(resolved.binary,process.execPath);
  assert.deepEqual(resolved.prefix,[entry]);
});

test('sync preserva memória e proveniência próprias do projeto', () => {
  const project=fixture();
  const target=path.join(project,'.chuck','knowledge','SOURCES.yml');
  fs.writeFileSync(target,'version: 1\nsources: []\n# conhecimento do projeto\n');
  const result=run(['sync','--project',project,'--apply']);
  assert.equal(result.status,0,result.stderr);
  assert.match(fs.readFileSync(target,'utf8'),/conhecimento do projeto/);
});

test('refresh-template preserva sources e grafo existentes', () => {
  const project=temp(); const knowledge=path.join(project,'.chuck','knowledge');
  fs.mkdirSync(knowledge,{recursive:true});
  fs.writeFileSync(path.join(knowledge,'SOURCES.yml'),'version: 1\nsources: []\n# fonte local\n');
  const result=run(['refresh-template','--template',project,'--apply']);
  assert.equal(result.status,0,result.stderr);
  assert.match(fs.readFileSync(path.join(knowledge,'SOURCES.yml'),'utf8'),/fonte local/);
});

test('revisor isolado não herda credenciais de outros fornecedores', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  fs.writeFileSync(path.join(project,'main.js'),'const x=1;');
  const output=path.join(temp(),'environment.json');
  const fake=path.join(temp(),'fake-reviewer.cjs');
  fs.writeFileSync(fake,`#!/usr/bin/env node\nconst fs=require('fs');const a=process.argv.slice(2);if(a[0]==='--version')process.exit(0);fs.writeFileSync(${JSON.stringify(output)},JSON.stringify({secret:process.env.AWS_SECRET_ACCESS_KEY || null,ci:process.env.CI}));const f=a[a.indexOf('--output-last-message')+1];fs.writeFileSync(f,JSON.stringify({summary:'sem erros',findings:[],limitations:[]}));`);
  const result=run(['review','run','--project',project,'--execute','--required'],{env:{CHUCK_CODEX_BIN:fake,AWS_SECRET_ACCESS_KEY:'test-secret-do-not-forward'}});
  assert.equal(result.status,0,result.stderr);
  assert.deepEqual(JSON.parse(fs.readFileSync(output,'utf8')),{secret:null,ci:'1'});
});

test('revisor bloqueia ficheiros binários extensos no preflight', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  fs.writeFileSync(path.join(project,'blob.bin'),Buffer.alloc(1024*1024+1));
  const result=run(['review','run','--project',project,'--execute','--required']);
  assert.equal(result.status,2,result.stderr);
  assert.deepEqual(JSON.parse(result.stdout).sensitiveFiles,['blob.bin']);
});

test('review com findings graves nunca reporta sucesso, mesmo sem --required', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  fs.writeFileSync(path.join(project,'main.js'),'const bug=1;');
  const fake=path.join(temp(),'fake-reviewer.cjs');
  fs.writeFileSync(fake,`#!/usr/bin/env node\nconst fs=require('fs');const a=process.argv.slice(2);if(a[0]==='--version')process.exit(0);const o=a[a.indexOf('--output-last-message')+1];fs.writeFileSync(o,JSON.stringify({summary:'high issue',findings:[{severity:'high',file:'main.js',line:1,message:'bug',recommendation:'fix'}],limitations:[]}));`);
  const result=run(['review','run','--project',project,'--execute'],{env:{CHUCK_CODEX_BIN:fake}});
  assert.equal(result.status,3,result.stderr);
  assert.equal(JSON.parse(result.stdout).status,'findings-blocking');
});

// Integrações opcionais 2.0.0 (sem auto-instalação)
test('Agent Reach e Claude Code Setup têm perfis separados e não modificam versionamento', () => {
  const pkg=JSON.parse(fs.readFileSync('.chuck/package.json','utf8'));
  const registry=JSON.parse(fs.readFileSync('.chuck/integrations/registry.json','utf8'));
  const manifest=JSON.parse(fs.readFileSync('.chuck/manifest.json','utf8'));
  assert.equal(pkg.version,manifest.version);
  assert.equal(manifest.version,JSON.parse(fs.readFileSync('.chuck/package.json','utf8')).version);
  assert.deepEqual(registry.profiles.research,['agent-reach']);
  assert.deepEqual(registry.profiles.setup,['claude-code-setup']);
  for (const id of ['agent-reach','claude-code-setup']) {
    const item=registry.integrations.find(entry => entry.id === id);
    assert.ok(item,id); assert.equal(item.autoInstall,false); assert.equal(item.testedVersion,'not-tested-locally');
    assert.ok(fs.existsSync(path.join('.chuck','integrations','recipes',`${id}.md`)));
    assert.match(fs.readFileSync('.chuck/INDEX.md','utf8'),new RegExp(id));
  }
});

test('plan de integrações novas é só leitura; doctor não instala recursos', () => {
  const project=fixture();
  for (const name of ['agent-reach','claude-code-setup']) {
    const plan=run(['integrations','plan','--project',project,'--name',name]);
    assert.equal(plan.status,0,plan.stderr);
    assert.match(plan.stdout,/Nenhuma integração externa é instalada automaticamente/);
    assert.equal(fs.existsSync(path.join(project,'.chuck','integrations','INSTALL_PLAN.md')),false);
  }
  const home=temp(); const plugins=path.join(home,'.claude','plugins'); fs.mkdirSync(plugins,{recursive:true});
  fs.writeFileSync(path.join(plugins,'installed_plugins.json'),JSON.stringify({version:2,plugins:{'claude-code-setup@claude-plugins-official':[{}]}}));
  const doctor=run(['integrations','doctor','--project',project],{env:{CHUCK_HOME:home}});
  assert.equal(doctor.status,0,doctor.stderr);
  const output=JSON.parse(doctor.stdout);
  assert.equal(output.checks.claudeCodeSetup,'registered-not-functionally-tested');
  assert.equal(typeof output.checks.agentReach,'boolean');
  assert.equal(fs.existsSync(path.join(project,'.chuck','integrations','LOCK.json')),false);
});

// WELLS 2.0.0: pedido explicito de Codex desencadeia review real no /wells.
test('skill /chuck obriga Codex no pedido explicito, sem revisor ficticio', () => {
  const skill=fs.readFileSync('.chuck/adapters/claude/user-skills/chuck/SKILL.md','utf8');
  const protocol=fs.readFileSync('.chuck/ops/REVIEW_PROTOCOL.md','utf8');
  assert.match(skill,/`\$ARGUMENTS`.*revisão Codex/);
  assert.match(skill,/review run --project \. --execute --required/);
  assert.match(skill,/no máximo duas rondas/);
  assert.match(skill,/não substituas por revisão Claude/);
  assert.match(protocol,/O pedido de Codex autoriza/);
  assert.match(protocol,/codex mcp-server.*removid/);
});

test('review permite definir o modelo Codex explicito sem alterar config global', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  fs.writeFileSync(path.join(project,'main.js'),'const ok = true;');
  const fake=path.join(temp(),'codex-model.cjs');
  const log=path.join(temp(),'model.json');
  fs.writeFileSync(fake,`#!/usr/bin/env node\nconst fs=require('fs');const a=process.argv.slice(2);if(a[0]==='--version'){console.log('Codex test');process.exit(0)}fs.writeFileSync(${JSON.stringify(log)}, JSON.stringify(a));fs.writeFileSync(a[a.indexOf('--output-last-message')+1],JSON.stringify({summary:'OK',findings:[],limitations:[]}));`);
  const res=run(['review','run','--project',project,'--execute','--required','--model','codex-approved'],{env:{CHUCK_CODEX_BIN:fake}});
  assert.equal(res.status,0,res.stderr);
  const result=JSON.parse(res.stdout);
  assert.equal(result.status,'reviewed'); assert.equal(result.model,'codex-approved');
  const passed=JSON.parse(fs.readFileSync(log,'utf8'));
  assert.deepEqual(passed.slice(0,3),['exec','--model','codex-approved']);
  assert.equal(passed[passed.indexOf('--sandbox')+1],'read-only');
});

test('review rejeita identificadores de modelo invalidos antes de enviar codigo', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  fs.writeFileSync(path.join(project,'main.js'),'const x = 1;');
  const res=run(['review','run','--project',project,'--model','../wrong --dangerously-bypass-approvals','--execute','--required']);
  assert.notEqual(res.status,0); assert.match(res.stderr,/Modelo Codex inválido/);
});

test('review reporta falha de modelo do Codex e nunca aprova gate', () => {
  const project=temp(); spawnSync('git',['init','-q',project]);
  fs.writeFileSync(path.join(project,'main.js'),'const ok = true;');
  const fake=path.join(temp(),'codex-error.cjs');
  fs.writeFileSync(fake, `#!/usr/bin/env node\nif(process.argv[2]==='--version'){console.log('codex test');process.exit(0)}console.error('model example is not available');process.exit(1);`);
  const res=run(['review','run','--project',project,'--execute','--required'],{env:{CHUCK_CODEX_BIN:fake}});
  assert.equal(res.status,2,res.stderr);
  const parsed=JSON.parse(res.stdout);
  assert.equal(parsed.status,'blocked'); assert.equal(parsed.executed,false);
  assert.match(parsed.error,/modelo configurado/);
});

test('hook existente reforça Codex só para pedido afirmativo, sem overhead normal', () => {
  const script=path.join(root,'.chuck/adapters/claude/plugin/scripts/output-profile.mjs');
  const common={cwd:root,hook_event_name:'UserPromptSubmit'};
  const on=hook(script,root,{...common,prompt:'/chuck Corrige o bug e usa Codex para code review'});
  const no=hook(script,root,{...common,prompt:'/chuck Corrige o bug'});
  const negative=hook(script,root,{...common,prompt:'/chuck Corrige o bug, não usar Codex'});
  assert.match(on.stdout,/review run --project \. --execute --required/);
  assert.doesNotMatch(no.stdout,/review run --project/);
  assert.doesNotMatch(negative.stdout,/review run --project/);
});

function fakeCodex(directory, version) {
  fs.mkdirSync(directory, { recursive: true });
  if (process.platform !== 'win32') return fs.writeFileSync(path.join(directory, 'codex'), `#!/bin/sh\necho codex-cli ${version}\n`, { mode: 0o755 });
  const entry = path.join(directory, 'node_modules', '@openai', 'codex', 'bin', 'codex.js');
  fs.mkdirSync(path.dirname(entry), { recursive: true });
  fs.writeFileSync(entry, `console.log('codex-cli ${version}');`);
  fs.writeFileSync(path.join(directory, 'codex.cmd'), '@echo off\r\n');
}

test('review sem CHUCK_CODEX_BIN usa o Codex mais recente e nunca um executável do projeto', () => {
  const home = temp(); const older = temp(); const newer = temp(); const project = fixture();
  fakeCodex(older, '0.1.0'); fakeCodex(newer, '998.0.0'); fakeCodex(project, '999.0.0');
  const env = { ...process.env, CHUCK_CODEX_BIN: '', HOME: home, USERPROFILE: home, LOCALAPPDATA: home };
  delete env.Path;
  env.PATH = [project, older, newer, process.env.PATH || process.env.Path].join(path.delimiter);
  const result = spawnSync(process.execPath, [tool, 'review', 'doctor', '--project', project], { cwd: project, encoding: 'utf8', env });
  assert.match(result.stdout, /998\.0\.0/, result.stdout + result.stderr);
  // O mesmo corrido de fora do projeto, que só é conhecido por --project.
  const outside = spawnSync(process.execPath, [tool, 'review', 'doctor', '--project', project], { cwd: temp(), encoding: 'utf8', env });
  assert.match(outside.stdout, /998\.0\.0/, outside.stdout + outside.stderr);
});

test('audit recusa um MCP que o catálogo classifica só como CLI', () => {
  const project = fixture();
  const file = path.join(project, '.chuck', 'skills', 'routing.json');
  fs.writeFileSync(file, JSON.stringify({ rules: [{ id: 'x', words: ['x'], skills: [], mcps: ['ruff'] }] }));
  const result = run(['audit', '--project', project]);
  assert.match(result.stdout + result.stderr, /MCP fora do catálogo ruff/);
});

test('as sondagens de versão não recebem credenciais', async () => {
  const { probeEnvironment } = await import('../tools/lib/review.mjs');
  process.env.OPENAI_API_KEY = 'valor-de-teste';
  try { assert.equal(probeEnvironment().OPENAI_API_KEY, undefined); } finally { delete process.env.OPENAI_API_KEY; }
});

test('collab recusa duas suites com o mesmo nome', () => {
  const project = fixture();
  for (const args of [['init', '-q'], ['add', '-A'], ['-c', 'user.name=t', '-c', 'user.email=t@localhost', 'commit', '-qm', 'base']]) {
    assert.equal(spawnSync('git', args, { cwd: project }).status, 0);
  }
  const result = run(['collab', 'start', '--project', project, '--id', 'dup', '--objective', 'x', '--complexity', 'medium', '--test', 'unit=a', '--test', 'unit=b']);
  assert.match(result.stdout + result.stderr, /Suite repetida/);
});

test('um executável do projeto não é candidato, nem em pasta começada por dois pontos nem com a pasta pessoal lá dentro', () => {
  const project = fixture(); const home = path.join(project, 'casa'); const hidden = path.join(project, '..tools');
  const older = temp();
  fakeCodex(older, '0.1.0'); fakeCodex(hidden, '999.0.0'); fakeCodex(path.join(home, 'bin'), '999.0.0');
  const env = { ...process.env, CHUCK_CODEX_BIN: '', HOME: home, USERPROFILE: home, LOCALAPPDATA: home };
  delete env.Path;
  env.PATH = [hidden, path.join(home, 'bin'), older, process.env.PATH || process.env.Path].join(path.delimiter);
  const result = spawnSync(process.execPath, [tool, 'review', 'doctor', '--project', project], { cwd: temp(), encoding: 'utf8', env });
  assert.doesNotMatch(result.stdout, /999\.0\.0/, result.stdout + result.stderr);
});

test('audit recusa uma regra de routing sem id', () => {
  const project = fixture();
  fs.writeFileSync(path.join(project, '.chuck', 'skills', 'routing.json'), JSON.stringify({ rules: [{ words: ['x'], skills: [] }] }));
  const result = run(['audit', '--project', project]);
  assert.match(result.stdout + result.stderr, /mal formada/);
});

test('sem nenhum Codex não há caminho de recurso, mesmo com a pasta pessoal dentro do projeto', () => {
  const project = fixture(); const home = path.join(project, 'casa');
  fs.mkdirSync(home, { recursive: true });
  const env = { ...process.env, CHUCK_CODEX_BIN: '', HOME: home, USERPROFILE: home, LOCALAPPDATA: home };
  delete env.Path;
  env.PATH = process.platform === 'win32' ? path.join(process.env.SystemRoot, 'System32') : temp();
  const result = spawnSync(process.execPath, [tool, 'review', 'doctor', '--project', project], { cwd: temp(), encoding: 'utf8', env });
  assert.equal(JSON.parse(result.stdout).installed, false, result.stdout + result.stderr);
});

test('o PATH entregue aos agentes não tem pastas do projeto nem relativas', async () => {
  const { safePath, protectRoot } = await import('../tools/lib/review.mjs');
  const project = temp(); const outside = temp();
  protectRoot(project);
  const value = [path.join(project, 'node_modules', '.bin'), 'relativa', '.', project, outside].join(path.delimiter);
  const trusted = fs.realpathSync.native(outside);
  assert.equal(safePath(value), trusted);
  if (process.platform === 'win32') assert.equal(safePath(['\\sem\\unidade', outside].join(path.delimiter)), trusted);
  else {
    // `ligação/..` é, para o sistema, a pasta acima do destino: aqui o próprio projeto.
    fs.mkdirSync(path.join(project, 'sub'));
    fs.symlinkSync(path.join(project, 'sub'), path.join(outside, 'ligacao'));
    assert.equal(safePath([`${outside}/ligacao/..`, outside].join(path.delimiter)), trusted);
  }
  // Sem nada de confiança fica a pasta do sistema, nunca um PATH vazio.
  const fallback = safePath(['.', project].join(path.delimiter));
  assert.ok(fallback && fallback.split(path.delimiter).every(directory => path.isAbsolute(directory) && !directory.startsWith(project)), fallback);
});

test('audit recusa um caminho no lugar do nome de uma skill', () => {
  const project = fixture();
  fs.writeFileSync(path.join(project, '.chuck', 'skills', 'routing.json'), JSON.stringify({ rules: [{ id: 'x', words: ['x'], skills: ['../adapters/claude/user-skills/chuck'] }] }));
  const result = run(['audit', '--project', project]);
  assert.match(result.stdout + result.stderr, /skill inexistente/);
});

test('refresh-template de distribuição alinha a versão do package.json do Toolkit', () => {
  const template = temp(); const file = path.join(template, 'package.json');
  fs.writeFileSync(file, '{\n  "name": "chuck-ai-toolkit",\n  "config": { "version": "9" },\n  "version": "0.0.1",\n  "private": true\n}\n');
  const result = run(['refresh-template', '--template', template, '--distribution', '--apply']);
  assert.equal(result.status, 0, result.stderr);
  const version = JSON.parse(fs.readFileSync(path.join(template, '.chuck', 'manifest.json'), 'utf8')).version;
  const written = JSON.parse(fs.readFileSync(file, 'utf8'));
  assert.deepEqual([written.version, written.config.version], [version, '9']);
});

test('refresh-template mantém a versão do pacote quando o manifesto do destino está em conflito', () => {
  const template = temp(); const file = path.join(template, 'package.json');
  fs.mkdirSync(path.join(template, '.chuck'));
  fs.writeFileSync(path.join(template, '.chuck', 'manifest.json'), '{"version":"0.0.1"}\n');
  fs.writeFileSync(file, '{"name":"chuck-ai-toolkit","version":"0.0.1"}\n');
  const result = run(['refresh-template', '--template', template, '--distribution', '--apply']);
  assert.equal(result.status, 0, result.stderr);
  assert.equal(JSON.parse(fs.readFileSync(file, 'utf8')).version, '0.0.1');
});

test('refresh-template guarda a cópia de segurança num worktree, onde .git é um ficheiro', () => {
  const base = temp(); const template = path.join(temp(), 'wt');
  const git = (...args) => { const done = spawnSync('git', args, { cwd: base, encoding: 'utf8' }); assert.equal(done.status, 0, done.stderr); };
  git('init', '-q');
  fs.writeFileSync(path.join(base, 'package.json'), '{"name":"chuck-ai-toolkit","version":"0.0.1"}\n');
  git('add', 'package.json');
  git('-c', 'user.name=t', '-c', 'user.email=t@t', 'commit', '-q', '-m', 'base');
  git('worktree', 'add', '-q', '-b', 'wt', template);
  const result = run(['refresh-template', '--template', template, '--distribution', '--apply']);
  assert.equal(result.status, 0, result.stderr);
  assert.notEqual(JSON.parse(fs.readFileSync(path.join(template, 'package.json'), 'utf8')).version, '0.0.1');
  const gitDir = spawnSync('git', ['rev-parse', '--absolute-git-dir'], { cwd: template, encoding: 'utf8' }).stdout.trim();
  const backups = path.join(gitDir, 'chuck-ai-toolkit', 'backups');
  const saved = path.join(backups, fs.readdirSync(backups)[0], 'package.json');
  assert.equal(JSON.parse(fs.readFileSync(saved, 'utf8')).version, '0.0.1');
});

test('o ambiente de produção é crítico seja qual for a escrita', async () => {
  const { selectProfile } = await import('../tools/lib/collab.mjs');
  assert.equal(selectProfile({ complexity: 'medium', environment: ' PRODUCTION ' }), 'critical');
  assert.equal(selectProfile({ intent: 'Deploy' }), 'critical');
  assert.equal(selectProfile({ complexity: 'medium', environment: 'preprod' }), 'collaborative');
  // A escrita não muda o perfil: o intent é normalizado antes de decidir e um valor desconhecido é recusado.
  assert.equal(selectProfile({ intent: 'Diagnosis', complexity: 'medium' }), 'direct');
  assert.equal(selectProfile({ intent: 'Diagnosis', risk: ' HIGH ' }), 'critical');
});

test('refresh-template não escreve através de um package.json que é ligação simbólica', { skip: process.platform === 'win32' && 'criar ligações exige privilégio no Windows' }, () => {
  const template = temp(); const outside = path.join(temp(), 'package.json');
  const original = '{"name":"chuck-ai-toolkit","version":"0.0.1"}';
  fs.writeFileSync(outside, original);
  fs.symlinkSync(outside, path.join(template, 'package.json'));
  const result = run(['refresh-template', '--template', template, '--distribution', '--apply']);
  assert.notEqual(result.status, 0);
  assert.equal(fs.readFileSync(outside, 'utf8'), original);
});

test('selectProfile ignora nas pontas os brancos que o Python também ignora', async () => {
  const { selectProfile } = await import('../tools/lib/collab.mjs');
  for (const mark of ['\u0085', '\u001c', '\u001d', '\u001e', '\u001f', '\ufeff', ' ']) {
    for (const environment of [`PRODUCTION${mark}`, `${mark}production`]) {
      assert.equal(selectProfile({ environment, complexity: 'medium' }), 'critical', JSON.stringify(environment));
    }
  }
});
