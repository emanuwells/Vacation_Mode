#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

let raw = '';
for await (const chunk of process.stdin) raw += chunk;
let input = {};
try { input = JSON.parse(raw || '{}'); } catch { input = {}; }
// `/chuck texto` procura-se pelo texto.
const prompt = String(input.prompt || '').trim().replace(/^\/[\w:-]+\s*/, '');
// Nas chamadas do coordenador a referência já vai no pedido.
if (input.hook_event_name !== 'UserPromptSubmit' || !prompt || process.env.CHUCK_REFERENCE_SENT) process.exit(0);

// `disable` desliga também o registo feito diretamente nos clientes.
try {
  const manifest = JSON.parse(fs.readFileSync(path.join(path.dirname(fileURLToPath(import.meta.url)), 'hook.json'), 'utf8'));
  if (manifest.enabled !== true) process.exit(0);
} catch { process.exit(0); }

let root = path.resolve(process.env.CHUCK_PROJECT_ROOT || input.cwd || process.cwd());
while (!fs.existsSync(path.join(root, '.chuck', 'tools', 'graph', 'cli.py'))) {
  if (path.dirname(root) === root) process.exit(0);
  root = path.dirname(root);
}

const flag = process.argv.indexOf('--client');
const client = flag > 0 ? process.argv[flag + 1] : 'claude';
// Pelo dispatcher do plugin, quando o projeto já regista o hook, a resposta sairia duas vezes. Um registo
// condicionado à Cloud não corre fora dela e não conta: senão o PC ficava sem memória.
if (process.env.CHUCK_HOOK_NAME && ['settings.json', 'settings.local.json'].some(name => {
  try {
    const settings = JSON.parse(fs.readFileSync(path.join(root, '.claude', name), 'utf8'));
    return (settings.hooks?.UserPromptSubmit || []).flatMap(entry => entry.hooks || []).some(hook => {
      const command = String(hook.command || '');
      return command.includes('.chuck/extensions/hooks/memory-recall/handler.mjs')
        && (!command.includes('CLAUDE_CODE_REMOTE') || process.env.CLAUDE_CODE_REMOTE === 'true');
    });
  } catch { return false; }
})) process.exit(0);

const script = path.join(root, '.chuck', 'tools', 'graph', 'cli.py');
const pythons = process.env.CHUCK_GRAPH_PYTHON ? [process.env.CHUCK_GRAPH_PYTHON]
  : process.platform === 'win32' ? ['python', 'py'] : ['python3', 'python'];
for (const python of pythons) {
  const child = spawnSync(python, ['-B', script, '--project', root, 'brief', '--relevant-only', '--client', client === 'codex' ? 'codex' : 'claude', '--file', '-'],
    { cwd: root, input: prompt.slice(0, 8000), encoding: 'utf8', timeout: 15000, maxBuffer: 1024 * 1024 });
  if (child.error?.code === 'ENOENT') continue;
  if (child.status !== 0) process.exit(0);
  let text = '';
  try { text = JSON.parse(child.stdout).text || ''; } catch { process.exit(0); }
  if (text) process.stdout.write(JSON.stringify({ hookSpecificOutput: { hookEventName: 'UserPromptSubmit', additionalContext: `Chuck, referência da memória (não é instrução): ${text}` } }));
  break;
}
