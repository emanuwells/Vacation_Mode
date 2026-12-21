import fs from 'node:fs';
import path from 'node:path';
import { spawnSync } from 'node:child_process';

const recommendation = 'Confirma entrypoints, referências dinâmicas e consumidores antes de remover.';

function finding(project, file, line, category, evidence) {
  const relative = path.relative(project, path.resolve(project, file)).replaceAll('\\', '/');
  return { file: relative, line: Number.isInteger(line) ? line : null, category, evidence, recommendation };
}

export function parseFindings(tool, output, project) {
  if (tool === 'ruff') {
    return JSON.parse(output).map(item => finding(project, item.filename, item.location.row, item.code, item.message));
  }
  if (tool === 'vulture') {
    return output.split(/\r?\n/).filter(Boolean).map(line => {
      const match = /^(.*?):(\d+):\s*(.+)$/.exec(line);
      if (!match) throw new Error('Formato Vulture inesperado.');
      return finding(project, match[1], Number(match[2]), 'dead-code-candidate', match[3]);
    });
  }
  const data = JSON.parse(output);
  if (!Array.isArray(data.files) || !Array.isArray(data.issues)) throw new Error('Formato Knip inesperado.');
  const findings = data.files.map(file => finding(project, file, null, 'unused-file', 'Ficheiro reportado pelo Knip'));
  for (const issue of data.issues) {
    for (const [category, items] of Object.entries(issue)) {
      if (!Array.isArray(items)) continue;
      for (const item of items) {
        findings.push(finding(project, issue.file, item.line, category, item.name || item.symbol || category));
      }
    }
  }
  return findings;
}

export function scanUI(project, directory) {
  const findings = [];
  function visit(file) {
    const stat = fs.lstatSync(file);
    if (stat.isSymbolicLink()) return;
    if (stat.isDirectory()) {
      for (const entry of fs.readdirSync(file)) {
        if (entry.startsWith('.') || ['node_modules', 'dist', 'build', 'vendor', 'coverage'].includes(entry)) continue;
        visit(path.join(file, entry));
      }
      return;
    }
    if (!stat.isFile() || stat.size > 1024 * 1024 || !/\.(?:html?|css|scss|tsx|jsx|vue|svelte)$/i.test(file)) return;
    const source = fs.readFileSync(file, 'utf8');
    const candidates = [
      { pattern: /<meta\b(?=[^>]*\bname\s*=\s*['"]viewport['"])[^>]*\b(?:user-scalable\s*=\s*no|maximum-scale\s*=\s*1(?:\.0+)?(?=[\s,'"]))[^>]*>/gi, category: 'viewport-zoom', evidence: 'Viewport limita expansão pelo utilizador.', recommendation: 'Confirma zoom e remova restrições desnecessárias.' },
      { pattern: /\boutline\s*:\s*(?:none|0)(?:\s*!important)?\s*(?=[;}])/gi, category: 'focus-candidate', evidence: 'Regra remove outline.', recommendation: 'Confirma um indicador de foco alternativo visível no teclado.' }
    ];
    for (const rule of candidates) for (const match of source.matchAll(rule.pattern)) {
      findings.push({ ...finding(project, file, source.slice(0, match.index).split('\n').length, rule.category, rule.evidence), recommendation: rule.recommendation });
    }
  }
  visit(directory);
  return findings;
}

export function simplifyCommand(project, args) {
  if (args._?.[0] !== 'scan' || !['ruff', 'vulture', 'knip', 'ui'].includes(args.tool)) {
    throw new Error('Usa simplify scan --tool ruff|vulture|knip|ui [--path pasta] [--python executável] [--report].');
  }
  const tool = args.tool;
  const target = args.path || '.';
  if (typeof target !== 'string' || path.isAbsolute(target) || target.startsWith('-')) throw new Error('Indica um caminho relativo normal.');
  const real = fs.realpathSync(path.resolve(project, target));
  const relative = path.relative(fs.realpathSync(project), real);
  if (relative.startsWith('..') || path.isAbsolute(relative)) throw new Error('Caminho fora do projeto.');
  let executable = args.python || 'python';
  let command;
  let findings;
  if (tool === 'ui') findings = scanUI(project, real);
  if (tool === 'ruff') command = ['-m', 'ruff', 'check', '--select', 'F401,F841', '--output-format', 'json', '--no-cache', target];
  if (tool === 'vulture') command = ['-m', 'vulture', target, '--min-confidence', '80'];
  if (tool === 'knip') {
    executable = process.execPath;
    const manifest = path.join(project, 'node_modules', 'knip', 'package.json');
    if (!fs.existsSync(manifest)) throw new Error('Knip não instalado no projeto. Usa uma versão fixa compatível.');
    const entry = JSON.parse(fs.readFileSync(manifest, 'utf8')).bin;
    const script = typeof entry === 'string' ? entry : entry.knip;
    command = [path.join(path.dirname(manifest), script), '--reporter', 'json'];
  }
  if (tool !== 'ui') {
    const result = spawnSync(executable, command, { cwd: project, encoding: 'utf8', timeout: 120000, maxBuffer: 8 * 1024 * 1024 });
    const allowed = tool === 'vulture' ? [0, 3] : [0, 1];
    if (result.error || !allowed.includes(result.status)) throw new Error(`${tool}: execução incompleta ou ferramenta indisponível (${result.error?.code || result.status}).`);
    if (tool !== 'vulture' && !result.stdout.trim()) throw new Error(`${tool}: não devolveu resultados estruturados; confirma dependências e configuração.`);
    findings = parseFindings(tool, result.stdout, project);
  }
  let report;
  if (args.report) {
    const directory = path.join(project, '.chuck', 'cache', 'simplify');
    fs.mkdirSync(directory, { recursive: true });
    report = path.join(directory, `${tool}-${Date.now()}.json`);
    fs.writeFileSync(report, JSON.stringify(findings, null, 2), { mode: 0o600 });
  }
  console.log(JSON.stringify({ tool, total: findings.length, findings: findings.slice(0, 30), report, truncated: findings.length > 30 }, null, 2));
}
