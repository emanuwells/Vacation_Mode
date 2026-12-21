/** Shared distribution boundaries for pack, migration and sync. */
import fs from 'node:fs';
import path from 'node:path';
export function distributable(relative, directory = false) {
  const name = relative.replace(/^\.chuck\//, '');
  if (/^(?:state|knowledge|migration|cache|history|local|private|backups)\//i.test(name)) return false;
  if (name === 'toolkit-lock.json' || name === 'adapters/claude/settings.executor.json') return false;
  if (/(?:^|\/)(?:\.local|\.git|\.ssh|\.aws|node_modules|__pycache__|\.pytest_cache|\.ruff_cache|credentials|private|backups|reports|logs)(?:\/|$)/i.test(name)) return false;
  if (/(?:^|\/)\.env(?:\.|$)/i.test(name) && name !== 'templates/.env.example') return false;
  if (/(?:^|\/)(?:settings\.local\.json|\.credentials\.json|\.mylogin\.cnf|id_rsa|id_ed25519)$/i.test(name)) return false;
  if (/\.(?:pem|key|p12|pfx|db|sqlite3?|dump|log|zip|tgz|pyc|pyo)$/i.test(name)) return false;
  if (/^(?!templates\/secrets(?:\/|$)).*(?:^|\/)secrets?(?:\/|$)/i.test(name)) return false;
  if (directory) return true;
  if (name.startsWith('extensions/') && !/^(?:extensions\/(?:README\.md|registry\.json)|extensions\/hooks\/safe-output-hygiene\/(?:hook\.json|handler\.mjs))$/.test(name)) return false;
  if (/^integrations\/LOCK\.json$/i.test(name)) return false;
  return true;
}

/** Traverse canonical material without opening excluded operational directories. */
export function distributionFiles(root, directory = root) {
  return fs.readdirSync(directory, { withFileTypes: true })
    .sort((a, b) => a.name.localeCompare(b.name)).flatMap(entry => {
      const absolute = path.join(directory, entry.name);
      const relative = path.relative(root, absolute).split(path.sep).join('/');
      if (entry.isDirectory()) return distributable(relative + '/', true) ? distributionFiles(root, absolute) : [];
      if (!distributable(relative)) return [];
      if (!entry.isFile()) throw new Error('Entrada não regular recusada: ' + relative);
      return [relative];
    });
}
