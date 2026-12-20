/** Routing conservador do REA: classificação local, sem dependências nem execução externa. */
import { spawnSync } from 'node:child_process';

function normalized(value) {
  return String(value || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
}

const REFERENCE = /https?:\/\/\S+|\b(?:www\.)?[\w-]+\.(?:com|pt|org|net|io|app|dev|ai)(?:\/\S*)?|\b(?:site|website|aplicac[aã]o|app|programa|software|experiencia|interface|funcionalidade)\s+(?:do|da)\s+(?!exemplo\b|referencia\b|teste\b)[\w-]+/i;
const REUSE = /\b(?:replicar|recriar|clonar|copiar|imitar|reproduzir|reverse.engineer|engenharia inversa|reverse engineering|clone|recreate|replicate|look\s+like|similar|semelhant\w*|parecid\w*|inspirad\w*|basead\w*|igual|tipo|como funciona|how (?:does|it) work|understand how)\b/i;
const BEHAVIOUR = /\b(?:funciona(?:mento)?|comportament\w*|fluxo\w*|logica|interac[cç][aã]o|api|endpoint|protocol\w*|autenticac[aã]o|pesquisa|search|offline|behavior|behaviour|workflow|feature|feature\s+parity|interactions?|reverse engineering|engenharia inversa|reverse.engineer|decompil\w*|descompil\w*|binari\w*|binar\w*|internals?|implementation)\b/i;
const VISUAL = /\b(?:screenshot|captura\s+de\s+ecra|imagem|mockup|figma|layout|design|visual|aparencia|aspeto|interface|ui|css|pixel(?:-perfect)?|screenshot)\b/i;
const SIMILAR_TO_NAMED = /\b(?:tipo|semelhante\s+a(?:o|os|s)?|parecid[oa]\s+com|inspirad[oa]\s+(?:em|no|na)|a\s+semelhanca\s+d(?:o|a)|igual\s+(?:ao|a)|clone\s+de|como\s+[oa]\s+d[oa])\s+(?!um\b|uma\b|site\b|app\b|dashboard\b|aplicac\w*\b|funciona\b)[a-z0-9][a-z0-9-]{2,}\b/i;
const IMAGE_FILE = /\.(?:png|jpe?g|webp|gif|svg|pdf)(?:$|[?#])/i;

/** Recebe apenas texto providenciado pelo agente; não abre URLs ou ficheiros. */
export function routeRea({ request = '', reference = '' } = {}) {
  const task = normalized(request).trim();
  const target = String(reference || '').trim();
  if (!task && !target) throw new Error('Indica --request e, se existir, --reference.');
  if (task.length > 8192 || target.length > 2048) throw new Error('Pedido/referência demasiado extenso. Resume antes de classificar.');
  const targetLooksVisual = IMAGE_FILE.test(target);
  const hasVisual = VISUAL.test(task) || targetLooksVisual;
  const hasBehaviour = BEHAVIOUR.test(task);
  const hasReuse = REUSE.test(task);
  const hasNamedReference = Boolean(target) || REFERENCE.test(task) || SIMILAR_TO_NAMED.test(task);
  const explicitlyInvestigate = /(?:reverse.engineer|engenharia inversa|como funciona|how (?:does|it) work|decompil|descompil|investigar|inspect|analis[ae]r)\b/i.test(task);

  let decision = 'standard-build';
  let reason = 'Não foi identificada investigação de uma aplicação/site de referência.';
  if (hasNamedReference && hasVisual && !hasBehaviour && !explicitlyInvestigate) {
    decision = 'visual-reference';
    reason = 'A referência é visual; começar por image-to-code e Playwright, sem REA.';
  } else if (hasNamedReference && (hasReuse || explicitlyInvestigate || hasBehaviour)) {
    decision = 'rea-candidate';
    reason = 'Há uma referência identificável e intenção de investigar ou reproduzir comportamento.';
  } else if (!hasNamedReference && explicitlyInvestigate) {
    decision = 'reference-required';
    reason = 'A investigação foi pedida, mas falta identificar a aplicação ou artefacto a examinar.';
  }
  return {
    decision,
    reaRecommended: decision === 'rea-candidate',
    requiresReference: decision === 'reference-required',
    reason,
    preferredWorkflow: decision === 'rea-candidate' ? 'existing-workflow+rea-recipe' : decision === 'visual-reference' ? 'image-to-code' : 'existing-routing',
    execution: 'not-executed',
    next: decision === 'rea-candidate'
      ? 'Consultar recipe REA; confirmar autorização, disponibilidade, plataforma e ferramentas. Usar análise passiva e evidência verificável. Se indisponível, Playwright/inspeção autorizada ou documentação.'
      : decision === 'visual-reference'
        ? 'Inspecionar a referência visual e implementar com image-to-code; só considerar REA se surgir necessidade funcional concreta.'
        : decision === 'reference-required'
          ? 'Identificar o alvo e garantir autorização antes de investigar.'
          : 'Aplicar o workflow Chuck habitual, sem REA.'
  };
}

function commandExists(command) {
  const checker = process.platform === 'win32' ? 'where' : 'which';
  return spawnSync(checker, [command], { encoding: 'utf8', timeout: 3000 }).status === 0;
}

export function reaCommand(_project, args) {
  const action = args._?.[0] || 'route';
  if (action === 'route') {
    console.log(JSON.stringify(routeRea({ request: args.request, reference: args.reference }), null, 2));
    return;
  }
  if (action === 'doctor') {
    console.log(JSON.stringify({
      availableCli: commandExists('rea'),
      node: process.version,
      mcpRegistration: 'not-verified',
      functionalExecution: 'not-tested',
      installation: 'manual-opt-in',
      note: 'Ausência de CLI não prova ausência de MCP. Verificar instalação com REA doctor/capabilities e configuração do agente; não executa npx ou instaladores.'
    }, null, 2));
    return;
  }
  throw new Error('Usa rea route --request "..." [--reference "..."] ou rea doctor.');
}
