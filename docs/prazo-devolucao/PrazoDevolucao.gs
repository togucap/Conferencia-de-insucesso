// ============================================================================
// PRAZO DE DEVOLUÇÃO PELO TRACKING INTELIPOST (extraído do "Controle de Insucessos")
// ============================================================================
// Ficheiro autocontido para Google Apps Script: procura os pedidos nas planilhas de tracking de
// uma pasta/drive partilhado do Google Drive e diz se cada pedido ainda está dentro do prazo de
// devolução. As regras de negócio estão em REGRAS_PRAZO_DEVOLUCAO.md (mesma pasta).
//
// Mesma lógica de Tracking.gs do projeto original (avaliarTrackingIntelipost_, decidirTracking_,
// listarPlanilhasTracking_, lerPlanilhaTracking_, buscarTrackingPedidos_), com nomes próprios
// (PRAZO_CONFIG, prazo...) para poder ser colado noutro projeto, ou neste, sem conflitos.
// A parte da "Recusa de Entrega" e a gravação nas abas da carga ficaram de fora.
//
// USO
//   const r = verificarPrazoDevolucao(['49184423', '49185760'], new Date('2026-10-06T12:00:00-03:00'));
//   r[0].situacao  // 'NAO_RECEBER' | 'PRAZO_OK' | 'SEM_DEVOLUCAO' | 'SEM_TRACKING'
//
// PERMISSÕES (appsscript.json): Drive (leitura) e Planilhas (leitura); CacheService é opcional.
//   "oauthScopes": ["https://www.googleapis.com/auth/drive.readonly",
//                   "https://www.googleapis.com/auth/spreadsheets.readonly"]
// A conta que executa o script precisa de acesso de leitura ao drive/pasta de tracking.
// ============================================================================

const PRAZO_CONFIG = {
  // Drive partilhado (ou pasta) com as planilhas de tracking (só planilhas Google; .json e .xlsx são ignorados)
  PASTA_ID: '0AP8TY_KkFeD0Uk9PVA',
  INCLUIR_SUBPASTAS: true,
  NIVEIS_SUBPASTAS: 5,
  // Colunas de cada aba: "Número do Pedido" | ... | "Payload JSON 1" | "Payload JSON 2" | ...
  CABECALHO_PEDIDO: 'Número do Pedido',
  PREFIXO_PAYLOAD: 'Payload JSON',
  // Mais do que isto, em dias de calendário, desde a 1.ª devolução = fora do prazo
  PRAZO_DEVOLUCAO_DIAS: 35,
  // Ocorrências que contam como devolução (comparação sem acentos e sem diferenciar maiúsculas;
  // basta o texto aparecer dentro da ocorrência)
  PADROES_DEVOLUCAO: [
    'Carga devolvida ao remetente',
    'DEVOLUCAO - ENTRADA FILIAL',
    'DEVOLUÇÃO AUTORIZADA',
    'Devolver - Destinatário ausente',
    'Devolver - Destinatário não localizado',
    'DEVOLVIDO',
    'EM DEVOLUCAO',
    'EM DEVOLUÇÃO'
  ],
  // Além da lista, qualquer ocorrência com "devolu" ou "devolv" também conta como devolução
  RADICAIS_DEVOLUCAO: ['DEVOLU', 'DEVOLV'],
  // Brasil sem horário de verão: dia civil de São Paulo = UTC-3
  FUSO_MS: -3 * 3600 * 1000,
  // Resultado de cada pedido fica em cache (CacheService) por este tempo; 0 = sem cache
  CACHE_SEGUNDOS: 20 * 60,
  // Valores de saída (os mesmos gravados na coluna "Avaliação" do projeto original)
  VALOR_NAO_RECEBER: 'Não Receber',
  VALOR_RECEBER: 'Receber',
  VALOR_RECEBER_SEM_TRACKING: 'Receber (sem tracking)'
};

// ============================================================================
// API
// ============================================================================

/**
 * Verifica o prazo de devolução de uma lista de pedidos.
 *
 * @param {string[]|string} pedidos números de pedido (como aparecem na coluna "Número do Pedido").
 * @param {Date|number|string} [dataReferencia] dia contra o qual se contam os dias. Por omissão,
 *        agora. No projeto original é a data de CRIAÇÃO da carga onde o produto chegou.
 * @param {{nfs?: Object<string,string>, semCache?: boolean}} [opcoes]
 *        nfs: {pedido: nf} para conferir a NF com as notas do tracking;
 *        semCache: true para ler sempre as planilhas (ignora o cache).
 * @return {{pedido: string, situacao: string, avaliacao: string, dias: (number|null), limiteDias: number,
 *           primeiraDevolucao: string, referencia: string, planilha: string, nfsTracking: string[],
 *           nfConfere: (boolean|null), motivo: string}[]}
 *   situacao: NAO_RECEBER (fora do prazo) | PRAZO_OK | SEM_DEVOLUCAO | SEM_TRACKING
 */
function verificarPrazoDevolucao(pedidos, dataReferencia, opcoes) {
  opcoes = opcoes || {};
  const C = PRAZO_CONFIG;
  const lista = [].concat(pedidos || []).map(prazoLimparPedido_).filter((p, i, a) => p && a.indexOf(p) === i);
  const refMs = prazoParaMs_(dataReferencia);
  const referencia = prazoDataCurta_(refMs);
  const tracking = prazoBuscarTrackingPedidos_(new Set(lista), { semCache: !!opcoes.semCache });
  const nfsInformadas = opcoes.nfs || {};

  return lista.map(pedido => {
    const r = { pedido, situacao: 'SEM_TRACKING', avaliacao: C.VALOR_RECEBER_SEM_TRACKING, dias: null,
      limiteDias: C.PRAZO_DEVOLUCAO_DIAS, primeiraDevolucao: '', referencia, planilha: '', nfsTracking: [],
      nfConfere: null, motivo: '' };
    const av = tracking[pedido];
    if (av) {
      const d = prazoDecidir_(av, refMs);
      r.dias = d.dias;
      r.primeiraDevolucao = prazoDataCurta_(av.primeiraDevolucao);
      r.planilha = av.planilha || '';
      r.nfsTracking = (av.nfs || []).slice();
      r.situacao = d.naoReceber ? 'NAO_RECEBER' : (d.semDevolucao ? 'SEM_DEVOLUCAO' : 'PRAZO_OK');
      r.avaliacao = d.naoReceber ? C.VALOR_NAO_RECEBER : C.VALOR_RECEBER;
    }
    const nf = String(nfsInformadas[pedido] == null ? '' : nfsInformadas[pedido]).replace(/\s+/g, '');
    if (nf && r.nfsTracking.length) {
      const semZeros = v => String(v).replace(/^0+/, '');
      r.nfConfere = r.nfsTracking.some(x => semZeros(x) === semZeros(nf));
    }
    r.motivo = prazoMotivo_(r);
    return r;
  });
}

/** Exemplo para executar no editor (Executar › testarPrazoDevolucao): troque os pedidos. */
function testarPrazoDevolucao() {
  const resultado = verificarPrazoDevolucao(['49184423'], new Date(), { semCache: true });
  resultado.forEach(r => Logger.log(`${r.pedido}: ${r.avaliacao} — ${r.motivo}`));
  return resultado;
}

// ============================================================================
// DECISÃO (funções puras)
// ============================================================================

/** Texto em maiúsculas, sem acentos e com espaços simples (para comparar ocorrências). */
function prazoNormalizarTexto_(t) {
  return String(t == null ? '' : t)
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toUpperCase().replace(/\s+/g, ' ').trim();
}

/** Número de pedido como vem da planilha ("49184423.0" -> "49184423"). */
function prazoLimparPedido_(v) {
  return String(v == null ? '' : v).trim().replace(/\.0+$/, '');
}

/** Dia civil em São Paulo (dias desde 1970). */
function prazoDia_(ms) {
  return Math.floor((ms + PRAZO_CONFIG.FUSO_MS) / 86400000);
}

/** dd/mm/aaaa no fuso de São Paulo. */
function prazoDataCurta_(ms) {
  if (!ms) return '';
  const d = new Date(ms + PRAZO_CONFIG.FUSO_MS);
  const p = n => String(n).padStart(2, '0');
  return p(d.getUTCDate()) + '/' + p(d.getUTCMonth() + 1) + '/' + d.getUTCFullYear();
}

function prazoParaMs_(v) {
  if (v === undefined || v === null || v === '') return Date.now();
  if (v instanceof Date) return v.getTime();
  const n = typeof v === 'number' ? v : Date.parse(v);
  if (!isFinite(n)) throw new Error('Data de referência inválida: ' + v);
  return n;
}

/**
 * Lê o JSON de tracking de um pedido (resposta da Intelipost) e devolve o que interessa ao prazo.
 * @return {{pedido, modificado, primeiraDevolucao: (number|null), nfs: string[]}}
 */
function prazoAvaliarJson_(json) {
  const obj = typeof json === 'string' ? JSON.parse(json) : json;
  const c = (obj && obj.content) || obj || {};
  const ms = (num, iso) => {
    const n = Number(num);
    if (isFinite(n) && n > 0) return n;
    const d = iso ? Date.parse(iso) : NaN;
    return isFinite(d) ? d : null;
  };
  const padroes = PRAZO_CONFIG.PADROES_DEVOLUCAO.map(prazoNormalizarTexto_);
  const radicais = PRAZO_CONFIG.RADICAIS_DEVOLUCAO.map(prazoNormalizarTexto_);

  let primeiraDevolucao = null;
  const nfs = [];
  (c.shipment_order_volume_array || []).forEach(vol => {
    const nota = vol.shipment_order_volume_invoice || {};
    const numero = String(nota.invoice_number == null ? '' : nota.invoice_number).trim();
    if (numero && nfs.indexOf(numero) < 0) nfs.push(numero);
    (vol.shipment_order_volume_state_history_array || []).forEach(ev => {
      const data = ms(ev.event_date, ev.event_date_iso) || ms(ev.created, ev.created_iso);
      if (!data) return;
      const micro = ev.shipment_volume_micro_state || {};
      // Só o nome da ocorrência e a mensagem da transportadora: as descrições longas falam de
      // devolução como hipótese ("... será feita uma re-tentativa ou devolução") e enganariam.
      const textos = [ev.provider_message, micro.name, micro.default_name].map(prazoNormalizarTexto_).filter(Boolean);
      const ehDevolucao = textos.some(t => padroes.some(p => t.indexOf(p) >= 0) || radicais.some(r => t.indexOf(r) >= 0));
      if (ehDevolucao && (primeiraDevolucao === null || data < primeiraDevolucao)) primeiraDevolucao = data;
    });
  });

  return {
    pedido: String(c.order_number || c.sales_order_number || (c.external_order_numbers && c.external_order_numbers.sales) || '').trim(),
    modificado: ms(c.modified, c.modified_iso) || 0,
    primeiraDevolucao,
    nfs
  };
}

/** Regra do prazo: mais de PRAZO_DEVOLUCAO_DIAS dias de calendário desde a 1.ª devolução = fora do prazo. */
function prazoDecidir_(av, refMs) {
  const r = { naoReceber: false, dias: null, semDevolucao: !av.primeiraDevolucao };
  if (av.primeiraDevolucao) {
    r.dias = prazoDia_(refMs) - prazoDia_(av.primeiraDevolucao);
    r.naoReceber = r.dias > PRAZO_CONFIG.PRAZO_DEVOLUCAO_DIAS;
  }
  return r;
}

function prazoMotivo_(r) {
  const C = PRAZO_CONFIG;
  let m;
  switch (r.situacao) {
    case 'NAO_RECEBER':
      m = `Fora do prazo: 1.ª devolução em ${r.primeiraDevolucao}, ${r.dias} dias até ${r.referencia}. Limite: ${C.PRAZO_DEVOLUCAO_DIAS} dias.`; break;
    case 'PRAZO_OK':
      m = `Dentro do prazo: 1.ª devolução em ${r.primeiraDevolucao}, ${r.dias} dias até ${r.referencia}. Limite: ${C.PRAZO_DEVOLUCAO_DIAS} dias.`; break;
    case 'SEM_DEVOLUCAO':
      m = 'Dentro do prazo: o tracking não tem ocorrência de devolução.'; break;
    default:
      m = 'Pedido sem tracking nas planilhas Intelipost; não há prazo a contar.';
  }
  if (r.nfConfere === false) m += ` ATENÇÃO: a NF informada não consta no tracking deste pedido (NFs: ${r.nfsTracking.join(', ')}).`;
  return m;
}

// ============================================================================
// BUSCA NO DRIVE
// ============================================================================

/** Colunas "Payload JSON n" pela ordem do número n (o JSON é o texto delas juntas). */
function prazoColunasPayload_(cabecalho) {
  const prefixo = prazoNormalizarTexto_(PRAZO_CONFIG.PREFIXO_PAYLOAD);
  return cabecalho.map((c, i) => {
    const n = prazoNormalizarTexto_(c);
    if (n.indexOf(prefixo) !== 0) return null;
    const num = parseInt(n.slice(prefixo.length).trim(), 10);
    return { i, num: isFinite(num) ? num : 0 };
  }).filter(Boolean).sort((a, b) => a.num - b.num).map(x => x.i);
}

/** Planilhas Google da pasta de tracking (e subpastas). */
function prazoListarPlanilhas_() {
  const C = PRAZO_CONFIG;
  const lista = [];
  const pilha = [{ pasta: DriveApp.getFolderById(C.PASTA_ID), nivel: 0 }];
  while (pilha.length) {
    const { pasta, nivel } = pilha.pop();
    const it = pasta.getFilesByType(MimeType.GOOGLE_SHEETS);
    while (it.hasNext()) {
      const f = it.next();
      if (!f.isTrashed()) lista.push({ id: f.getId(), nome: f.getName() });
    }
    if (C.INCLUIR_SUBPASTAS && nivel < C.NIVEIS_SUBPASTAS) {
      const subs = pasta.getFolders();
      while (subs.hasNext()) pilha.push({ pasta: subs.next(), nivel: nivel + 1 });
    }
  }
  lista.sort((a, b) => a.nome.localeCompare(b.nome));
  return lista;
}

/**
 * Lê uma planilha de tracking: em cada aba com "Número do Pedido" e "Payload JSON n", junta o JSON
 * das linhas dos pedidos procurados e avalia-o.
 * @param {{id, nome}} arq
 * @param {Set<string>} pedidos
 */
function prazoLerPlanilha_(arq, pedidos) {
  const planilha = SpreadsheetApp.openById(arq.id);
  const alvoPedido = prazoNormalizarTexto_(PRAZO_CONFIG.CABECALHO_PEDIDO);
  const resultados = [];
  let errosJson = 0;

  planilha.getSheets().forEach(aba => {
    const ultimaLinha = aba.getLastRow();
    const ultimaColuna = aba.getLastColumn();
    if (ultimaLinha < 2 || ultimaColuna < 1) return;
    const cab = aba.getRange(1, 1, 1, ultimaColuna).getDisplayValues()[0];
    const iPed = cab.findIndex(c => prazoNormalizarTexto_(c) === alvoPedido);
    const payload = prazoColunasPayload_(cab);
    if (iPed < 0 || !payload.length) return;

    // Lê só a coluna do pedido; o payload (largo) só das linhas que interessam
    const colPed = aba.getRange(2, iPed + 1, ultimaLinha - 1, 1).getDisplayValues();
    const minC = Math.min.apply(null, payload);
    const maxC = Math.max.apply(null, payload);
    colPed.forEach((l, k) => {
      const pedido = prazoLimparPedido_(l[0]);
      if (!pedido || !pedidos.has(pedido)) return;
      const valores = aba.getRange(k + 2, minC + 1, 1, maxC - minC + 1).getValues()[0];
      const texto = payload.map(i => { const v = valores[i - minC]; return v == null ? '' : String(v); }).join('');
      if (!texto.trim()) return;
      try {
        const av = prazoAvaliarJson_(texto);
        resultados.push({ pedido, modificado: av.modificado || 0, primeiraDevolucao: av.primeiraDevolucao, nfs: av.nfs, planilha: arq.nome });
      } catch (e) {
        errosJson++;   // JSON partido/inválido: a linha é ignorada
      }
    });
  });
  return { resultados, errosJson };
}

/**
 * Tracking de cada pedido: percorre todas as planilhas uma vez; se o pedido aparecer em várias
 * linhas/planilhas, vale o JSON com "modified" mais recente.
 * @return {Object<string, {modificado, primeiraDevolucao, nfs, planilha}>}
 */
function prazoBuscarTrackingPedidos_(pedidos, opcoes) {
  const C = PRAZO_CONFIG;
  const mapa = {};
  const faltam = new Set();
  const cache = C.CACHE_SEGUNDOS > 0 ? prazoCache_() : null;
  const semCache = !!(opcoes && opcoes.semCache);
  pedidos.forEach(p => {
    const guardado = cache && !semCache ? cache.get('prazo:' + p) : null;
    if (guardado === null || guardado === undefined) { faltam.add(p); return; }
    const v = JSON.parse(guardado);
    if (v) mapa[p] = v;
  });
  if (!faltam.size) return mapa;

  prazoListarPlanilhas_().forEach(arq => {
    let lida;
    try { lida = prazoLerPlanilha_(arq, faltam); }
    catch (e) { console.warn('Tracking: planilha ' + arq.nome + ' não lida: ' + e.message); return; }
    lida.resultados.forEach(av => {
      if (!mapa[av.pedido] || av.modificado > mapa[av.pedido].modificado) {
        mapa[av.pedido] = { modificado: av.modificado, primeiraDevolucao: av.primeiraDevolucao, nfs: av.nfs, planilha: av.planilha };
      }
    });
  });
  if (cache) faltam.forEach(p => {
    try { cache.put('prazo:' + p, JSON.stringify(mapa[p] || null), C.CACHE_SEGUNDOS); } catch (e) { /* cache cheia */ }
  });
  return mapa;
}

function prazoCache_() {
  try { return typeof CacheService !== 'undefined' ? CacheService.getScriptCache() : null; } catch (e) { return null; }
}
