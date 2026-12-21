/**
 * Contagem de estoque – backend (Google Apps Script, ligado a uma planilha privada).
 * A página no GitHub só mostra a lista; quem confere o PIN e grava é este script.
 *
 * Configuração (Projeto → Configurações do projeto → Propriedades do script):
 *   PINS = {"4821":{"nome":"Rodrigo","casas":["FPC"]},"7310":{"nome":"Marizete","casas":["*"]}}
 * PIN nunca fica na página nem no GitHub.
 */
const ABAS = {
  CONT: ['recebido_em','casa','data_contagem','versao','quem','codigo','item','unidade','quantidade','tipo','obs'],
  ENVIOS: ['recebido_em','casa','data_contagem','versao','quem','itens','porcionados','extras','lista_versao','obs'],
  EAN: ['ean','casa','codigo','item','quem','cadastrado_em'],
};

function aba_(nome) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(nome);
  if (!sh) { sh = ss.insertSheet(nome); sh.appendRow(ABAS[nome]); sh.setFrozenRows(1); }
  return sh;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function quem_(pin, casa) {
  const cache = CacheService.getScriptCache();
  const tent = Number(cache.get('erros') || 0);
  if (tent >= 20) return { erro: 'Muitas tentativas erradas. Tente de novo em 10 minutos.' };
  const pins = JSON.parse(PropertiesService.getScriptProperties().getProperty('PINS') || '{}');
  const p = pins[String(pin || '').trim()];
  if (!p) { cache.put('erros', String(tent + 1), 600); return { erro: 'PIN não confere.' }; }
  if (casa && !(p.casas || []).some(c => c === '*' || c === casa)) return { erro: 'Esse PIN não conta pela ' + casa + '.' };
  return { nome: p.nome };
}

function doGet(e) {
  const a = (e.parameter.acao || '').toLowerCase();
  if (a === 'eans') {
    const casa = e.parameter.casa;
    const v = aba_('EAN').getDataRange().getValues().slice(1).filter(r => r[1] === casa);
    const m = {}; v.forEach(r => m[String(r[0])] = r[2]);
    return json_({ ok: true, eans: m });
  }
  return json_({ ok: true, servico: 'contagem-estoque' });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return json_({ ok: false, erro: 'Pedido inválido.' }); }
  const q = quem_(b.pin, b.casa);
  if (q.erro) return json_({ ok: false, erro: q.erro });
  const agora = new Date();
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (b.acao === 'login') return json_({ ok: true, nome: q.nome });

    if (b.acao === 'ean') {
      const ean = String(b.ean || '').replace(/\D/g, '');
      if (ean.length < 6 || !b.codigo) return json_({ ok: false, erro: 'Código inválido.' });
      const sh = aba_('EAN'); const v = sh.getDataRange().getValues();
      const i = v.findIndex((r, n) => n > 0 && String(r[0]) === ean && r[1] === b.casa);
      const linha = [ean, b.casa, b.codigo, b.item || '', q.nome, agora];
      if (i > 0) sh.getRange(i + 1, 1, 1, linha.length).setValues([linha]); else sh.appendRow(linha);
      return json_({ ok: true });
    }

    if (b.acao === 'contagem') {
      const data = String(b.data || '').slice(0, 10);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(data)) return json_({ ok: false, erro: 'Data inválida.' });
      const env = aba_('ENVIOS');
      const anteriores = env.getDataRange().getValues().slice(1).filter(r => r[1] === b.casa && Utilities.formatDate(new Date(r[2]), 'America/Sao_Paulo', 'yyyy-MM-dd') === data);
      const versao = anteriores.length + 1;
      const linhas = [];
      Object.entries(b.itens || {}).forEach(([k, it]) => {
        const n = Number(it.q); if (!(n >= 0)) return;
        linhas.push([agora, b.casa, data, versao, q.nome, k, it.n || '', it.u || '', n, 'item', it.o || '']);
      });
      Object.entries(b.porc || {}).forEach(([k, it]) => {
        const n = Number(it.q); if (!(n >= 0)) return;
        linhas.push([agora, b.casa, data, versao, q.nome, k, it.n || '', 'porções', n, 'porcionado', '']);
      });
      (b.extras || []).forEach(x => linhas.push([agora, b.casa, data, versao, q.nome, '', x.n || '', x.u || '', Number(x.q) || 0, 'fora da lista', x.o || '']));
      if (!linhas.length) return json_({ ok: false, erro: 'Nenhum item preenchido.' });
      const sh = aba_('CONT');
      sh.getRange(sh.getLastRow() + 1, 1, linhas.length, linhas[0].length).setValues(linhas);
      env.appendRow([agora, b.casa, data, versao, q.nome, Object.keys(b.itens || {}).length, Object.keys(b.porc || {}).length, (b.extras || []).length, b.lv || '', b.obs || '']);
      return json_({ ok: true, versao: versao, n: linhas.length, nome: q.nome });
    }
    return json_({ ok: false, erro: 'Ação desconhecida.' });
  } finally { lock.releaseLock(); }
}
