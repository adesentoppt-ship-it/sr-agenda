/**
 * SR DESENTOPE E REPARA – Agenda de Trabalhos (Google Apps Script)
 * API JSON (doPost) para o app em GitHub Pages.
 * Os utilizadores e PINs estão no ficheiro Utilizadores.gs (só no Apps Script, nunca no GitHub).
 * A folha de cálculo é criada sozinha na primeira utilização.
 */
const COLS = ['id', 'data', 'hora', 'nome', 'telefone', 'morada', 'nif', 'servico', 'tecnico', 'minhaParte',
  'estado', 'valor', 'material', 'pagamento', 'fatura', 'notas', 'criado', 'atualizado', 'concluidoEm', 'repToken', 'repTel', 'repResp'];
const COLS_MOV = ['id', 'data', 'tipo', 'categoria', 'descricao', 'valor', 'criado', 'por'];

function doGet(e) {
  /* link do técnico de fora (página Rep.html, sem PIN) */
  if (e && e.parameter && e.parameter.t) {
    const tpl = HtmlService.createTemplateFromFile('Rep');
    tpl.t = /^r[0-9a-f]{19}$/.test(String(e.parameter.t)) ? String(e.parameter.t) : '';
    return tpl.evaluate().setTitle('Trabalho').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return ContentService.createTextOutput('API ativa');
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    const u = utilizador_(req.pin);
    const d = req.dados || {};
    switch (req.acao) {
      case 'login': out = { nome: u.nome, papel: u.papel, fora: typeof TECNICOS_FORA !== 'undefined' ? TECNICOS_FORA : [] }; break;
      case 'rep_link': out = repLink_(d); break;
      case 'mudarpin': out = mudarPin_(u, d); break;
      case 'listar': out = linhas_('Trabalhos', COLS); break;
      case 'guardar': out = guardar_(d, u); break;
      case 'apagar': out = apagar_('Trabalhos', COLS, d.id); break;
      case 'mov_listar': out = linhas_('Movimentos', COLS_MOV); break;
      case 'mov_novo': out = movNovo_(d, u); break;
      case 'mov_apagar': out = apagar_('Movimentos', COLS_MOV, d.id); break;
      default: throw new Error('Ação desconhecida');
    }
    out = { ok: true, r: out };
  } catch (err) {
    out = { ok: false, erro: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function lista_() { return typeof UTILIZADORES !== 'undefined' ? UTILIZADORES : []; }
/* PIN atual: o que a pessoa escolheu no app (guardado nas propriedades do script) ou o inicial de Utilizadores.gs */
function pinDe_(x) { return PropertiesService.getScriptProperties().getProperty('PIN_' + x.nome) || String(x.pin); }

function utilizador_(pin) {
  const p = String(pin || '');
  const u = p ? lista_().find(x => pinDe_(x) === p) : null;
  if (!u) throw new Error('PIN errado');
  return u;
}

function mudarPin_(u, d) {
  const novo = String(d.novo || '').trim();
  if (!/^\d{4,8}$/.test(novo)) throw new Error('O PIN novo tem de ter 4 a 8 números');
  if (lista_().some(x => x.nome !== u.nome && pinDe_(x) === novo)) throw new Error('Esse PIN não pode ser usado, escolhe outro');
  PropertiesService.getScriptProperties().setProperty('PIN_' + u.nome, novo);
  return { nome: u.nome };
}

function planilha_() {
  const p = PropertiesService.getScriptProperties();
  let id = p.getProperty('PLANILHA');
  if (id) return SpreadsheetApp.openById(id);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    id = p.getProperty('PLANILHA');
    if (id) return SpreadsheetApp.openById(id);
    const ss = SpreadsheetApp.create('SR Desentope e Repara – Dados');
    p.setProperty('PLANILHA', ss.getId());
    return ss;
  } finally { lock.releaseLock(); }
}

function folha_(nome, cols) {
  const ss = planilha_();
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
    const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('Página1') || ss.getSheetByName('Folha1');
    if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  } else if (sh.getLastColumn() < cols.length) {
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
  }
  return sh;
}

function txt_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : v;
}

function linhas_(nome, cols) {
  const sh = folha_(nome, cols);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, cols.length).getDisplayValues()
    .filter(r => r[0])
    .map(r => { const o = {}; cols.forEach((c, i) => o[c] = txt_(r[i])); return o; });
}

function linhaDe_(sh, id) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  const ids = sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(id));
  return i < 0 ? -1 : i + 2;
}

function guardar_(d, u) {
  const sh = folha_('Trabalhos', COLS);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const agora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    let row = d.id ? linhaDe_(sh, d.id) : -1;
    let atual = {};
    if (row > 0) {
      const v = sh.getRange(row, 1, 1, COLS.length).getValues()[0];
      COLS.forEach((c, i) => atual[c] = txt_(v[i]));
    } else {
      atual = { id: 't-' + Utilities.getUuid().slice(0, 8), criado: agora };
    }
    COLS.forEach(c => { if (!['id', 'criado', 'repToken', 'repResp'].includes(c) && d[c] !== undefined) atual[c] = d[c]; });
    if (!/^(Repassado|Externo): /.test(String(atual.tecnico || ''))) atual.minhaParte = '';
    if ((atual.estado === 'Concluído' || atual.estado === 'Orçamento recusado') && !atual.concluidoEm) atual.concluidoEm = agora;
    atual.atualizado = agora;
    const vals = [COLS.map(c => atual[c] === undefined || atual[c] === null ? '' : String(atual[c]))];
    if (row < 0) row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, COLS.length).setNumberFormat('@').setValues(vals);
    return atual;
  } finally { lock.releaseLock(); }
}

function apagar_(nome, cols, id) {
  const sh = folha_(nome, cols);
  const row = linhaDe_(sh, id);
  if (row < 0) throw new Error('Não encontrado');
  sh.deleteRow(row);
  return { id: id };
}

function movNovo_(d, u) {
  const sh = folha_('Movimentos', COLS_MOV);
  const v = Number(String(d.valor || '').replace(',', '.'));
  if (!d.data || !(v > 0)) throw new Error('Data e valor obrigatórios');
  const agora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  const o = { id: 'm-' + Utilities.getUuid().slice(0, 8), data: d.data, tipo: d.tipo === 'Entrada' ? 'Entrada' : 'Saída',
    categoria: d.categoria || 'Outros', descricao: d.descricao || '', valor: Math.round(v * 100) / 100, criado: agora, por: u.nome };
  sh.getRange(sh.getLastRow() + 1, 1, 1, COLS_MOV.length).setNumberFormat('@').setValues([COLS_MOV.map(c => String(o[c]))]);
  return o;
}

/** Corre uma vez no editor para autorizar e criar a folha de cálculo. */
function configurar() {
  folha_('Trabalhos', COLS);
  folha_('Movimentos', COLS_MOV);
  Logger.log(planilha_().getUrl());
}

/* ---------- Trabalho repassado / técnico de fora: link pelo WhatsApp (sem PIN) ---------- */
function repLink_(d) {
  const sh = folha_('Trabalhos', COLS);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const row = linhaDe_(sh, String(d.id || ''));
    if (row < 0) throw new Error('Guarda o trabalho primeiro');
    const ci = c => COLS.indexOf(c) + 1;
    let tok = String(sh.getRange(row, ci('repToken')).getDisplayValue() || '');
    if (!/^r[0-9a-f]{19}$/.test(tok)) { tok = 'r' + Utilities.getUuid().replace(/-/g, '').slice(0, 19); sh.getRange(row, ci('repToken')).setNumberFormat('@').setValue(tok); }
    if (d.repTel !== undefined) sh.getRange(row, ci('repTel')).setNumberFormat('@').setValue(String(d.repTel).replace(/\D/g, ''));
    return { token: tok };
  } finally { lock.releaseLock(); }
}

function repPublico_(acao, d) {
  const tok = String(d.t || '');
  if (!/^r[0-9a-f]{19}$/.test(tok)) throw new Error('Link inválido');
  const j = linhas_('Trabalhos', COLS).find(x => String(x.repToken) === tok);
  if (!j || !/^(Repassado|Externo): /.test(String(j.tecnico || ''))) throw new Error('Este link já não é válido');
  if (acao === 'rep_responder') {
    const sim = v => v === 'Sim' ? 'Sim' : v === 'Não' ? 'Não' : '';
    const num = v => String(v || '').replace(',', '.').replace(/[^0-9.]/g, '').slice(0, 10);
    const r = { aceite: sim(d.aceite), concluido: sim(d.concluido), fatura: sim(d.fatura), feito: String(d.feito || '').slice(0, 1500),
      valor: num(d.valor), material: num(d.material), em: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') };
    const sh = folha_('Trabalhos', COLS);
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try { sh.getRange(linhaDe_(sh, j.id), COLS.indexOf('repResp') + 1).setNumberFormat('@').setValue(JSON.stringify(r)); }
    finally { lock.releaseLock(); }
    j.repResp = JSON.stringify(r);
  }
  let resp = {}; try { resp = j.repResp ? JSON.parse(j.repResp) : {}; } catch (e) { }
  return { data: j.data, hora: j.hora, nome: j.nome, telefone: j.telefone, morada: j.morada, servico: j.servico, notas: j.notas,
    tecnico: String(j.tecnico || '').replace(/^(Repassado|Externo): /, ''), resp: resp };
}

/* Chamadas da página Rep.html (google.script.run) */
function repVer(t) { return repPublico_('rep_ver', { t: t }); }
function repResponder(d) { return repPublico_('rep_responder', d || {}); }
