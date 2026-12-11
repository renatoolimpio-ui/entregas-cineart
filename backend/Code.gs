// Entregas Cineart — app web no Google Apps Script.
// Os dados ficam numa planilha escondida no Drive de quem publicou (uma linha por job).

const ABA = 'jobs';

function doGet(e) {
  // Modo API (usado pelo app da Cineart no celular/Mac): ?fn=listar&k=CODIGO
  if (e && e.parameter && e.parameter.fn) return api_(e.parameter.fn, e.parameter.k, []);
  return HtmlService.createHtmlOutput('<meta http-equiv="refresh" content="0;url=https://renatoolimpio-ui.github.io/entregas-cineart/"><a href="https://renatoolimpio-ui.github.io/entregas-cineart/">Abrir Entregas Cineart</a>');
}

// Modo API para salvar/criar: corpo JSON {k, fn, args}
function doPost(e) {
  let b = {};
  try { b = JSON.parse(e.postData.contents); } catch (err) {}
  return api_(b.fn, b.k, b.args || []);
}

function api_(fn, k, args) {
  let out;
  try {
    const chave = PropertiesService.getScriptProperties().getProperty('CHAVE');
    if (!chave || String(k || '').trim().toLowerCase() !== chave.toLowerCase()) throw new Error('chave');
    const fns = { listar: listar, salvar: salvar, criar: criar, importar: importar };
    if (!fns[fn]) throw new Error('função inválida');
    out = { ok: true, data: fns[fn].apply(null, args) };
  } catch (err) { out = { ok: false, erro: err.message }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// Para trocar o código da equipe: mude o texto abaixo e rode trocarCodigo() no editor.
function trocarCodigo() {
  const novo = 'cineart2026';
  PropertiesService.getScriptProperties().setProperty('CHAVE', novo);
  Logger.log('Código da equipe agora é: ' + novo);
}

// Rode UMA vez pelo editor: cria a planilha de dados e carrega os jobs iniciais.
function setup() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SHEET_ID')) {
    Logger.log('Já configurado: ' + SpreadsheetApp.openById(props.getProperty('SHEET_ID')).getUrl());
    return;
  }
  const ss = SpreadsheetApp.create('Entregas Cineart — dados do app (não editar)');
  const sh = ss.getSheets()[0];
  sh.setName(ABA);
  sh.getRange(1, 1, 1, 4).setValues([['id', 'json', 'atualizado', 'por']]);
  props.setProperty('SHEET_ID', ss.getId());
  if (!props.getProperty('CHAVE')) props.setProperty('CHAVE', 'cine' + Math.floor(1000 + Math.random() * 9000));
  Logger.log('Pronto: ' + ss.getUrl());
  Logger.log('Código da equipe: ' + props.getProperty('CHAVE'));
}

function aba_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Rode a função setup() primeiro.');
  return SpreadsheetApp.openById(id).getSheetByName(ABA);
}

function quem_() {
  try { return Session.getActiveUser().getEmail() || ''; } catch (e) { return ''; }
}

function listar() {
  const sh = aba_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 2).getValues()
    .filter(r => r[0])
    .map(r => { let d = {}; try { d = JSON.parse(r[1]); } catch (e) {} d.id = String(r[0]); return d; });
}

function salvar(id, patch) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = aba_();
    const n = sh.getLastRow() - 1;
    const ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0])) : [];
    const i = ids.indexOf(String(id));
    if (i < 0) throw new Error('Job não encontrado: ' + id);
    const cel = sh.getRange(i + 2, 2);
    let d = {}; try { d = JSON.parse(cel.getValue()); } catch (e) {}
    Object.assign(d, patch, { upd: Date.now() });
    sh.getRange(i + 2, 2, 1, 3).setValues([[JSON.stringify(d), new Date(), quem_()]]);
    d.id = String(id);
    return d;
  } finally { lock.releaseLock(); }
}

function criar(id, data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = Object.assign({}, data, { upd: Date.now() }); delete d.id;
    aba_().appendRow([String(id), JSON.stringify(d), new Date(), quem_()]);
    d.id = String(id);
    return d;
  } finally { lock.releaseLock(); }
}

function apagar(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = aba_();
    const n = sh.getLastRow() - 1;
    const ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0])) : [];
    const i = ids.indexOf(String(id));
    if (i >= 0) sh.deleteRow(i + 2);
    return true;
  } finally { lock.releaseLock(); }
}


// Carga inicial: só funciona com a planilha vazia.
function importar(lista) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = aba_();
    if (sh.getLastRow() > 1) throw new Error('já tem dados');
    const rows = (lista || []).map(j => {
      const d = Object.assign({}, j); const id = String(d.id); delete d.id;
      return [id, JSON.stringify(d), new Date(), 'importado'];
    });
    if (rows.length) sh.getRange(2, 1, rows.length, 4).setValues(rows);
    return rows.length;
  } finally { lock.releaseLock(); }
}
