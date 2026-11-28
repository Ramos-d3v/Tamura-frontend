/**
 * Backend das fichas de inscrição – Velocross Tamura
 * Cole este código em: planilha Google > Extensões > Apps Script
 */

// 1) TROQUE por uma senha forte (mínimo 12 caracteres). É a senha da página de fichas.
const SENHA_ADMIN = 'TROQUE-ESTA-SENHA-FORTE';

const ABA = 'Fichas';
const FUSO = 'America/Sao_Paulo';

function aba_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ABA);
  if (!sh) {
    sh = ss.insertSheet(ABA);
    sh.appendRow(['id', 'data_hora', 'nome', 'categorias', 'lote', 'valor', 'telefone', 'json']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function resposta_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Evita que textos começando com = + - @ virem fórmulas na planilha
function seguro_(v) {
  v = (v === undefined || v === null) ? '' : String(v);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function novoId_() {
  const letras = 'abcdefghjkmnpqrstuvwxyz23456789';
  let id = '';
  for (let i = 0; i < 10; i++) id += letras.charAt(Math.floor(Math.random() * letras.length));
  return id;
}

// Recebe os pedidos do formulário (salvar) e da página de fichas (listar)
function doPost(e) {
  try {
    const corpo = JSON.parse(e.postData.contents);
    if (corpo.action === 'save') return salvar_(corpo.data);
    if (corpo.action === 'list') return listar_(corpo.key);
    return resposta_({ ok: false, erro: 'acao' });
  } catch (err) {
    return resposta_({ ok: false, erro: 'invalido' });
  }
}

// Devolve uma ficha pelo ID (usado pelo link curto)
function doGet(e) {
  const id = String((e && e.parameter && e.parameter.id) || '').trim();
  if (!/^[a-z0-9]{6,20}$/i.test(id)) return resposta_({ ok: false });
  const sh = aba_();
  const ultima = sh.getLastRow();
  if (ultima < 2) return resposta_({ ok: false });
  const achou = sh.getRange(2, 1, ultima - 1, 1).createTextFinder(id).matchEntireCell(true).findNext();
  if (!achou) return resposta_({ ok: false });
  const json = sh.getRange(achou.getRow(), 8).getValue();
  return resposta_({ ok: true, data: JSON.parse(json) });
}

function salvar_(d) {
  if (!d || !d.nome || JSON.stringify(d).length > 20000) return resposta_({ ok: false, erro: 'dados' });
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = aba_();
    const n = sh.getLastRow() - 1;
    const existentes = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(r => r[0]) : [];
    let id;
    do { id = novoId_(); } while (existentes.indexOf(id) !== -1);
    sh.appendRow([
      id, new Date(), seguro_(d.nome), seguro_((d.cats || []).join(', ')),
      seguro_(d.lote), seguro_(d.valor), seguro_(d.tel), JSON.stringify(d)
    ]);
    return resposta_({ ok: true, id: id });
  } finally {
    lock.releaseLock();
  }
}

function listar_(chave) {
  if (String(chave || '') !== SENHA_ADMIN) {
    Utilities.sleep(1500); // dificulta tentativas de adivinhar a senha
    return resposta_({ ok: false, erro: 'senha' });
  }
  const sh = aba_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return resposta_({ ok: true, fichas: [] });
  const linhas = sh.getRange(2, 1, n, 7).getValues();
  const fichas = linhas.map(r => ({
    id: r[0],
    quando: r[1] instanceof Date ? Utilities.formatDate(r[1], FUSO, 'dd/MM/yyyy HH:mm') : String(r[1]),
    nome: r[2], cats: r[3], lote: r[4], valor: r[5], tel: r[6]
  })).reverse(); // mais recentes primeiro
  return resposta_({ ok: true, fichas: fichas });
}
