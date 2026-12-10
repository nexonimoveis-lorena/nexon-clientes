/**
 * NEXON IMÓVEIS · Clientes (CRM simples de interessados)
 * Backend em Google Apps Script — usa esta planilha como banco de dados.
 *
 * Abas criadas automaticamente: clientes, historico
 * Nada é apagado de verdade: "excluir" só marca a linha como excluída (coluna excluido = 1).
 * "Arquivar" marca que o cliente já encontrou imóvel / desistiu (coluna arquivado = 1).
 */

const TZ = 'America/Sao_Paulo';

const COLS = {
  clientes: ['id', 'interesse', 'nome', 'telefone', 'imovel_tipo', 'bairro', 'valor_max', 'quartos',
             'obs', 'data_cadastro', 'data_contato', 'arquivado', 'data_arquivado', 'motivo_arquivo',
             'excluido', 'criado_em'],
  historico: ['id', 'cliente_id', 'acao', 'detalhe', 'criado_em']
};

/** Rode esta função uma vez pelo editor para criar as abas. */
function setup() {
  Object.keys(COLS).forEach(sheet_);
}

// ---- Senha da equipe ----
// Use a MESMA senha das outras ferramentas (8+ caracteres). Sem senha configurada, ninguém entra.
const SENHA = '';

function auth_(k) {
  const c = CacheService.getScriptCache();
  const falhas = Number(c.get('falhas') || 0);
  if (!SENHA) throw new Error('sem-senha');
  if (falhas >= 20) throw new Error('bloqueado');
  if (String(k || '') !== SENHA) {
    c.put('falhas', String(falhas + 1), 600);
    throw new Error('senha');
  }
}

function dados_() {
  return { clientes: read_('clientes') };
}

function doGet(e) {
  try {
    auth_(e && e.parameter ? e.parameter.k : '');
    return out_(Object.assign({ ok: true }, dados_()));
  } catch (err) {
    return out_({ ok: false, erro: String(err.message || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const req = JSON.parse(e.postData.contents);
    auth_(req.k);
    let res;
    if (req.action === 'registrar') res = registrar_(req.item || {});
    else if (req.action === 'editar') res = editar_(req.id, req.item || {});
    else if (req.action === 'renovar') res = alterar_(req.id, { data_contato: dia_(req.data) || hoje_() }, 'Renovou contato', dia_(req.data) || hoje_());
    else if (req.action === 'arquivar') res = alterar_(req.id, { arquivado: '1', data_arquivado: hoje_(), motivo_arquivo: txt_(req.motivo, 60) }, 'Arquivou', txt_(req.motivo, 60));
    else if (req.action === 'desarquivar') res = alterar_(req.id, { arquivado: '', data_arquivado: '', motivo_arquivo: '', data_contato: hoje_() }, 'Reativou', '');
    else if (req.action === 'excluir') res = alterar_(req.id, { excluido: '1' }, 'Excluiu', '');
    else if (req.action === 'restaurar') res = alterar_(req.id, { excluido: '' }, 'Restaurou', '');
    else throw new Error('Ação inválida');
    return out_(Object.assign({ ok: true }, res, { dados: dados_() }));
  } catch (err) {
    return out_({ ok: false, erro: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Escrita ---------- */

function limpar_(item) {
  return {
    interesse: item.interesse === 'venda' ? 'venda' : 'locacao',
    nome: txt_(item.nome, 120),
    telefone: txt_(item.telefone, 40),
    imovel_tipo: txt_(item.imovel_tipo, 40),
    bairro: txt_(item.bairro, 120),
    valor_max: String(item.valor_max == null ? '' : item.valor_max).replace(/[^\d]/g, '').slice(0, 12),
    quartos: txt_(item.quartos, 10),
    obs: txt_(item.obs, 1000)
  };
}

function validar_(r) {
  if (!r.nome) throw new Error('Informe o nome');
  if (!r.telefone) throw new Error('Informe o telefone');
}

function registrar_(item) {
  const c = limpar_(item);
  validar_(c);
  const dia = dia_(item.data_cadastro) || hoje_();
  const r = Object.assign({
    id: Utilities.getUuid(),
    data_cadastro: dia,
    data_contato: dia,
    arquivado: '', data_arquivado: '', motivo_arquivo: '', excluido: '',
    criado_em: now_()
  }, c);
  append_('clientes', r);
  log_(r.id, 'Cadastrou', r.nome + ' · ' + (r.interesse === 'venda' ? 'Venda' : 'Locação'));
  return { id: r.id };
}

function editar_(id, item) {
  const c = limpar_(item);
  validar_(c);
  const campos = Object.assign({}, c);
  if (dia_(item.data_cadastro)) campos.data_cadastro = dia_(item.data_cadastro);
  return alterar_(id, campos, 'Editou', '');
}

function alterar_(id, campos, acao, detalhe) {
  const a = findRow_(id);
  if (!a) throw new Error('Registro não encontrado');
  const head = COLS.clientes;
  Object.keys(campos).forEach(k => {
    a.sh.getRange(a.row, head.indexOf(k) + 1).setNumberFormat('@').setValue(safe_(campos[k]));
  });
  const nome = a.sh.getRange(a.row, head.indexOf('nome') + 1).getDisplayValue();
  log_(id, acao, nome + (detalhe ? ' · ' + detalhe : ''));
  return { id: id };
}

/* ---------- Auxiliares ---------- */

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, COLS[name].length).setValues([COLS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function read_(name) {
  const sh = sheet_(name);
  const values = sh.getDataRange().getDisplayValues();
  const head = values.shift() || [];
  return values
    .filter(r => r[0] !== '')
    .map(r => { const o = {}; head.forEach((k, i) => { o[k] = r[i]; }); return o; });
}

function append_(name, obj) {
  const sh = sheet_(name);
  const row = COLS[name].map(k => safe_(obj[k]));
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, row.length).setNumberFormat('@').setValues([row]);
}

function findRow_(id) {
  if (!id) return null;
  const sh = sheet_('clientes');
  const last = sh.getLastRow();
  if (last < 2) return null;
  const ids = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) {
    if (ids[i][0] === String(id)) return { sh: sh, row: i + 2 };
  }
  return null;
}

function log_(clienteId, acao, detalhe) {
  append_('historico', { id: Utilities.getUuid(), cliente_id: clienteId, acao: acao, detalhe: detalhe, criado_em: now_() });
}

function txt_(v, max) { return String(v == null ? '' : v).trim().slice(0, max); }

// Aceita "2026-12-10" (ou com hora) e devolve "2026-12-10"
function dia_(v) {
  const m = String(v || '').match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : '';
}

// Evita que um texto começando com = + - @ vire fórmula na planilha
function safe_(v) {
  const s = v == null ? '' : String(v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function hoje_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
