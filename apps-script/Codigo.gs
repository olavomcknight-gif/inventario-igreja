/**
 * Inventário da igreja — servidor na Planilha Google.
 *
 * Como instalar (resumo; o passo a passo completo está em PASSO-A-PASSO.md):
 * 1. Crie uma Planilha Google nova.
 * 2. Menu Extensões > Apps Script. Apague o que estiver lá e cole este arquivo inteiro.
 * 3. Troque o CODIGO_ACESSO abaixo por uma senha que você vai passar aos líderes,
 *    e o CODIGO_CHEFE pela senha do Diretor de Patrimônio (só ele muda a situação dos problemas).
 * 4. Implantar > Nova implantação > tipo "App da Web".
 *    Executar como: Eu. Quem pode acessar: Qualquer pessoa.
 * 5. Copie a URL do app da Web (termina em /exec).
 */

const CODIGO_ACESSO = 'TROQUE-ESTE-CODIGO';        // código dos líderes
const CODIGO_CHEFE = 'TROQUE-CODIGO-DO-DIRETOR';   // código do Diretor de Patrimônio (também cadastra itens)
const NOME_PASTA = 'Inventário da igreja - Fotos';
const NOME_PASTA_PROB = 'Inventário da igreja - Problemas';
const ABA = 'Itens';
const ABA_PROB = 'Problemas';

const COLS = [
  ['numero', 'Nº'], ['status', 'Status'], ['descricao', 'Descrição'], ['departamento', 'Departamento'],
  ['serie', 'Série'], ['quantidade', 'Quantidade'], ['tipo', 'Tipo'], ['marca', 'Marca'], ['modelo', 'Modelo'],
  ['condicao', 'Condição'], ['dataAquisicao', 'Data de aquisição'], ['valorAquisicao', 'Valor de aquisição'],
  ['valorMercado', 'Valor de mercado'], ['valorUnitario', 'Valor unitário'], ['fixadaParede', 'Fixada na parede'],
  ['assegurar', 'Assegurar item'], ['local', 'Local'], ['numeroNota', 'Nº nota fiscal'], ['fornecedor', 'Fornecedor'],
  ['obs', 'Observações'], ['lancado', 'Lançado no sistema'], ['pasta', 'Pasta das fotos'],
  ['criadoPor', 'Cadastrado por'], ['criadoEm', 'Cadastrado em'], ['atualizadoEm', 'Atualizado em'],
  ['fotos', 'Fotos (IDs no Drive)'], ['nota', 'Nota fiscal (IDs no Drive)'], ['id', 'ID interno']
];
const KEYS = COLS.map(c => c[0]);
const PCOLS = [
  ['numero', 'Nº'], ['situacao', 'Situação'], ['urgencia', 'Urgência'], ['descricao', 'O que aconteceu'],
  ['onde', 'Onde'], ['departamento', 'Ministério'], ['criadoPor', 'Avisado por'], ['criadoEm', 'Avisado em'],
  ['resolucao', 'O que foi feito'], ['resolvidoEm', 'Resolvido em'], ['atualizadoPor', 'Atualizado por'],
  ['atualizadoEm', 'Atualizado em'], ['pasta', 'Pasta das fotos'], ['fotos', 'Fotos (IDs no Drive)'],
  ['fotosResolucao', 'Fotos da solução (IDs no Drive)'], ['id', 'ID interno']
];
const PKEYS = PCOLS.map(c => c[0]);
const SITUACOES = ['Aberto', 'Em andamento', 'Resolvido'];
const URGENCIAS = ['Pode esperar', 'Precisa de atenção', 'Urgente'];
const BOOL = ['fixadaParede', 'assegurar', 'lancado'];
const LISTS = ['fotos', 'nota', 'fotosResolucao'];
const NUMS = ['numero', 'quantidade', 'valorAquisicao', 'valorMercado', 'valorUnitario'];

function doGet() {
  return out({ ok: true, app: 'inventario' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    req.chefe = req.codigo === CODIGO_CHEFE;
    if (req.codigo !== CODIGO_ACESSO && !req.chefe) return out({ ok: false, erro: 'Código de acesso incorreto.' });
    const acoes = { listar, foto, salvar, lancado, excluir, apagarFoto, salvarProblema, atualizarProblema, excluirProblema };
    const f = acoes[req.acao];
    if (!f) return out({ ok: false, erro: 'Ação desconhecida.' });
    return out(Object.assign({ ok: true }, f(req)));
  } catch (err) {
    return out({ ok: false, erro: String(err && err.message || err) });
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- planilha ---------- */
function aba() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ABA);
  if (!sh) {
    sh = ss.insertSheet(ABA);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS.map(c => c[1])]).setFontWeight('bold').setBackground('#1b5fc1').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), KEYS.length).setNumberFormat('@');
    ['numero', 'quantidade'].forEach(k => sh.getRange(1, KEYS.indexOf(k) + 1, sh.getMaxRows()).setNumberFormat('0'));
    ['valorAquisicao', 'valorMercado', 'valorUnitario'].forEach(k => sh.getRange(1, KEYS.indexOf(k) + 1, sh.getMaxRows()).setNumberFormat('#,##0.00'));
    sh.setColumnWidth(KEYS.indexOf('descricao') + 1, 320);
  }
  return sh;
}

function abaProblemas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ABA_PROB);
  if (!sh) {
    sh = ss.insertSheet(ABA_PROB);
    sh.getRange(1, 1, 1, PCOLS.length).setValues([PCOLS.map(c => c[1])]).setFontWeight('bold').setBackground('#d93b3b').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), PKEYS.length).setNumberFormat('@');
    sh.getRange(1, PKEYS.indexOf('numero') + 1, sh.getMaxRows()).setNumberFormat('0');
    sh.setColumnWidth(PKEYS.indexOf('descricao') + 1, 320);
    sh.setColumnWidth(PKEYS.indexOf('resolucao') + 1, 280);
  }
  return sh;
}

function linhas(sh, keys) {
  keys = keys || KEYS;
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, keys.length).getValues();
}

function paraObjeto(row, keys) {
  const o = {};
  (keys || KEYS).forEach((k, i) => {
    let v = row[i];
    if (v instanceof Date) v = Utilities.formatDate(v, Session.getScriptTimeZone(), k === 'dataAquisicao' ? 'yyyy-MM-dd' : "yyyy-MM-dd'T'HH:mm:ss");
    if (BOOL.indexOf(k) >= 0) v = v === 'Sim' || v === true;
    else if (LISTS.indexOf(k) >= 0) v = String(v || '').split(',').map(s => s.trim()).filter(Boolean);
    else if (NUMS.indexOf(k) >= 0) v = v === '' || v === null ? null : Number(String(v).replace(',', '.'));
    else v = v === null ? '' : String(v);
    o[k] = v;
  });
  return o;
}

function paraLinha(o, keys) {
  return (keys || KEYS).map(k => {
    const v = o[k];
    if (BOOL.indexOf(k) >= 0) return v ? 'Sim' : 'Não';
    if (LISTS.indexOf(k) >= 0) return (v || []).join(',');
    if (NUMS.indexOf(k) >= 0) return v === null || v === undefined || v === '' ? '' : Number(v);
    return v === null || v === undefined ? '' : String(v);
  });
}

function acharLinha(sh, id, keys) {
  const ids = sh.getRange(2, (keys || KEYS).indexOf('id') + 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return -1;
}

/* ---------- drive ---------- */
function pastaRaiz() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('pasta');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const f = DriveApp.createFolder(NOME_PASTA);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  p.setProperty('pasta', f.getId());
  return f;
}

function pastaProblemas() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('pastaProb');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const f = DriveApp.createFolder(NOME_PASTA_PROB);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  p.setProperty('pastaProb', f.getId());
  return f;
}

function nomePasta(o) {
  return ('Nº ' + o.numero + ' - ' + String(o.descricao || '')).slice(0, 90).replace(/[\\/]/g, '-');
}

function moverPara(ids, pasta) {
  (ids || []).forEach(id => { try { DriveApp.getFileById(id).moveTo(pasta); } catch (e) {} });
}

function agora() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss");
}

/* ---------- ações ---------- */
function listar(req) {
  return {
    itens: linhas(aba()).map(r => paraObjeto(r)).filter(o => o.id),
    problemas: linhas(abaProblemas(), PKEYS).map(r => paraObjeto(r, PKEYS)).filter(o => o.id),
    chefe: !!req.chefe
  };
}

/* ---------- problemas ---------- */
function salvarProblema(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = abaProblemas();
    const p = req.problema || {};
    const o = {
      descricao: String(p.descricao || '').trim(),
      onde: String(p.onde || '').trim(),
      departamento: String(p.departamento || '').trim(),
      urgencia: URGENCIAS.indexOf(p.urgencia) >= 0 ? p.urgencia : URGENCIAS[1],
      fotos: [].concat(p.fotos || []),
      fotosResolucao: [],
      situacao: 'Aberto',
      criadoPor: String(p.criadoPor || ''),
      id: Utilities.getUuid()
    };
    if (!o.descricao || !o.onde || !o.departamento) throw new Error('Preencha o que aconteceu, onde e o ministério.');
    const nums = linhas(sh, PKEYS).map(r => Number(r[PKEYS.indexOf('numero')]) || 0);
    o.numero = (nums.length ? Math.max.apply(null, nums) : 0) + 1;
    o.criadoEm = o.atualizadoEm = agora();
    const pasta = pastaProblemas().createFolder(nomePasta(o));
    o.pasta = pasta.getUrl();
    moverPara(o.fotos, pasta);
    sh.appendRow(paraLinha(o, PKEYS));
    return { problema: o };
  } finally {
    lock.releaseLock();
  }
}

function atualizarProblema(req) {
  if (!req.chefe) throw new Error('Só o Diretor de Patrimônio pode mudar a situação.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = abaProblemas();
    const linha = acharLinha(sh, req.id, PKEYS);
    if (linha < 0) throw new Error('Problema não encontrado.');
    const o = paraObjeto(sh.getRange(linha, 1, 1, PKEYS.length).getValues()[0], PKEYS);
    if (SITUACOES.indexOf(req.situacao) < 0) throw new Error('Situação inválida.');
    const antes = o.fotosResolucao || [];
    o.situacao = req.situacao;
    o.resolucao = String(req.resolucao || '').trim();
    o.fotosResolucao = [].concat(req.fotosResolucao || []);
    o.resolvidoEm = o.situacao === 'Resolvido' ? (o.resolvidoEm || agora()) : '';
    o.atualizadoPor = String(req.nome || '');
    o.atualizadoEm = agora();
    let pasta = null;
    try { pasta = DriveApp.getFolderById(String(o.pasta).split('/').pop()); } catch (e) {}
    if (pasta) moverPara(o.fotosResolucao.filter(id => antes.indexOf(id) < 0), pasta);
    antes.filter(id => o.fotosResolucao.indexOf(id) < 0).forEach(id => { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} });
    sh.getRange(linha, 1, 1, PKEYS.length).setValues([paraLinha(o, PKEYS)]);
    return { problema: o };
  } finally {
    lock.releaseLock();
  }
}

function excluirProblema(req) {
  if (!req.chefe) throw new Error('Só o Diretor de Patrimônio pode excluir problemas.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = abaProblemas();
    const linha = acharLinha(sh, req.id, PKEYS);
    if (linha < 0) return {};
    const o = paraObjeto(sh.getRange(linha, 1, 1, PKEYS.length).getValues()[0], PKEYS);
    if (o.pasta) { try { DriveApp.getFolderById(o.pasta.split('/').pop()).setTrashed(true); } catch (e) {} }
    sh.deleteRow(linha);
    return {};
  } finally {
    lock.releaseLock();
  }
}

function foto(req) {
  const bytes = Utilities.base64Decode(req.base64);
  const blob = Utilities.newBlob(bytes, req.tipo || 'image/jpeg', req.nome || 'foto.jpg');
  const f = pastaRaiz().createFile(blob);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { id: f.getId() };
}

function apagarFoto(req) {
  // Só apaga fotos ainda soltas na pasta principal (não ligadas a um item salvo).
  const f = DriveApp.getFileById(req.id);
  const raiz = pastaRaiz().getId();
  const pais = f.getParents();
  while (pais.hasNext()) if (pais.next().getId() === raiz) { f.setTrashed(true); return {}; }
  return {};
}

function salvar(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = aba();
    const agora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss");
    const it = req.item;
    let linha = it.id ? acharLinha(sh, it.id) : -1;
    let antigo = null;
    if (linha > 0) antigo = paraObjeto(sh.getRange(linha, 1, 1, KEYS.length).getValues()[0]);

    const o = {};
    KEYS.forEach(k => o[k] = it[k]);
    o.descricao = String(it.descricao || '').trim();
    o.departamento = String(it.departamento || '').trim();
    if (!o.descricao || !o.departamento) throw new Error('Descrição e departamento são obrigatórios.');
    o.quantidade = Number(it.quantidade) || 1;
    o.valorUnitario = it.valorAquisicao == null || it.valorAquisicao === '' ? null : Number(it.valorAquisicao) / o.quantidade;
    o.atualizadoEm = agora;

    if (antigo) {
      ['id', 'numero', 'criadoEm', 'criadoPor', 'lancado', 'status', 'pasta'].forEach(k => o[k] = antigo[k]);
    } else {
      o.id = Utilities.getUuid();
      const nums = linhas(sh).map(r => Number(r[KEYS.indexOf('numero')]) || 0);
      o.numero = (nums.length ? Math.max.apply(null, nums) : 0) + 1;
      o.criadoEm = agora;
      o.criadoPor = String(it.criadoPor || '');
      o.lancado = false;
      o.status = 'Ativo';
    }

    // pasta do item e organização das fotos
    let pasta = null;
    if (o.pasta) { try { pasta = DriveApp.getFolderById(o.pasta.split('/').pop()); } catch (e) {} }
    if (!pasta) pasta = pastaRaiz().createFolder(nomePasta(o));
    else pasta.setName(nomePasta(o));
    o.pasta = pasta.getUrl();
    const novos = [].concat(o.fotos || [], o.nota || []);
    novos.forEach(id => { try { DriveApp.getFileById(id).moveTo(pasta); } catch (e) {} });
    if (antigo) {
      [].concat(antigo.fotos, antigo.nota).filter(id => novos.indexOf(id) < 0)
        .forEach(id => { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} });
    }

    if (linha > 0) sh.getRange(linha, 1, 1, KEYS.length).setValues([paraLinha(o)]);
    else sh.appendRow(paraLinha(o));
    return { item: o };
  } finally {
    lock.releaseLock();
  }
}

function lancado(req) {
  const sh = aba();
  const linha = acharLinha(sh, req.id);
  if (linha < 0) throw new Error('Item não encontrado.');
  sh.getRange(linha, KEYS.indexOf('lancado') + 1).setValue(req.valor ? 'Sim' : 'Não');
  return {};
}

function excluir(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = aba();
    const linha = acharLinha(sh, req.id);
    if (linha < 0) return {};
    const o = paraObjeto(sh.getRange(linha, 1, 1, KEYS.length).getValues()[0]);
    // Vai para a lixeira do Drive (pode ser restaurado por 30 dias).
    if (o.pasta) { try { DriveApp.getFolderById(o.pasta.split('/').pop()).setTrashed(true); } catch (e) {} }
    sh.deleteRow(linha);
    return {};
  } finally {
    lock.releaseLock();
  }
}
