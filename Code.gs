/**
 * VEGAS VIGILÂNCIA E SEGURANÇA
 * Backend — Solicitação de Troca de Horário / Turno / Posto
 * Banco de dados: Google Sheets | Assinaturas: Google Drive
 */

// ───────────────────────── CONFIG ─────────────────────────
const PLANILHA_ID = '';                 // vazio = usa a planilha vinculada ao projeto
const ABA          = 'Trocas';
const ABA_LISTAS   = 'Listas';
const PASTA_ASSIN  = 'Vegas - Trocas - Assinaturas';
const TZ           = 'America/Sao_Paulo';
const SENHA_PADRAO = 'Vegas4747@';      // gravada em Script Properties no setup()
const WHATS_SUPERVISAO = '5524999999999'; // DDI+DDD+numero, sem sinais

const HEADERS = [
  'Protocolo','Registro','Nome','CPF','Funcao','Telefone',
  'Posto Atual','Turno Atual','Escala',
  'Tipo Troca','Modalidade','Data Origem','Data Destino',
  'Periodo Inicio','Periodo Fim','Turno Destino','Posto Destino',
  'Colega Nome','Colega CPF','Colega Telefone','Colega Posto',
  'Motivo','Assin Solicitante','Assin Colega',
  'Status','Supervisor','Assin Supervisor','Observacao Supervisor','Data Decisao'
];

const LISTAS_PADRAO = {
  Postos: ['Sede Administrativa','Portaria Central','Condomínio Vila Rica','Shopping – Piso L1',
           'Escola Municipal','Indústria – Portão 2','Hospital – Recepção','Ronda Motorizada'],
  Turnos: ['07:00 às 19:00','19:00 às 07:00','07:30 às 19:30','19:30 às 07:30',
           '08:00 às 17:00','Administrativo','Outro'],
  Escalas: ['12x36','12x24','5x2','6x1','44h semanais','Outra'],
  Supervisores: ['Supervisor Operacional','Supervisor de Área','Coordenador Operacional']
};

// ───────────────────────── SETUP ─────────────────────────
function setup() {
  const ss = _ss();
  let sh = ss.getSheetByName(ABA);
  if (!sh) sh = ss.insertSheet(ABA);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
      .setFontWeight('bold').setBackground('#0A0A0A').setFontColor('#E8E8E8');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), HEADERS.length).setNumberFormat('@'); // tudo texto: evita bug de data/hora
  }
  let li = ss.getSheetByName(ABA_LISTAS);
  if (!li) {
    li = ss.insertSheet(ABA_LISTAS);
    const chaves = Object.keys(LISTAS_PADRAO);
    li.getRange(1, 1, 1, chaves.length).setValues([chaves]).setFontWeight('bold');
    chaves.forEach(function (k, i) {
      const v = LISTAS_PADRAO[k].map(function (x) { return [x]; });
      li.getRange(2, i + 1, v.length, 1).setValues(v);
    });
  }
  PropertiesService.getScriptProperties().setProperty('SENHA_PAINEL', SENHA_PADRAO);
  ss.setSpreadsheetTimeZone(TZ);
  return 'setup ok';
}

function _ss() {
  return PLANILHA_ID ? SpreadsheetApp.openById(PLANILHA_ID) : SpreadsheetApp.getActiveSpreadsheet();
}
function _out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function _senhaOk(s) {
  return String(s || '') === String(PropertiesService.getScriptProperties().getProperty('SENHA_PAINEL') || SENHA_PADRAO);
}
function _txt(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'dd/MM/yyyy HH:mm');
  return v === null || v === undefined ? '' : String(v);
}

// ───────────────────────── ROTAS ─────────────────────────
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    switch (p.action) {
      case 'listas': return _out({ ok: true, listas: lerListas_() });
      case 'listar':
        if (!_senhaOk(p.senha)) return _out({ ok: false, erro: 'Senha incorreta.' });
        return _out({ ok: true, dados: listar_() });
      default: return _out({ ok: true, servico: 'Trocas Vegas', versao: '1.0' });
    }
  } catch (err) { return _out({ ok: false, erro: String(err) }); }
}

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'criar')  return _out(criar_(d));
    if (d.action === 'decidir') return _out(decidir_(d));
    return _out({ ok: false, erro: 'Ação desconhecida.' });
  } catch (err) { return _out({ ok: false, erro: String(err) }); }
}

// ───────────────────────── LISTAS ─────────────────────────
function lerListas_() {
  const li = _ss().getSheetByName(ABA_LISTAS);
  if (!li) return LISTAS_PADRAO;
  const v = li.getDataRange().getValues();
  const out = {};
  (v[0] || []).forEach(function (h, c) {
    if (!h) return;
    const col = [];
    for (var r = 1; r < v.length; r++) if (v[r][c] !== '') col.push(String(v[r][c]));
    out[String(h)] = col.length ? col : (LISTAS_PADRAO[h] || []);
  });
  return out;
}

// ───────────────────────── CRIAR ─────────────────────────
function criar_(d) {
  const obrig = ['nome', 'cpf', 'telefone', 'postoAtual', 'turnoAtual', 'tipoTroca', 'modalidade',
                 'motivo', 'colegaNome', 'colegaCpf', 'colegaPosto'];
  for (var i = 0; i < obrig.length; i++) {
    if (!String(d[obrig[i]] || '').trim()) return { ok: false, erro: 'Campo obrigatório ausente: ' + obrig[i] };
  }
  if (!cpfValido_(d.cpf))      return { ok: false, erro: 'CPF do solicitante inválido.' };
  if (!cpfValido_(d.colegaCpf)) return { ok: false, erro: 'CPF do colega inválido.' };
  if (soNum_(d.cpf) === soNum_(d.colegaCpf)) return { ok: false, erro: 'O CPF do colega não pode ser igual ao do solicitante.' };
  if (!d.assinSolicitante) return { ok: false, erro: 'Assinatura do solicitante é obrigatória.' };
  if (!d.assinColega)      return { ok: false, erro: 'Assinatura do colega envolvido é obrigatória.' };
  if (String(d.motivo).trim().length < 15) return { ok: false, erro: 'Descreva o motivo com mais detalhe (mínimo 15 caracteres).' };
  if (d.modalidade === 'Temporária' && !(d.periodoInicio && d.periodoFim))
    return { ok: false, erro: 'Troca temporária exige período (início e fim).' };

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = _ss().getSheetByName(ABA);
    if (!sh) return { ok: false, erro: 'Aba Trocas não encontrada. Rode setup().' };

    // bloqueio de duplicidade: mesmo nome + mesmo tipo + pendente nas últimas 24h
    const dup = duplicada_(sh, d);
    if (dup) return { ok: false, erro: 'Já existe uma solicitação sua em análise (protocolo ' + dup + '). Aguarde a decisão do supervisor.' };

    const protocolo = novoProtocolo_(sh);
    const agora = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm');
    const pasta = pastaAssinaturas_();
    const aSol = salvarAssinatura_(pasta, d.assinSolicitante, protocolo + '-solicitante');
    const aCol = salvarAssinatura_(pasta, d.assinColega, protocolo + '-colega');

    sh.appendRow([
      protocolo, agora, d.nome, formataCpf_(d.cpf), d.funcao || '', d.telefone,
      d.postoAtual, d.turnoAtual, d.escala || '',
      d.tipoTroca, d.modalidade, d.dataOrigem || '', d.dataDestino || '',
      d.periodoInicio || '', d.periodoFim || '', d.turnoDestino || '', d.postoDestino || '',
      d.colegaNome, formataCpf_(d.colegaCpf), d.colegaTelefone || '', d.colegaPosto,
      d.motivo, aSol, aCol,
      'Pendente', '', '', '', ''
    ]);

    const msg = 'Nova solicitação de troca ' + protocolo + '%0A' + encodeURIComponent(d.nome) +
                ' - ' + encodeURIComponent(d.tipoTroca) + ' (' + encodeURIComponent(d.modalidade) + ')' +
                '%0APosto: ' + encodeURIComponent(d.postoAtual);
    return { ok: true, protocolo: protocolo, registro: agora, whatsapp: 'https://wa.me/' + WHATS_SUPERVISAO + '?text=' + msg };
  } finally { lock.releaseLock(); }
}

function duplicada_(sh, d) {
  const n = sh.getLastRow();
  if (n < 2) return null;
  const v = sh.getRange(2, 1, n - 1, HEADERS.length).getValues();
  const alvo = soNum_(d.cpf);
  for (var r = v.length - 1; r >= 0 && r > v.length - 60; r--) {
    if (String(v[r][24]) === 'Pendente' &&
        soNum_(v[r][3]) === alvo &&
        String(v[r][9]) === String(d.tipoTroca)) return String(v[r][0]);
  }
  return null;
}

function soNum_(v) { return String(v || '').replace(/\D/g, ''); }

function formataCpf_(v) {
  const c = soNum_(v);
  return c.length === 11 ? c.slice(0,3)+'.'+c.slice(3,6)+'.'+c.slice(6,9)+'-'+c.slice(9) : String(v || '');
}

function cpfValido_(v) {
  const c = soNum_(v);
  if (c.length !== 11 || /^(\d)\1{10}$/.test(c)) return false;
  for (var t = 9; t < 11; t++) {
    var s = 0;
    for (var i = 0; i < t; i++) s += parseInt(c.charAt(i), 10) * ((t + 1) - i);
    var dig = (s * 10) % 11; if (dig === 10) dig = 0;
    if (dig !== parseInt(c.charAt(t), 10)) return false;
  }
  return true;
}

function novoProtocolo_(sh) {
  const n = sh.getLastRow();
  var max = 0;
  if (n > 1) {
    sh.getRange(2, 1, n - 1, 1).getValues().forEach(function (r) {
      const m = String(r[0]).match(/TRC-(\d+)/);
      if (m) max = Math.max(max, parseInt(m[1], 10));
    });
  }
  return 'TRC-' + ('0000' + (max + 1)).slice(-4);
}

function pastaAssinaturas_() {
  const it = DriveApp.getFoldersByName(PASTA_ASSIN);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PASTA_ASSIN);
}

function salvarAssinatura_(pasta, dataUrl, nome) {
  if (!dataUrl) return '';
  const partes = String(dataUrl).split(',');
  const b64 = partes.length > 1 ? partes[1] : partes[0];
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/png', nome + '.png');
  const f = pasta.createFile(blob);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/uc?id=' + f.getId();
}

// ───────────────────────── DECIDIR ─────────────────────────
function decidir_(d) {
  if (!_senhaOk(d.senha)) return { ok: false, erro: 'Senha incorreta.' };
  if (!d.protocolo) return { ok: false, erro: 'Protocolo não informado.' };
  if (['Aprovada', 'Recusada'].indexOf(d.status) < 0) return { ok: false, erro: 'Status inválido.' };
  if (!String(d.supervisor || '').trim()) return { ok: false, erro: 'Informe o nome do supervisor.' };
  if (!d.assinSupervisor) return { ok: false, erro: 'Assinatura do supervisor é obrigatória.' };
  if (d.status === 'Recusada' && String(d.observacao || '').trim().length < 10)
    return { ok: false, erro: 'Recusa exige justificativa (mínimo 10 caracteres).' };

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = _ss().getSheetByName(ABA);
    const n = sh.getLastRow();
    const protos = sh.getRange(2, 1, n - 1, 1).getValues();
    var linha = -1;
    for (var i = 0; i < protos.length; i++) if (String(protos[i][0]) === String(d.protocolo)) { linha = i + 2; break; }
    if (linha < 0) return { ok: false, erro: 'Protocolo não encontrado.' };
    if (String(sh.getRange(linha, 25).getValue()) !== 'Pendente')
      return { ok: false, erro: 'Esta solicitação já foi decidida.' };

    const url = salvarAssinatura_(pastaAssinaturas_(), d.assinSupervisor, d.protocolo + '-supervisor');
    sh.getRange(linha, 25, 1, 5).setValues([[
      d.status, d.supervisor, url, d.observacao || '',
      Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm')
    ]]);
    return { ok: true, protocolo: d.protocolo, status: d.status };
  } finally { lock.releaseLock(); }
}

// ───────────────────────── LISTAR ─────────────────────────
function listar_() {
  const sh = _ss().getSheetByName(ABA);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues();
  const chaves = ['protocolo','registro','nome','cpf','funcao','telefone',
    'postoAtual','turnoAtual','escala','tipoTroca','modalidade','dataOrigem','dataDestino',
    'periodoInicio','periodoFim','turnoDestino','postoDestino',
    'colegaNome','colegaCpf','colegaTelefone','colegaPosto','motivo','assinSolicitante','assinColega',
    'status','supervisor','assinSupervisor','observacao','dataDecisao'];
  return v.filter(function (r) { return r[0]; }).map(function (r) {
    const o = {};
    chaves.forEach(function (k, i) { o[k] = _txt(r[i]); });
    return o;
  }).reverse();
}
