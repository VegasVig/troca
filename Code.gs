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
  'Cidade Atual','Posto Atual','Turno Atual','Escala',
  'Tipo Troca','Modalidade','Data Origem','Data Destino',
  'Periodo Inicio','Periodo Fim','Turno Destino','Cidade Destino','Posto Destino',
  'Colega Nome','Colega CPF','Colega Telefone','Colega Cidade','Colega Posto',
  'Motivo','Assin Solicitante','Assin Colega',
  'Status','Supervisor','Assin Supervisor','Observacao Supervisor','Data Decisao'
];

const ABA_POSTOS = 'Postos';
const ABA_CARGOS = 'Cargos';

const LISTAS_PADRAO = {
  Turnos: ['12x36 Diurno','12x36 Noturno','5x2 Diurno','5x2 Noturno','8h às 18h'],
  Supervisores: ['Supervisor Operacional','Supervisor de Área','Coordenador Operacional']
};

const CARGOS_PADRAO = {
  'Operacional': ['VIGILANTE','VIGILANTE MOTORISTA','VIGIA','PORTEIRO','CONTROLADOR DE ACESSO','FISCAL','FISCAL DE LOJA','AUXILIAR DE SERVIÇOS GERAIS','AUXILIAR DE SERVIÇOS GERAIS II','ZELADOR','JOVEM APRENDIZ'],
  'Monitoramento': ['OPERADOR DE CFTV','OPERADOR DE CFTV II','ENCARREGADO DE MONITORAMENTO','GERENTE DE MONITORAMENTO'],
  'Alarmes': ['FISCAL DE ALARMES','FISCAL DE ALARMES I','FISCAL DE ALARMES II','OPERADOR DE SISTEMA ELETRONICO DE SEGURANÇA I','OPERADOR DE SISTEMA ELETRONICO DE SEGURANÇA II'],
  'Técnico': ['AUXILIAR TECNICO','AUXILIAR DE INSTALADOR','AUXILIAR DE INSTALADOR I','INSTALADOR DE SISTEMA ELETRONICO I','INSTALADOR DE SISTEMA ELETRONICO II','INSTALADOR DE SISTEMA ELETRONICO III','INSTALADOR/MANTENEDOR DE SISTEMA ELETRONICO II','TECNICO','TECNICO I','TECNICO II','TECNICO III','TECNICO DE MANUTENÇAO ELETRONICO','TECNICO DE MANUTENÇÃO ELETRONICO','TECNICO DE SEGURANÇA','ANALISTA DE SISTEMA DE AUTOMAÇÃO','ENCARREGADO TÉCNICO','SUPERVISOR TECNICO','COORDENADOR TECNICO'],
  'Administrativo': ['ADMINISTRADOR','ASSISTENTE ADMINISTRATIVO','ASSISTENTE DE DEPARTAMENTO PESSOAL','ASSISTENTE FINANCEIRO','ASSISTENTE JURIDICO','ANALISTA JURIDICO','AUXILIAR ADMINISTRATIVO','AUXILIAR DE ESCRITÓRIO','VENDEDOR'],
  'Liderança e gestão': ['SUPERVISOR DE POSTO','SUPERVISOR DE AREA','COORDENADOR DE OPERAÇÕES','COORDENADOR DE RECURSOS OPERACIONAIS','COORDENADOR(A) COMERCIAL','COORDENADOR(A) DE ESTOQUE E SUPRIMENTO','COORDENADOR(A) DE ESTOQUE E SUPRIMENTOS','COORDENADOR(A) DE FROTA','COORDENADOR(A) DE POS VENDAS','COORDENADOR(A) DE TI','COORDENADOR(A) FINANCEIRO','COORDENADORA FINANCEIRA','ENCARREGADO DE RH','ENCARREGADO FINANCEIRO','LIDER DE RH','GERENTE COMERCIAL','GERENTE DE ATENDIMENTO','GERENTE DE ESTOQUE E SUPRIMENTOS','GERENTE DE FROTA','GERENTE DE PÓS VENDAS','GERENTE DE RECURSOS HUMANOS','GERENTE DE TI','GERENTE FINANCEIRO','GESTOR DE SEGURANÇA','SUPERINTENDENTE DE RECURSOS HUMANOS','DIRETOR'],
  'Outro': ['Outra']
};

const POSTOS_PADRAO = {
  'Barra do Piraí': ['MCI Reciclagem','Ceneged BP'],
  'Barra Mansa': ['Royal Centro BM','Royal Boa Vista','Julio BF','Ceneged BM','Transporte Excelsior','Estik Filmes','Estik Filmes ASG','Expresso Massa Falida','Rede Aliança'],
  'Miguel Pereira': ['Ceneged ASG Miguel Pereira'],
  'Niterói': ['Sede Niterói'],
  'Nova Iguaçu': ['Royal'],
  'Pinheiral': ['Norsil','Perfyaço'],
  'Piraí': ["Peter's House",'Mata do Amador'],
  'Porto Real': ['Vila Vitória'],
  'Queimados': ['Lanlimp'],
  'Resende': ['Tachi-S Brasil Porteiro','Tachi-S Brasil Vigilante','Nagumo','Brabus','Zen Cozinha Oriental','Udiaço','Scapini','Royal Campos Elisios','Royal Manejo'],
  'Sapucaia': ['Ceneged Sapucaia'],
  'Três Rios': ['Royal 3 Rios','Ceneged TR'],
  'Valença': ['Ceneged'],
  'Volta Redonda': ['Sede Volta Redonda','Fast Broker','Cicuta','Lauer Engenharia','Administrativo','Área Técnica','Monitoramento','Comercial','Nagumo','Royal Vila Sta Cecilia','Royal Retiro','Royal Sessenta','Royal Aterrado','Royal Amaral Peixoto','Royal São Lucas','Royale','Vincol','Gerdau','Projeto Vida','Edifício Cecisa I','Condomínio Maximum','Sind. Met. Sul Fluminense','A. Abreu Beneficiamento','Arena Emirados','Transporte Excelsior','Economy','Gran Milano']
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
  let po = ss.getSheetByName(ABA_POSTOS);
  if (!po) {
    po = ss.insertSheet(ABA_POSTOS);
    po.getRange(1, 1, 1, 2).setValues([['Cidade', 'Posto']])
      .setFontWeight('bold').setBackground('#0A0A0A').setFontColor('#E8E8E8');
    po.setFrozenRows(1);
    const linhas = [];
    Object.keys(POSTOS_PADRAO).sort().forEach(function (c) {
      POSTOS_PADRAO[c].forEach(function (p) { linhas.push([c, p]); });
    });
    po.getRange(2, 1, linhas.length, 2).setValues(linhas);
    po.setColumnWidth(1, 170); po.setColumnWidth(2, 260);
  }
  let ca = ss.getSheetByName(ABA_CARGOS);
  if (!ca) {
    ca = ss.insertSheet(ABA_CARGOS);
    ca.getRange(1, 1, 1, 2).setValues([['Grupo', 'Cargo']])
      .setFontWeight('bold').setBackground('#0A0A0A').setFontColor('#E8E8E8');
    ca.setFrozenRows(1);
    const lc = [];
    Object.keys(CARGOS_PADRAO).forEach(function (g) {
      CARGOS_PADRAO[g].forEach(function (c) { lc.push([g, c]); });
    });
    ca.getRange(2, 1, lc.length, 2).setValues(lc);
    ca.setColumnWidth(1, 150); ca.setColumnWidth(2, 330);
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
  out.Postos = lerPostos_();
  out.Cargos = lerCargos_();
  return out;
}

function lerCargos_() {
  const ca = _ss().getSheetByName(ABA_CARGOS);
  if (!ca || ca.getLastRow() < 2) return CARGOS_PADRAO;
  const v = ca.getRange(2, 1, ca.getLastRow() - 1, 2).getValues();
  const mapa = {};
  v.forEach(function (r) {
    const g = String(r[0]).trim() || 'Outros', c = String(r[1]).trim();
    if (!c) return;
    if (!mapa[g]) mapa[g] = [];
    if (mapa[g].indexOf(c) < 0) mapa[g].push(c);
  });
  return Object.keys(mapa).length ? mapa : CARGOS_PADRAO;
}

function lerPostos_() {
  const po = _ss().getSheetByName(ABA_POSTOS);
  if (!po || po.getLastRow() < 2) return POSTOS_PADRAO;
  const v = po.getRange(2, 1, po.getLastRow() - 1, 2).getValues();
  const mapa = {};
  v.forEach(function (r) {
    const c = String(r[0]).trim(), p = String(r[1]).trim();
    if (!c || !p) return;
    if (!mapa[c]) mapa[c] = [];
    if (mapa[c].indexOf(p) < 0) mapa[c].push(p);
  });
  return Object.keys(mapa).length ? mapa : POSTOS_PADRAO;
}

// ───────────────────────── CRIAR ─────────────────────────
function criar_(d) {
  const obrig = ['nome', 'cpf', 'funcao', 'telefone', 'cidadeAtual', 'postoAtual', 'turnoAtual',
                 'tipoTroca', 'modalidade', 'motivo', 'colegaNome', 'colegaCpf', 'colegaCidade', 'colegaPosto'];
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
  if (d.tipoTroca === 'Posto por posto' && !(d.cidadeDestino && d.postoDestino))
    return { ok: false, erro: 'Troca de posto exige cidade e posto de destino.' };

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
      d.cidadeAtual, d.postoAtual, d.turnoAtual, escalaDe_(d.turnoAtual),
      d.tipoTroca, d.modalidade, d.dataOrigem || '', d.dataDestino || '',
      d.periodoInicio || '', d.periodoFim || '', d.turnoDestino || '', d.cidadeDestino || '', d.postoDestino || '',
      d.colegaNome, formataCpf_(d.colegaCpf), d.colegaTelefone || '', d.colegaCidade, d.colegaPosto,
      d.motivo, aSol, aCol,
      'Pendente', '', '', '', ''
    ]);

    const msg = 'Nova solicitação de troca ' + protocolo + '%0A' + encodeURIComponent(d.nome) +
                ' - ' + encodeURIComponent(d.tipoTroca) + ' (' + encodeURIComponent(d.modalidade) + ')' +
                '%0APosto: ' + encodeURIComponent(d.postoAtual + ' / ' + d.cidadeAtual);
    return { ok: true, protocolo: protocolo, registro: agora, whatsapp: 'https://wa.me/' + WHATS_SUPERVISAO + '?text=' + msg };
  } finally { lock.releaseLock(); }
}

function duplicada_(sh, d) {
  const n = sh.getLastRow();
  if (n < 2) return null;
  const v = sh.getRange(2, 1, n - 1, HEADERS.length).getValues();
  const alvo = soNum_(d.cpf);
  for (var r = v.length - 1; r >= 0 && r > v.length - 60; r--) {
    if (String(v[r][27]) === 'Pendente' &&
        soNum_(v[r][3]) === alvo &&
        String(v[r][9]) === String(d.tipoTroca)) return String(v[r][0]);
  }
  return null;
}

function soNum_(v) { return String(v || '').replace(/\D/g, ''); }

/** Deriva a escala a partir do horário escolhido: '12x36 Noturno' -> '12x36'. */
function escalaDe_(turno) {
  const s = String(turno || '');
  const m = s.match(/^\s*(\d+\s*x\s*\d+)/);
  if (m) return m[1].replace(/\s/g, '');
  return 'Expediente';
}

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
    if (String(sh.getRange(linha, 28).getValue()) !== 'Pendente')
      return { ok: false, erro: 'Esta solicitação já foi decidida.' };

    const url = salvarAssinatura_(pastaAssinaturas_(), d.assinSupervisor, d.protocolo + '-supervisor');
    sh.getRange(linha, 28, 1, 5).setValues([[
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
    'cidadeAtual','postoAtual','turnoAtual','escala','tipoTroca','modalidade','dataOrigem','dataDestino',
    'periodoInicio','periodoFim','turnoDestino','cidadeDestino','postoDestino',
    'colegaNome','colegaCpf','colegaTelefone','colegaCidade','colegaPosto','motivo','assinSolicitante','assinColega',
    'status','supervisor','assinSupervisor','observacao','dataDecisao'];
  return v.filter(function (r) { return r[0]; }).map(function (r) {
    const o = {};
    chaves.forEach(function (k, i) { o[k] = _txt(r[i]); });
    return o;
  }).reverse();
}
