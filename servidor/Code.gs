/**
 * ENCERRANTE ARLA — Servidor v3 (Google Apps Script, gratuito)
 * Conta Google: apoio.escadabr@gmail.com · projeto "Encerrante ARLA - Servidor"
 *
 * Recebe os registros do app, salva fotos no Drive, grava em "Registros",
 * recalcula "Resumo Auditoria" / "Movimento por Período" e envia e-mails.
 * Configuração (postos, PIN, horários, bicos, obrigatoriedade, líderes, e-mails)
 * é feita pela ÁREA DO ADMINISTRADOR do app e fica nas abas "Config ...".
 *
 * Atualização da v1/v2: rode uma vez a função configurarV3 (migra a aba "Config" antiga).
 * Alterou o código? Implantar > Gerenciar implantações > lápis > Nova versão > Implantar.
 */

var PLANILHA_ID = '1K7kNaSNDY42TLuoDTxqopWkfw3b_jJlisR7Vl8VlAdA';
function SS_() { return SpreadsheetApp.getActive() || SpreadsheetApp.openById(PLANILHA_ID); }

var ABA_REG = 'Registros', ABA_RES = 'Resumo Auditoria', ABA_MOV = 'Movimento por Período', ABA_REC = 'Envios Recusados';
var ABA_CP = 'Config Postos', ABA_CB = 'Config Bicos', ABA_CL = 'Config Líderes', ABA_CG = 'Config Geral';
var ABA_OLD = 'Config';

var CAB_REG = ['ID Registro', 'ID Linha', 'Recebido em', 'Preenchido em (aparelho)', 'Data', 'Turno', 'Posto', 'Líder',
  'Bico', 'Descrição', 'Encerrante Relógio (medidor)', 'Encerrante Fita (B2Click)', 'Sobra/Falta acumulada (Fita − Relógio)',
  'Relógio ilegível', 'Observação do bico', 'Observação geral', 'Foto do medidor', 'Foto da fita', 'Anexos', 'Horas até chegar'];
var C = {}; CAB_REG.forEach(function (h, i) { C[h] = i; });

var CAB_CP = ['Posto', 'PIN', 'Horários de registro', 'E-mails do posto (avisos)', 'E-mails do gerente', 'Ativo', 'Modo da foto (CAMERA/LIVRE)', 'Tolerância (L)', 'E-mail só com alerta'];
var CAB_CB = ['Posto', 'Ordem', 'Bico', 'Descrição', 'Obrigatório nos horários'];
var CAB_CL = ['Posto', 'Líder'];
var CAB_CG = ['Parâmetro', 'Valor', 'Explicação'];
var GERAL_PADRAO = [
  ['EMAIL_AUDITORIA', '', 'E-mails da auditoria: recebem TODOS os envios (separe por vírgula)'],
  ['TOLERANCIA_LITROS', 5, 'Diferença do período acima disso vira ATENÇÃO'],
  ['DIAS_PENDENCIA', 7, 'Quantos dias para trás verificar pendências'],
  ['EMAIL_SO_ALERTAS', 'NÃO', 'SIM = só envia e-mail quando houver alerta'],
  ['FOTO_MODO', 'CAMERA', 'CAMERA = fotos da fita e dos relógios só pela câmera, no ato do registro · LIVRE = pode anexar arquivo/galeria do celular'],
  ['FOTOS_LINK_PUBLICO', 'SIM', 'SIM = foto abre para quem tem o link'],
  ['PASTA_FOTOS_ID', '', 'Preenchido automaticamente'],
  ['MODO_LOGIN', 'PIN_E_CODIGO', 'PIN_E_CODIGO = entra com o PIN do posto (como antes) ou com o código do colaborador · CODIGO = só com o código (login único)']
];
var GERAL_EDITAVEIS = ['EMAIL_AUDITORIA', 'TOLERANCIA_LITROS', 'DIAS_PENDENCIA', 'EMAIL_SO_ALERTAS', 'FOTO_MODO', 'MODO_LOGIN'];

// ======================= UTILITÁRIOS =======================
function str_(v) { return v == null ? '' : String(v).trim(); }
function pad2_(n) { return (n < 10 ? '0' : '') + n; }
function horaTurno_(t) { var m = String(t).match(/\d+/); return m ? Number(m[0]) : 0; }
function normTurno_(t) { var m = String(t || '').match(/(\d{1,2})/); if (!m) return ''; var h = Number(m[1]); return (h >= 0 && h <= 23) ? pad2_(h) + 'h' : ''; }
function lista_(s) { var out = []; String(s || '').split(/[,;\s]+/).forEach(function (x) { var t = normTurno_(x); if (t && out.indexOf(t) < 0) out.push(t); }); return out.sort(function (a, b) { return horaTurno_(a) - horaTurno_(b); }); }
function emails_(s) { return String(s || '').split(/[,;\s]+/).map(function (x) { return x.trim(); }).filter(function (x) { return /.+@.+\..+/.test(x); }); }
function round_(n) { return Math.round(n * 1000) / 1000; }
function isoData_(v) {
  if (v instanceof Date) return v.getFullYear() + '-' + pad2_(v.getMonth() + 1) + '-' + pad2_(v.getDate());
  var s = String(v || ''); var m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})/); if (m) return m[3] + '-' + m[2] + '-' + m[1];
  return s.substring(0, 10);
}
function brData_(iso) { var p = iso.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
function fmtL_(n) { return (n > 0 ? '+' : '') + Utilities.formatString('%.2f', n).replace('.', ',') + ' L'; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function obterAba_(n) { var ss = SS_(); return ss.getSheetByName(n) || ss.insertSheet(n); }
function linhas_(aba) { var sh = SS_().getSheetByName(aba); if (!sh || sh.getLastRow() < 2) return []; return sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(1, sh.getLastColumn())).getValues(); }
function cabecalho_(sh, cab) { sh.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#0a4d9e').setFontColor('#fff').setWrap(true); sh.setFrozenRows(1); }

// ======================= INSTALAÇÃO / MIGRAÇÃO =======================
function configurarPlanilha() { configurarV3(); }

function configurarV3() {
  var ss = SS_();
  ss.setSpreadsheetTimeZone('America/Recife');
  var reg = obterAba_(ABA_REG);
  if (reg.getLastRow() === 0) {
    cabecalho_(reg, CAB_REG);
    reg.getRange('C:D').setNumberFormat('dd/MM/yyyy HH:mm'); reg.getRange('E:E').setNumberFormat('dd/MM/yyyy');
    reg.getRange('K:M').setNumberFormat('#,##0.00'); reg.hideColumns(2);
  }
  if (!ss.getSheetByName(ABA_CP)) migrarConfigAntiga_();
  obterAba_(ABA_RES); obterAba_(ABA_MOV);
  var rec = obterAba_(ABA_REC); if (rec.getLastRow() === 0) rec.appendRow(['Quando', 'Posto', 'Data', 'Turno', 'Líder', 'Motivo', 'PIN digitado']);
  pastaFotos_();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'atualizarResumo') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('atualizarResumo').timeBased().everyHours(1).create();
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ADMIN_HASH')) {
    var inicial = 'arla' + Math.floor(1000 + Math.random() * 9000);
    props.setProperty('ADMIN_HASH', hash_(inicial));
    console.log('SENHA ADMIN INICIAL: ' + inicial + '  (troque na Área do administrador)');
  }
  atualizarResumo();
}

function migrarConfigAntiga_() {
  var ss = SS_(), old = ss.getSheetByName(ABA_OLD);
  var postos = [], params = {};
  if (old && old.getLastRow() > 1) {
    var v = old.getDataRange().getValues();
    for (var i = 1; i < v.length; i++) {
      if (str_(v[i][0])) postos.push({ posto: str_(v[i][0]), bicosTxt: str_(v[i][1]), pin: str_(v[i][2]), emails: str_(v[i][3]) });
      if (str_(v[i][5])) params[str_(v[i][5])] = v[i][6];
    }
  }
  var horarios = lista_(params.TURNOS || '00h, 06h, 12h, 18h');
  var obrig = lista_(params.TURNOS_OBRIGATORIOS || '00h, 06h, 18h');
  var cp = obterAba_(ABA_CP), cb = obterAba_(ABA_CB), cl = obterAba_(ABA_CL), cg = obterAba_(ABA_CG);
  cabecalho_(cp, CAB_CP); cabecalho_(cb, CAB_CB); cabecalho_(cl, CAB_CL); cabecalho_(cg, CAB_CG);
  var lp = [], lb = [], ll = [];
  postos.sort(function (a, b) { return a.posto.localeCompare(b.posto); }).forEach(function (p) {
    lp.push([p.posto, p.pin, horarios.join(', '), p.emails, p.posto === 'Escada BR' ? 'gerente.escada@pichilau.com.br' : '', 'SIM', 'CAMERA', 5, 'NÃO']);
    String(p.bicosTxt).split(',').forEach(function (x, k) {
      x = x.trim(); if (!x) return; var m = x.match(/^([^\s(]+)\s*(?:\((.*)\))?/);
      lb.push([p.posto, k + 1, m ? m[1] : x, m && m[2] ? m[2].trim() : 'ARLA', obrig.join(', ')]);
    });
  });
  // líderes já vistos nos registros
  var vistos = {};
  lerRegistros_().forEach(function (r) { var k = r[C['Posto']] + '|' + str_(r[C['Líder']]); if (str_(r[C['Líder']]) && !vistos[k]) { vistos[k] = 1; ll.push([r[C['Posto']], str_(r[C['Líder']])]); } });
  if (lp.length) cp.getRange(2, 1, lp.length, CAB_CP.length).setValues(lp);
  if (lb.length) cb.getRange(2, 1, lb.length, CAB_CB.length).setValues(lb);
  if (ll.length) cl.getRange(2, 1, ll.length, CAB_CL.length).setValues(ll);
  cp.getRange('B:B').setNumberFormat('@'); cb.getRange('C:C').setNumberFormat('@');
  var lg = GERAL_PADRAO.map(function (g) { var val = params[g[0]] != null && params[g[0]] !== '' ? params[g[0]] : g[1]; return [g[0], val, g[2]]; });
  cg.getRange(2, 1, lg.length, 3).setValues(lg);
  if (old) { old.setName('Config (antiga v1)'); old.hideSheet(); }
}

function onOpen() {
  try { SpreadsheetApp.getUi().createMenu('Encerrante ARLA').addItem('Atualizar resumo agora', 'atualizarResumo').addToUi(); } catch (e) { }
}

// ======================= CONFIGURAÇÃO (leitura/gravação) =======================
function lerConfig_() {
  var geral = {};
  linhas_(ABA_CG).forEach(function (r) { if (str_(r[0])) geral[str_(r[0])] = r[1]; });
  var postos = [], idx = {};
  linhas_(ABA_CP).forEach(function (r) {
    var nome = str_(r[0]); if (!nome || idx[nome]) return;
    var p = { posto: nome, pin: str_(r[1]), horarios: lista_(r[2]), emailsPosto: str_(r[3]), emailsGerente: str_(r[4]), ativo: !/^n/i.test(str_(r[5]) || 'SIM'), bicos: [], lideres: [],
      fotoModo: str_(r[6]), tolerancia: str_(r[7]), soAlertas: str_(r[8]) };
    postos.push(p); idx[nome] = p;
  });
  linhas_(ABA_CB).forEach(function (r) { var p = idx[str_(r[0])]; if (!p || !str_(r[2])) return; p.bicos.push({ ordem: Number(r[1]) || 999, n: str_(r[2]), d: str_(r[3]), obrig: lista_(r[4]) }); });
  linhas_(ABA_CL).forEach(function (r) { var p = idx[str_(r[0])], n = str_(r[1]); if (p && n && p.lideres.indexOf(n) < 0) p.lideres.push(n); });
  postos.forEach(function (p) {
    p.bicos.sort(function (a, b) { return a.ordem - b.ordem; });
    p.obrigatorios = p.horarios.filter(function (h) { return p.bicos.some(function (b) { return b.obrig.indexOf(h) >= 0; }); });
  });
  var cfg = {
    postos: postos, idx: idx, geral: geral,
    tolerancia: Number(geral.TOLERANCIA_LITROS) || 5, diasPend: Number(geral.DIAS_PENDENCIA) || 7,
    email: str_(geral.EMAIL_AUDITORIA), soAlertas: /^s/i.test(str_(geral.EMAIL_SO_ALERTAS)),
    fotoModo: /^l/i.test(str_(geral.FOTO_MODO)) ? 'LIVRE' : 'CAMERA',
    fotosPublicas: !/^n/i.test(str_(geral.FOTOS_LINK_PUBLICO) || 'SIM'),
    modoLogin: /^cod/i.test(str_(geral.MODO_LOGIN)) ? 'CODIGO' : 'PIN_E_CODIGO'
  };
  // regras por posto (vazio = usa o padrão da aba Config Geral)
  postos.forEach(function (p) {
    p.fotoModo = p.fotoModo ? (/^l/i.test(p.fotoModo) ? 'LIVRE' : 'CAMERA') : cfg.fotoModo;
    p.tolerancia = p.tolerancia !== '' && !isNaN(Number(p.tolerancia)) ? Number(p.tolerancia) : cfg.tolerancia;
    p.soAlertas = p.soAlertas ? /^s/i.test(p.soAlertas) : cfg.soAlertas;
  });
  return cfg;
}

function salvarConfig_(conf) {
  if (!conf || !conf.postos || !conf.postos.length) throw new Error('Configuração vazia');
  var nomes = {}, lp = [], lb = [], ll = [];
  conf.postos.forEach(function (p) {
    var nome = str_(p.posto); if (!nome) throw new Error('Há posto sem nome');
    if (nomes[nome.toLowerCase()]) throw new Error('Posto repetido: ' + nome); nomes[nome.toLowerCase()] = 1;
    var hs = lista_((p.horarios || []).join(','));
    var tol = Number(String(p.tolerancia == null ? '' : p.tolerancia).replace(',', '.'));
    lp.push([nome, str_(p.pin), hs.join(', '), emails_(p.emailsPosto).join(', '), emails_(p.emailsGerente).join(', '), p.ativo === false ? 'NÃO' : 'SIM',
      p.fotoModo === 'LIVRE' ? 'LIVRE' : 'CAMERA', isNaN(tol) || p.tolerancia === '' || p.tolerancia == null ? 5 : tol, p.soAlertas ? 'SIM' : 'NÃO']);
    var bs = {};
    (p.bicos || []).forEach(function (b, k) {
      var n = str_(b.n); if (!n) throw new Error('Bico sem número no posto ' + nome);
      if (bs[n]) throw new Error('Bico ' + n + ' repetido no posto ' + nome); bs[n] = 1;
      var ob = lista_((b.obrig || []).join(',')).filter(function (h) { return hs.indexOf(h) >= 0; });
      lb.push([nome, k + 1, n, str_(b.d), ob.join(', ')]);
    });
    var ls = {};
    (p.lideres || []).forEach(function (l) { l = str_(l); if (l && !ls[l.toLowerCase()]) { ls[l.toLowerCase()] = 1; ll.push([nome, l]); } });
  });
  var escrever = function (aba, cab, linhas, textoCols) {
    var sh = obterAba_(aba); sh.clear(); cabecalho_(sh, cab);
    (textoCols || []).forEach(function (c) { sh.getRange(1, c, Math.max(2, linhas.length + 1), 1).setNumberFormat('@'); });
    if (linhas.length) sh.getRange(2, 1, linhas.length, cab.length).setValues(linhas);
  };
  escrever(ABA_CP, CAB_CP, lp, [2]); escrever(ABA_CB, CAB_CB, lb, [3]); escrever(ABA_CL, CAB_CL, ll);
  if (conf.geral) {
    var cg = obterAba_(ABA_CG), v = cg.getDataRange().getValues();
    GERAL_EDITAVEIS.forEach(function (k) {
      if (!(k in conf.geral)) return;
      var val = k === 'EMAIL_AUDITORIA' ? emails_(conf.geral[k]).join(', ') : conf.geral[k];
      var achou = false;
      for (var i = 1; i < v.length; i++) if (v[i][0] === k) { cg.getRange(i + 1, 2).setValue(val); achou = true; }
      if (!achou) cg.appendRow([k, val, '']);
    });
  }
}

function configAdmin_(cfg) {
  return {
    postos: cfg.postos.map(function (p) {
      return { posto: p.posto, pin: p.pin, horarios: p.horarios, emailsPosto: p.emailsPosto, emailsGerente: p.emailsGerente, ativo: p.ativo,
        fotoModo: p.fotoModo, tolerancia: p.tolerancia, soAlertas: p.soAlertas,
        bicos: p.bicos.map(function (b) { return { n: b.n, d: b.d, obrig: b.obrig }; }), lideres: p.lideres };
    }),
    geral: { EMAIL_AUDITORIA: cfg.email, TOLERANCIA_LITROS: cfg.tolerancia, DIAS_PENDENCIA: cfg.diasPend, EMAIL_SO_ALERTAS: cfg.soAlertas ? 'SIM' : 'NÃO', FOTO_MODO: cfg.fotoModo, MODO_LOGIN: cfg.modoLogin }
  };
}

// ======================= SEGURANÇA =======================
function hash_(s) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s) + '|encerrante-arla', Utilities.Charset.UTF_8);
  return Utilities.base64Encode(d);
}
function bloqueado_(chave) { var n = Number(CacheService.getScriptCache().get('tent_' + chave) || 0); return n >= 6; }
function falhou_(chave) { var c = CacheService.getScriptCache(), k = 'tent_' + chave; c.put(k, String(Number(c.get(k) || 0) + 1), 900); }
function checarAdmin_(senha) {
  if (LU_PESSOA_ && LU_PESSOA_.admin) return '';   // administrador entrou pelo login único
  if (bloqueado_('admin')) return 'Muitas tentativas. Aguarde 15 minutos.';
  var h = PropertiesService.getScriptProperties().getProperty('ADMIN_HASH');
  if (!h || hash_(senha || '') !== h) { falhou_('admin'); return 'Senha do administrador incorreta.'; }
  return '';
}

// ======================= WEB =======================
function doGet(e) {
  var a = (e && e.parameter && e.parameter.action) || '';
  if (a === 'config') return json_(configLegada_());
  if (a === 'postos') return json_(listaPostos_());
  return json_({ ok: true, app: 'Encerrante ARLA', versao: 3.5, hora: new Date().toISOString() });
}

function doPost(e) {
  try {
    var b = JSON.parse(e.postData.contents);
    var lu = luAcao_(b, 'encerrante'); if (lu) return json_(lu);   // login único (3.4)
    LU_PESSOA_ = b.tok ? luSessao_(b.tok) : null;
    switch (b.action) {
      case 'loginLU': return json_(loginLU_(b.posto));
      case 'registrar': return json_(b.tok ? registrarLU_(b.registro) : registrar_(b.registro, b.pin));
      case 'postos': return json_(listaPostos_());
      case 'loginPosto': return json_(loginPosto_(b.posto, b.pin));
      case 'adminLogin': return json_(adminLogin_(b.senha));
      case 'adminSalvar': return json_(adminSalvar_(b.senha, b.config, b.novaSenha, b.novoEmailAdmin));
      case 'adminEsqueci': return json_(adminEsqueci_());
      case 'adminRedefinir': return json_(adminRedefinir_(b.codigo, b.novaSenha));
    }
    return json_({ ok: false, erro: 'Ação desconhecida', definitivo: true });
  } catch (err) {
    return json_({ ok: false, erro: 'Falha no servidor: ' + err.message });
  }
}

function listaPostos_() {
  var cfg = lerConfig_();
  return { ok: true, modoLogin: cfg.modoLogin, postos: cfg.postos.filter(function (p) { return p.ativo; }).map(function (p) { return p.posto; }) };
}

function loginPosto_(posto, pin) {
  var cfg = lerConfig_(), p = cfg.idx[str_(posto)];
  if (cfg.modoLogin === 'CODIGO') return { ok: false, erro: 'Este app agora usa só o login com o código do colaborador. Toque em "Entrar com meu código".', soCodigo: true };
  if (!p || !p.ativo) return { ok: false, erro: 'Posto não encontrado.' };
  var ch = 'posto_' + p.posto;
  if (bloqueado_(ch)) return { ok: false, erro: 'Muitas tentativas. Aguarde 15 minutos.' };
  if (p.pin && str_(pin) !== p.pin) { falhou_(ch); return { ok: false, erro: 'PIN incorreto.' }; }
  return infoPosto_(p, cfg);
}

function infoPosto_(p, cfg) {
  var mov = calcularMovimento_(lerRegistros_(), cfg).filter(function (m) { return m.posto === p.posto; });
  var ult = {};
  mov.forEach(function (m) {
    if (m.ilegivel || m.relogio === '' || m.relogio == null) return;
    var at = ult[m.bico], ch = m.dataISO + '|' + pad2_(horaTurno_(m.turno));
    if (!at || ch >= at.chave) ult[m.bico] = { relogio: m.relogio, fita: m.fita, quando: m.dataBR + ' ' + m.turno, chave: ch };
  });
  var regs = {}, lista = [];
  mov.forEach(function (m) {
    var r = regs[m.idRegistro]; if (!r) { r = regs[m.idRegistro] = { data: m.dataBR, iso: m.dataISO, turno: m.turno, lider: m.lider, bicos: 0, alertas: 0 }; lista.push(r); }
    r.bicos++; if (m.status !== 'OK') r.alertas++;
  });
  lista.sort(function (a, b) { var x = a.iso + pad2_(horaTurno_(a.turno)), y = b.iso + pad2_(horaTurno_(b.turno)); return x < y ? 1 : x > y ? -1 : 0; });
  var pend = calcularPendencias_(mov, { postos: [p], diasPend: 3 }, new Date());
  return {
    ok: true, posto: p.posto, temPin: !!p.pin, horarios: p.horarios, obrigatorios: p.obrigatorios,
    bicos: p.bicos.map(function (b) { return { n: b.n, d: b.d, obrig: b.obrig }; }), lideres: p.lideres,
    tolerancia: p.tolerancia, fotoModo: p.fotoModo, modoLogin: cfg.modoLogin, ultimas: ult, ultimosRegistros: lista.slice(0, 8), pendencias: pend, atualizado: new Date().toISOString()
  };
}

function configLegada_() { // app v1
  var cfg = lerConfig_(), turnos = [];
  cfg.postos.forEach(function (p) { p.horarios.forEach(function (h) { if (turnos.indexOf(h) < 0) turnos.push(h); }); });
  turnos.sort(function (a, b) { return horaTurno_(a) - horaTurno_(b); });
  var mov = calcularMovimento_(lerRegistros_(), cfg), ult = {};
  mov.forEach(function (m) {
    if (m.ilegivel || m.relogio === '' || m.relogio == null) return;
    ult[m.posto] = ult[m.posto] || {}; var ch = m.dataISO + '|' + pad2_(turnos.indexOf(m.turno));
    var at = ult[m.posto][m.bico]; if (!at || ch >= at.chave) ult[m.posto][m.bico] = { relogio: m.relogio, fita: m.fita, quando: m.dataBR + ' ' + m.turno, chave: ch };
  });
  return { ok: true, postos: cfg.postos.filter(function (p) { return p.ativo; }).map(function (p) { return { posto: p.posto, bicos: p.bicos.map(function (b) { return { n: b.n, d: b.d }; }), temPin: !!p.pin }; }), turnos: turnos, tolerancia: cfg.tolerancia, ultimas: ult };
}

function adminLogin_(senha) {
  var e = checarAdmin_(senha); if (e) return { ok: false, erro: e };
  return { ok: true, config: configAdmin_(lerConfig_()), emailAdmin: emailAdmin_() };
}

function adminSalvar_(senha, conf, novaSenha, novoEmailAdmin) {
  var e = checarAdmin_(senha); if (e) return { ok: false, erro: e };
  if (novaSenha && String(novaSenha).length < 6) return { ok: false, erro: 'A nova senha precisa ter pelo menos 6 caracteres.' };
  var novoEmail = str_(novoEmailAdmin).toLowerCase();
  if (novoEmail && !/^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$/.test(novoEmail)) return { ok: false, erro: 'E-mail do administrador inválido.' };
  var props = PropertiesService.getScriptProperties(), emailAntigo = emailAdmin_();
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    salvarConfig_(conf);
    if (novaSenha) props.setProperty('ADMIN_HASH', hash_(novaSenha));
    if (novoEmail && novoEmail !== emailAntigo) props.setProperty('ADMIN_EMAIL', novoEmail);
  } finally { lock.releaseLock(); }
  var trocouEmail = !!novoEmail && novoEmail !== emailAntigo;
  if (novaSenha) avisarAdmin_(emailAdmin_(), 'Senha do administrador alterada', 'A senha da Área do administrador do app Encerrante ARLA foi alterada pelo próprio app.');
  if (trocouEmail) {
    var txt = 'O e-mail do administrador do app Encerrante ARLA foi alterado de ' + emailAntigo + ' para ' + novoEmail + '.\nA partir de agora, a recuperação de senha ("Esqueci a senha") envia o código para ' + novoEmail + '.';
    avisarAdmin_(emailAntigo, 'E-mail do administrador alterado', txt);
    avisarAdmin_(novoEmail, 'Você agora é o administrador do Encerrante ARLA', txt + '\n\nApp: https://apoio-escada.github.io/encerrante-arla/  (menu ☰ > Área do administrador)');
  }
  try { atualizarResumo(); } catch (x) { }
  return { ok: true, config: configAdmin_(lerConfig_()), emailAdmin: emailAdmin_(), senhaAlterada: !!novaSenha, emailAlterado: trocouEmail };
}

// ---------- recuperação de senha do administrador ----------
var EMAIL_ADMIN_PADRAO = 'apoio.escada@pichilau.com.br';
function emailAdmin_() { return str_(PropertiesService.getScriptProperties().getProperty('ADMIN_EMAIL')) || EMAIL_ADMIN_PADRAO; }
function mascara_(em) { var p = String(em).split('@'); return p[0].slice(0, 3) + '***@' + (p[1] || ''); }
function avisarAdmin_(para, assunto, texto) {
  try { MailApp.sendEmail({ to: para, subject: '[Encerrante ARLA] ' + assunto, body: texto + '\n\nData: ' + Utilities.formatDate(new Date(), 'America/Recife', 'dd/MM/yyyy HH:mm') + '\nSe não foi você, redefina a senha pelo app (Esqueci a senha).' }); } catch (x) { console.log('avisarAdmin_: ' + x.message); }
}

function adminEsqueci_() {
  var c = CacheService.getScriptCache();
  if (c.get('rec_espera')) return { ok: false, erro: 'Um código acabou de ser enviado. Confira o e-mail (e o lixo eletrônico) ou aguarde 2 minutos para pedir outro.' };
  var cod = String(Math.floor(100000 + Math.random() * 900000)), para = emailAdmin_();
  c.put('rec_cod', hash_('rec|' + cod), 1800); c.put('rec_espera', '1', 120); c.remove('tent_recup');
  MailApp.sendEmail({ to: para, subject: '[Encerrante ARLA] Código para redefinir a senha do administrador',
    body: 'Código: ' + cod + '\n\nDigite este código no app (menu ☰ > Área do administrador > Esqueci a senha) e crie a nova senha.\nVale por 30 minutos e só pode ser usado uma vez.\n\nSe você não pediu, ignore este e-mail: a senha atual continua valendo.' });
  return { ok: true, para: mascara_(para) };
}

function adminRedefinir_(codigo, novaSenha) {
  if (bloqueado_('recup')) return { ok: false, erro: 'Muitas tentativas. Peça um novo código daqui a 15 minutos.' };
  if (!novaSenha || String(novaSenha).length < 6) return { ok: false, erro: 'A nova senha precisa ter pelo menos 6 caracteres.' };
  var c = CacheService.getScriptCache(), h = c.get('rec_cod');
  if (!h) return { ok: false, erro: 'Código expirado ou não solicitado. Toque em "Enviar código" novamente.' };
  if (hash_('rec|' + str_(codigo)) !== h) { falhou_('recup'); return { ok: false, erro: 'Código incorreto.' }; }
  PropertiesService.getScriptProperties().setProperty('ADMIN_HASH', hash_(novaSenha));
  c.remove('rec_cod'); c.remove('tent_admin'); c.remove('tent_recup');
  avisarAdmin_(emailAdmin_(), 'Senha do administrador redefinida', 'A senha da Área do administrador foi redefinida com o código enviado por e-mail.');
  return { ok: true };
}

/** Emergência: rode no editor do Apps Script para enviar o código ao e-mail do administrador. */
function enviarCodigoAdmin() { console.log(JSON.stringify(adminEsqueci_())); }

// ======================= REGISTRAR =======================
function registrar_(r, pin) {
  var res;
  try { res = registrarInterno_(r, pin); }
  catch (e) { logRecusa_(r, pin, 'Erro no servidor: ' + e.message); throw e; }
  if (!res.ok) logRecusa_(r, pin, res.erro);
  else console.log('OK ' + (r && r.posto) + ' ' + (r && r.data) + ' ' + (r && r.turno) + ' ' + (r && r.lider) + (res.duplicado ? ' (duplicado)' : ''));
  return res;
}
function logRecusa_(r, pin, motivo) {
  console.warn('RECUSADO: ' + motivo + ' | ' + (r && r.posto) + ' ' + (r && r.data) + ' ' + (r && r.turno) + ' ' + (r && r.lider));
  try {
    var sh = obterAba_(ABA_REC);
    if (sh.getLastRow() === 0) sh.appendRow(['Quando', 'Posto', 'Data', 'Turno', 'Líder', 'Motivo', 'PIN digitado']);
    sh.appendRow([new Date(), r && r.posto, r && r.data, r && r.turno, r && r.lider, motivo, pin ? String(pin).length + ' dígito(s)' : 'vazio']);
  } catch (e) { }
}

function registrarInterno_(r, pin) {
  if (!r || !r.id || !r.posto || !r.data || !r.turno || !r.bicos || !r.bicos.length) return { ok: false, erro: 'Registro incompleto', definitivo: true };
  var cfg = lerConfig_();
  var posto = cfg.idx[r.posto];
  if (!posto) return { ok: false, erro: 'Posto "' + r.posto + '" não existe na configuração', definitivo: true };
  if (posto.pin && String(pin || '') !== posto.pin) return { ok: false, erro: 'PIN do posto incorreto. Corrija em Menu › Trocar posto e toque em "Tentar de novo".', definitivo: true };

  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = obterAba_(ABA_REG);
    if (sh.getLastRow() > 1) {
      var achou = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(r.id).matchEntireCell(true).findNext();
      if (achou) return { ok: true, id: r.id, duplicado: true, alertas: [] };
    }
    var dp = String(r.data).split('-');
    var dataObj = new Date(Number(dp[0]), Number(dp[1]) - 1, Number(dp[2]));
    var pasta = subpasta_(pastaFotos_(), r.posto, r.data.substring(0, 7));
    var base = r.data + '_' + r.turno + '_' + r.posto.replace(/[^\wÀ-ú]+/g, '-');
    var linksFita = (r.fotosFita || []).map(function (d, i) { return salvarFoto_(pasta, d, base + '_FITA' + (i + 1) + '.jpg', cfg.fotosPublicas); });
    var linksAnexos = (r.anexos || []).map(function (d, i) { return salvarFoto_(pasta, d, base + '_ANEXO' + (i + 1) + '.jpg', cfg.fotosPublicas); });
    var recebido = new Date(), preenchido = r.preenchidoEm ? new Date(r.preenchidoEm) : '';
    var atraso = preenchido ? Math.round((recebido - preenchido) / 36e5 * 10) / 10 : '';
    var linhas = r.bicos.map(function (b) {
      var foto = b.foto ? salvarFoto_(pasta, b.foto, base + '_BICO' + b.bico + '.jpg', cfg.fotosPublicas) : '';
      var rel = (b.ilegivel || b.relogio == null) ? '' : Number(b.relogio);
      var fit = b.fita == null ? '' : Number(b.fita);
      return [r.id, r.id + '-' + b.bico, recebido, preenchido, dataObj, r.turno, r.posto, r.lider || '',
        String(b.bico), b.descricao || '', rel, fit, (rel === '' || fit === '') ? '' : Math.round((fit - rel) * 1000) / 1000,
        b.ilegivel ? 'SIM' : 'NÃO', b.obs || '', r.obsGeral || '', foto, linksFita.join('\n'), linksAnexos.join('\n'), atraso];
    });
    var ini = sh.getLastRow() + 1;
    sh.getRange(ini, 1, linhas.length, CAB_REG.length).setValues(linhas);
    sh.getRange(ini, C['Bico'] + 1, linhas.length, 1).setNumberFormat('@');
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }

  var res = atualizarResumo();
  var meus = res.mov.filter(function (m) { return m.idRegistro === r.id; });
  var alertas = [];
  meus.forEach(function (m) { if (m.status !== 'OK') alertas.push('Bico ' + m.bico + ': ' + m.status + (m.difPeriodo !== '' ? ' (dif. período ' + fmtL_(m.difPeriodo) + ')' : '')); });
  var faltando = posto.bicos.filter(function (b) { return b.obrig.indexOf(r.turno) >= 0 && !r.bicos.some(function (x) { return String(x.bico) === b.n; }); }).map(function (b) { return b.n; });
  if (faltando.length) alertas.push('Faltou bico obrigatório: ' + faltando.join(', '));
  try { enviarEmail_(r, meus, alertas, cfg, posto); } catch (e) { console.warn('E-mail: ' + e); }
  return { ok: true, id: r.id, alertas: alertas };
}

function salvarFoto_(pasta, dataUrl, nome, publica) {
  try {
    var b64 = String(dataUrl).split(',').pop();
    var f = pasta.createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', nome));
    if (publica) { try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { } }
    return f.getUrl();
  } catch (e) { return 'ERRO FOTO: ' + e.message; }
}
function pastaFotos_() {
  var cg = obterAba_(ABA_CG);
  if (cg.getLastRow() === 0) { cabecalho_(cg, CAB_CG); cg.getRange(2, 1, GERAL_PADRAO.length, 3).setValues(GERAL_PADRAO); }
  var v = cg.getDataRange().getValues();
  for (var i = 0; i < v.length; i++) if (v[i][0] === 'PASTA_FOTOS_ID') {
    if (v[i][1]) { try { return DriveApp.getFolderById(String(v[i][1])); } catch (e) { } }
    var nova = DriveApp.createFolder('Encerrante ARLA - Fotos'); cg.getRange(i + 1, 2).setValue(nova.getId()); return nova;
  }
  var p = DriveApp.createFolder('Encerrante ARLA - Fotos'); cg.appendRow(['PASTA_FOTOS_ID', p.getId(), 'Preenchido automaticamente']); return p;
}
function subpasta_(pai, a, b) {
  var p = pai;
  [a, b].forEach(function (n) { var it = p.getFoldersByName(n); p = it.hasNext() ? it.next() : p.createFolder(n); });
  return p;
}

// ======================= CÁLCULOS =======================
function lerRegistros_() {
  var sh = SS_().getSheetByName(ABA_REG);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, CAB_REG.length).getValues();
}

/** Uma linha por bico, com a diferença em relação à leitura anterior do mesmo posto/bico. */
function calcularMovimento_(rows, cfg) {
  var lin = rows.filter(function (r) { return r[C['ID Registro']]; }).map(function (r) {
    var iso = isoData_(r[C['Data']]), turno = String(r[C['Turno']]), ord = horaTurno_(turno);
    var rec = r[C['Recebido em']] instanceof Date ? r[C['Recebido em']].getTime() : 0;
    return {
      idRegistro: r[C['ID Registro']], dataISO: iso, dataBR: brData_(iso), turno: turno, ordemTurno: ord,
      chave: iso + '|' + pad2_(ord) + '|' + (1e13 + rec), posto: String(r[C['Posto']]), lider: r[C['Líder']],
      bico: String(r[C['Bico']]), descricao: r[C['Descrição']], relogio: r[C['Encerrante Relógio (medidor)']],
      fita: r[C['Encerrante Fita (B2Click)']], ilegivel: r[C['Relógio ilegível']] === 'SIM',
      obs: [r[C['Observação do bico']], r[C['Observação geral']]].filter(String).join(' | '),
      fotoMedidor: r[C['Foto do medidor']], fotoFita: String(r[C['Foto da fita']] || '').split('\n')[0],
      anexo: String(r[C['Anexos']] || '').split('\n')[0], nAnexos: String(r[C['Anexos']] || '').split('\n').filter(String).length,
      atraso: r[C['Horas até chegar']]
    };
  });
  lin.sort(function (a, b) { return a.posto < b.posto ? -1 : a.posto > b.posto ? 1 : (a.bico < b.bico ? -1 : a.bico > b.bico ? 1 : (a.chave < b.chave ? -1 : a.chave > b.chave ? 1 : 0)); });
  var ant = {};
  lin.forEach(function (m) {
    var k = m.posto + '|' + m.bico, p = ant[k];
    var temRel = m.relogio !== '' && m.relogio != null && !m.ilegivel, temFita = m.fita !== '' && m.fita != null;
    m.acumulada = (temRel && temFita) ? round_(m.fita - m.relogio) : '';
    m.anterior = p ? p.dataBR + ' ' + p.turno : '';
    m.dRel = (p && temRel && p.temRel) ? round_(m.relogio - p.relogio) : '';
    m.dFita = (p && temFita && p.temFita) ? round_(m.fita - p.fita) : '';
    m.difPeriodo = (m.dRel !== '' && m.dFita !== '') ? round_(m.dFita - m.dRel) : '';
    var st = 'OK';
    if (!m.fotoMedidor || String(m.fotoMedidor).indexOf('ERRO') === 0) st = 'SEM FOTO';
    if (m.ilegivel) st = 'RELÓGIO ILEGÍVEL';
    else if ((m.dRel !== '' && m.dRel < 0) || (m.dFita !== '' && m.dFita < 0)) st = 'ENCERRANTE REGREDIU';
    else if (m.difPeriodo !== '' && Math.abs(m.difPeriodo) > ((cfg.idx && cfg.idx[m.posto]) ? cfg.idx[m.posto].tolerancia : cfg.tolerancia)) st = m.difPeriodo > 0 ? 'ATENÇÃO: SOBRA' : 'ATENÇÃO: FALTA';
    m.status = st; m.temRel = temRel; m.temFita = temFita;
    ant[k] = { dataBR: m.dataBR, turno: m.turno, relogio: temRel ? m.relogio : (p ? p.relogio : ''), fita: temFita ? m.fita : (p ? p.fita : ''), temRel: temRel || !!(p && p.temRel), temFita: temFita || !!(p && p.temFita) };
  });
  return lin;
}

/** Horários com bico obrigatório sem registro, ou registro sem algum bico obrigatório. */
function calcularPendencias_(mov, cfg, agora) {
  var feitos = {}, inicio = {};
  mov.forEach(function (m) {
    var k = m.posto + '|' + m.dataISO + '|' + m.turno; (feitos[k] = feitos[k] || {})[m.bico] = 1;
    if (!inicio[m.posto] || m.dataISO < inicio[m.posto]) inicio[m.posto] = m.dataISO;
  });
  var out = [];
  for (var d = 0; d < cfg.diasPend; d++) {
    var dia = new Date(agora.getFullYear(), agora.getMonth(), agora.getDate() - d), iso = isoData_(dia);
    cfg.postos.forEach(function (p) {
      if (p.ativo === false || !inicio[p.posto] || iso < inicio[p.posto]) return;
      (p.obrigatorios || []).forEach(function (t) {
        var limite = new Date(dia.getFullYear(), dia.getMonth(), dia.getDate(), horaTurno_(t) + 2);
        if (limite > agora) return;
        var feito = feitos[p.posto + '|' + iso + '|' + t];
        var horas = Math.floor((agora - limite) / 36e5) + 2;
        if (!feito) { out.push({ posto: p.posto, dataBR: brData_(iso), turno: t, horas: horas, status: 'SEM REGISTRO', faltando: '' }); return; }
        var falt = p.bicos.filter(function (b) { return b.obrig.indexOf(t) >= 0 && !feito[b.n]; }).map(function (b) { return b.n; });
        if (falt.length) out.push({ posto: p.posto, dataBR: brData_(iso), turno: t, horas: horas, status: 'FALTOU BICO', faltando: falt.join(', ') });
      });
    });
  }
  return out;
}

// ======================= RESUMO =======================
function atualizarResumo() {
  var cfg = lerConfig_();
  var mov = calcularMovimento_(lerRegistros_(), cfg);
  var agora = new Date();
  var pend = calcularPendencias_(mov, cfg, agora);
  escreverMovimento_(mov);
  escreverResumo_(mov, pend, cfg, agora);
  return { mov: mov, pend: pend };
}

function corStatus_(s) {
  s = String(s);
  if (s === 'OK') return '#e5f5ec';
  if (s.indexOf('ATENÇÃO') === 0 || s === 'RELÓGIO ILEGÍVEL' || s === 'SEM FOTO' || s === 'FALTOU BICO') return '#fff3dc';
  if (s === 'SEM REGISTRO' || s === 'ENCERRANTE REGREDIU') return '#fdeceb';
  return '#ffffff';
}

function escreverMovimento_(mov) {
  var sh = obterAba_(ABA_MOV);
  if (sh.getFilter()) sh.getFilter().remove();
  sh.clear();
  var cab = ['Data', 'Turno', 'Posto', 'Bico', 'Descrição', 'Líder', 'Relógio', 'Fita (B2Click)', 'Sobra/Falta acumulada',
    'Leitura anterior', 'Δ Relógio (L vendidos no medidor)', 'Δ Fita (L vendidos no B2Click)', 'Diferença do período (ΔFita − ΔRelógio)', 'Status', 'Observação', 'Foto medidor', 'Foto fita', 'Anexos', 'Horas até chegar'];
  var linhas = mov.slice().map(function (m) {
    return [m.dataBR, m.turno, m.posto, m.bico, m.descricao, m.lider, m.relogio, m.fita, m.acumulada, m.anterior, m.dRel, m.dFita, m.difPeriodo, m.status, m.obs,
      m.fotoMedidor ? '=HYPERLINK("' + m.fotoMedidor + '";"ver")' : '', m.fotoFita ? '=HYPERLINK("' + m.fotoFita + '";"ver")' : '', m.anexo ? '=HYPERLINK("' + m.anexo + '";"' + m.nAnexos + ' anexo(s)")' : '', m.atraso];
  });
  linhas.sort(function (a, b) { var x = isoData_(a[0]) + pad2_(horaTurno_(a[1])), y = isoData_(b[0]) + pad2_(horaTurno_(b[1])); return x < y ? 1 : x > y ? -1 : 0; });
  cabecalho_(sh, cab);
  if (linhas.length) {
    sh.getRange(2, 1, linhas.length, cab.length).setValues(linhas);
    sh.getRange(2, 7, linhas.length, 3).setNumberFormat('#,##0.00');
    sh.getRange(2, 11, linhas.length, 3).setNumberFormat('+#,##0.00;-#,##0.00;0');
    sh.getRange(2, 14, linhas.length, 1).setBackgrounds(linhas.map(function (l) { return [corStatus_(l[13])]; }));
    sh.getRange(1, 1, linhas.length + 1, cab.length).createFilter();
  }
}

function escreverResumo_(mov, pend, cfg, agora) {
  var sh = obterAba_(ABA_RES);
  sh.clear();
  var tz = SS_().getSpreadsheetTimeZone();
  sh.getRange(1, 1).setValue('RESUMO PARA AUDITORIA — ENCERRANTES DE ARLA').setFontSize(14).setFontWeight('bold');
  sh.getRange(2, 1).setValue('Atualizado em ' + Utilities.formatDate(agora, tz, 'dd/MM/yyyy HH:mm') + ' · tolerância por posto (Config Postos) · Sobra(+)/Falta(−) = Fita B2Click − Relógio').setFontColor('#5d6873');
  var r = 4;
  var limite7 = isoData_(new Date(agora.getFullYear(), agora.getMonth(), agora.getDate() - 6));
  var porBico = {};
  mov.forEach(function (m) { var k = m.posto + '|' + m.bico; var x = porBico[k] = porBico[k] || { ult: null, soma7: 0, alertas7: 0, n7: 0 }; x.ult = m; if (m.dataISO >= limite7) { x.n7++; if (m.difPeriodo !== '') x.soma7 += m.difPeriodo; if (m.status !== 'OK') x.alertas7++; } });
  var ativos = cfg.postos.filter(function (p) { return p.ativo; });
  var cab1 = ['Posto', 'Bico', 'Descrição', 'Obrigatório', 'Último registro', 'Líder', 'Relógio', 'Fita (B2Click)', 'Sobra/Falta acumulada', 'Dif. último período', 'Dif. somada 7 dias', 'Registros 7 dias', 'Alertas 7 dias', 'Status atual'];
  var l1 = [];
  ativos.forEach(function (p) {
    p.bicos.forEach(function (b) {
      var x = porBico[p.posto + '|' + b.n], ob = b.obrig.join(', ') || '—';
      if (!x) { l1.push([p.posto, b.n, b.d, ob, '—', '', '', '', '', '', '', 0, 0, 'SEM REGISTRO']); return; }
      var u = x.ult;
      l1.push([p.posto, b.n, b.d || u.descricao, ob, u.dataBR + ' ' + u.turno, u.lider, u.relogio, u.fita, u.acumulada, u.difPeriodo, round_(x.soma7), x.n7, x.alertas7, u.status]);
    });
  });
  r = bloco_(sh, r, '1) SITUAÇÃO ATUAL POR BICO', cab1, l1, 14);
  r++;
  var cab2 = ['Posto', 'Data', 'Horário', 'Atraso (h)', 'Status', 'Bicos faltando'];
  var l2 = pend.map(function (p) { return [p.posto, p.dataBR, p.turno, p.horas, p.status, p.faltando]; });
  if (!l2.length) l2 = [['Nenhuma pendência nos últimos ' + cfg.diasPend + ' dias', '', '', '', 'OK', '']];
  r = bloco_(sh, r, '2) PENDÊNCIAS — horários com bico obrigatório sem registro', cab2, l2, 5);
  r++;
  var cab3 = ['Data', 'Turno', 'Posto', 'Bico', 'Líder', 'Δ Relógio', 'Δ Fita', 'Diferença do período', 'Status', 'Observação', 'Foto medidor'];
  var l3 = mov.filter(function (m) { return m.status !== 'OK' && m.dataISO >= limite7; }).reverse().map(function (m) {
    return [m.dataBR, m.turno, m.posto, m.bico, m.lider, m.dRel, m.dFita, m.difPeriodo, m.status, m.obs, m.fotoMedidor ? '=HYPERLINK("' + m.fotoMedidor + '";"ver")' : ''];
  });
  if (!l3.length) l3 = [['Sem alertas nos últimos 7 dias', '', '', '', '', '', '', '', 'OK', '', '']];
  r = bloco_(sh, r, '3) ALERTAS DOS ÚLTIMOS 7 DIAS', cab3, l3, 9);
  r++;
  var mes = isoData_(agora).substring(0, 7);
  var cab4 = ['Posto', 'Registros no mês', 'Líderes que registraram', 'Litros vendidos (relógio)', 'Litros vendidos (fita)', 'Diferença do mês', 'Alertas no mês'];
  var l4 = ativos.map(function (p) {
    var ms = mov.filter(function (m) { return m.posto === p.posto && m.dataISO.substring(0, 7) === mes; });
    var regs = {}, lid = {}, dr = 0, df = 0, al = 0;
    ms.forEach(function (m) { regs[m.idRegistro] = 1; if (m.lider) lid[String(m.lider).trim()] = 1; if (m.dRel !== '' && m.dFita !== '') { dr += m.dRel; df += m.dFita; } if (m.status !== 'OK') al++; });
    return [p.posto, Object.keys(regs).length, Object.keys(lid).join(', '), round_(dr), round_(df), round_(df - dr), al];
  });
  r = bloco_(sh, r, '4) CONSOLIDADO DO MÊS (' + mes.split('-').reverse().join('/') + ')', cab4, l4, 0);
  sh.setColumnWidth(1, 120); sh.setColumnWidths(2, 13, 112); sh.setFrozenRows(2);
}

function bloco_(sh, r, titulo, cab, linhas, colStatus) {
  sh.getRange(r, 1).setValue(titulo).setFontWeight('bold').setFontColor('#0a4d9e').setFontSize(12);
  sh.getRange(r + 1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#0a4d9e').setFontColor('#fff').setWrap(true);
  if (linhas.length) {
    sh.getRange(r + 2, 1, linhas.length, cab.length).setValues(linhas);
    if (colStatus) sh.getRange(r + 2, colStatus, linhas.length, 1).setBackgrounds(linhas.map(function (l) { return [corStatus_(l[colStatus - 1])]; }));
  }
  return r + 2 + linhas.length;
}

// ======================= E-MAIL =======================
function enviarEmail_(r, meus, alertas, cfg, posto) {
  var para = [];
  [cfg.email, posto.emailsPosto, posto.emailsGerente].forEach(function (s) { emails_(s).forEach(function (e) { if (para.indexOf(e) < 0) para.push(e); }); });
  if (!para.length) return;
  if ((posto.soAlertas != null ? posto.soAlertas : cfg.soAlertas) && !alertas.length) return;
  var td = 'style="border:1px solid #ccc;padding:4px 8px"';
  var linhas = meus.map(function (m) {
    return '<tr><td ' + td + '>' + m.bico + '</td><td ' + td + '>' + m.relogio + '</td><td ' + td + '>' + m.fita + '</td><td ' + td + '>' + (m.acumulada === '' ? '' : fmtL_(m.acumulada)) + '</td><td ' + td + '>' + (m.difPeriodo === '' ? '—' : fmtL_(m.difPeriodo)) + '</td><td ' + td + ' bgcolor="' + corStatus_(m.status) + '">' + m.status + '</td><td ' + td + '>' + (m.fotoMedidor ? '<a href="' + m.fotoMedidor + '">foto</a>' : '') + '</td><td ' + td + '>' + (m.obs || '') + '</td></tr>';
  }).join('');
  var html = '<p><b>' + r.posto + '</b> — ' + brData_(r.data) + ' ' + r.turno + ' — líder: ' + (r.lider || '') + '</p>' +
    (alertas.length ? '<p style="color:#b42318"><b>Alertas:</b><br>' + alertas.join('<br>') + '</p>' : '') +
    '<table style="border-collapse:collapse;font-family:Arial;font-size:13px"><tr><th ' + td + '>Bico</th><th ' + td + '>Relógio</th><th ' + td + '>Fita B2Click</th><th ' + td + '>Sobra/Falta acum.</th><th ' + td + '>Dif. período</th><th ' + td + '>Status</th><th ' + td + '>Foto</th><th ' + td + '>Obs.</th></tr>' + linhas + '</table>' +
    (r.obsGeral ? '<p>Obs. geral: ' + r.obsGeral + '</p>' : '') +
    (meus.length && meus[0].fotoFita ? '<p><a href="' + meus[0].fotoFita + '">Foto da fita B2Click</a></p>' : '') +
    (meus.length && meus[0].nAnexos ? '<p>Anexos: ' + meus[0].nAnexos + ' imagem(ns) — <a href="' + meus[0].anexo + '">abrir o 1º</a></p>' : '');
  MailApp.sendEmail({ to: para.join(','), subject: 'Encerrante ARLA – ' + r.posto + ' – ' + brData_(r.data) + ' ' + r.turno + (alertas.length ? ' [ATENÇÃO]' : ''), htmlBody: html, name: 'Encerrante ARLA' });
}

// ======================= LOGIN ÚNICO (3.4 – 06/12/2026) =======================
// O líder entra com o código do colaborador (login único do Parciais). O registro sai no nome dele e o PIN do posto
// deixa de ser pedido (o PIN antigo ainda é aceito para registros que já estavam na fila dos aparelhos).
var LU_PESSOA_ = null;
function luPlanilha_() { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('PARCIAIS_PLANILHA_ID') || '1mhCKpcluyXdppkSQNPDhqAadE8ezsWtKFYNmcA72Nmc'); }
function luNomePosto_(s) { return luNorm_(s).replace(/\b(posto|pichilau|br)\b/g, ' ').replace(/\s+/g, ' ').trim(); }
/** Postos do Encerrante que a pessoa pode usar: admin = todos; demais = o posto com o mesmo nome do posto dela no Parciais. */
function postosLU_(p, cfg) {
  var ativos = cfg.postos.filter(function (x) { return x.ativo; }).map(function (x) { return x.posto; });
  if (p.admin) return ativos;
  var c = luCfgs_()[p.posto] || {}, alvo = luNomePosto_(c.nome || '');
  var l = ativos.filter(function (n) { var a = luNomePosto_(n); return alvo && a && (a === alvo || a.indexOf(alvo) >= 0 || alvo.indexOf(a) >= 0); });
  if (!l.length && ativos.length === 1) l = ativos;
  return l;
}
function pessoaEncerrante_() {
  var p = LU_PESSOA_;
  if (!p) return { erro: { ok: false, erro: 'SESSAO', msg: 'Sua sessão terminou. Entre de novo.', definitivo: true } };
  if (!p.admin && !(p.perfis && p.perfis.encerrante)) return { erro: { ok: false, erro: 'Seu cadastro não faz registro de encerrante (só líderes e gerente). Fale com o gerente.', definitivo: true } };
  return { p: p };
}
function loginLU_(postoEscolhido) {
  var x = pessoaEncerrante_(); if (x.erro) return x.erro;
  var p = x.p, cfg = lerConfig_(), lista = postosLU_(p, cfg);
  if (!lista.length) return { ok: false, erro: 'Nenhum posto do Encerrante corresponde ao seu posto no Parciais. Fale com o administrador.' };
  var esc = postoEscolhido && lista.indexOf(str_(postoEscolhido)) >= 0 ? str_(postoEscolhido) : (lista.length === 1 ? lista[0] : '');
  if (!esc) return { ok: true, escolher: lista, nome: p.nome };
  var r = infoPosto_(cfg.idx[esc], cfg); r.nome = p.nome; r.codigo = p.codigo; r.postosLU = lista; r.admin = !!p.admin;
  return r;
}
function registrarLU_(r) {
  var x = pessoaEncerrante_();
  if (x.erro) { var e = x.erro; e.erro = e.erro === 'SESSAO' ? 'Sua sessão terminou. Entre de novo no app e toque em "Tentar de novo".' : e.erro; logRecusa_(r, '', e.erro); return e; }
  var p = x.p, cfg = lerConfig_();
  if (!r || postosLU_(p, cfg).indexOf(str_(r.posto)) < 0) { logRecusa_(r, '', 'Sem acesso a este posto (' + p.codigo + ')'); return { ok: false, erro: 'Seu login não tem acesso ao posto ' + (r && r.posto) + '.', definitivo: true }; }
  r.lider = p.admin ? (r.lider || 'Administrador') : p.nome;
  var posto = cfg.idx[str_(r.posto)];
  return registrar_(r, posto ? posto.pin : '');
}
/* ===================== LOGIN ÚNICO 1.0.0 (Postos Pichilau) =====================
 * Mesmo arquivo nos servidores do Parciais, Comanda, Troca de Óleo e Encerrante ARLA.
 * Senhas e sessões ficam na planilha "Parciais de Venda – Controle" (abas LoginSenhas e LoginSessoes).
 * Cada servidor define luPlanilha_() (a planilha do Parciais) e chama luAcao_(pedido, 'app') no doPost.
 * Login = código do colaborador (cadastro do Parciais) ou "admin". Sessão sem prazo: só termina em Sair,
 * ao trocar a senha ou quando o colaborador é desativado.
 * Frentista, caixa e trocador: PIN de 4 números. Líder, gerente, triagem e admin: senha de 6 ou mais.
 */
const LU_VERSAO = '1.0.0';
const LU_ABAS = {
  LoginSenhas: ['Codigo', 'Nome', 'Posto', 'Alg', 'Sal', 'Hash', 'Extra', 'TrocarSenha', 'Erros', 'BloqueadoAte', 'Apelidos', 'AlteradoEm', 'Ativo'],
  LoginSessoes: ['Token', 'Codigo', 'Pessoa', 'Criada', 'UltimoUso', 'App', 'Aparelho']
};
const LU_APELIDO_ATE = '2027-01-10';   // logins antigos (ex.: mauricio) aceitos até esta data
const LU_MAX_ERROS = 5, LU_BLOQUEIO_MIN = 15;

function luAgora_() { return Utilities.formatDate(new Date(), 'America/Recife', 'yyyy-MM-dd HH:mm:ss'); }
function luNorm_(s) { return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim(); }
function luSha_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8); }
function luB64_(s) { return Utilities.base64Encode(luSha_(s)); }
function luHex_(s) { return luSha_(s).map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join(''); }
/** Confere a senha contra um hash. Algoritmos: C (novo/Comanda), T (Troca), P (usuário do Parciais), PA (admin do Parciais). */
function luConfere_(h, senha) {
  if (!h || !h.hash) return false;
  senha = String(senha);
  if (h.alg === 'C') return luB64_(h.sal + '|' + senha) === h.hash;
  if (h.alg === 'T') return luHex_(h.sal + '|' + senha) === h.hash;
  if (h.alg === 'P') return luB64_('parciais|u|' + h.sal + '|' + senha) === h.hash;
  if (h.alg === 'PA') return luB64_('parciais|' + senha) === h.hash;
  return false;
}
function luNovoHash_(senha) { const sal = Utilities.getUuid().replace(/-/g, '').slice(0, 16); return { alg: 'C', sal: sal, hash: luB64_(sal + '|' + senha) }; }

/* ---------- planilha ---------- */
let LU_SS_ = null;
function luSS_() { return LU_SS_ || (LU_SS_ = luPlanilha_()); }
function luAba_(n) {
  const ss = luSS_(); let sh = ss.getSheetByName(n);
  if (!sh) { sh = ss.insertSheet(n); sh.getRange('A:Z').setNumberFormat('@'); sh.getRange(1, 1, 1, LU_ABAS[n].length).setValues([LU_ABAS[n]]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function luLer_(n) {
  const sh = luAba_(n), last = sh.getLastRow(); if (last < 2) return [];
  const cab = LU_ABAS[n], v = sh.getRange(2, 1, last - 1, cab.length).getValues();
  return v.map(function (r, i) { const o = { _l: i + 2 }; cab.forEach(function (c, k) { o[c] = r[k] === null || r[k] === undefined ? '' : String(r[k]); }); return o; });
}
function luGravar_(n, o) {
  const sh = luAba_(n), cab = LU_ABAS[n], row = cab.map(function (c) { return o[c] === undefined || o[c] === null ? '' : String(o[c]); });
  if (o._l) sh.getRange(o._l, 1, 1, cab.length).setValues([row]); else { sh.appendRow(row); o._l = sh.getLastRow(); }
  return o;
}
function luTrava_(f) { const l = LockService.getScriptLock(); l.waitLock(20000); try { return f(); } finally { l.releaseLock(); } }

/* ---------- quem é a pessoa (cadastro do Parciais) ---------- */
function luLinhasParciais_(nome) {
  const sh = luSS_().getSheetByName(nome); if (!sh || sh.getLastRow() < 2) return { cab: [], rows: [] };
  const v = sh.getDataRange().getValues(); return { cab: v[0].map(function (c) { return String(c).trim(); }), rows: v.slice(1) };
}
function luCfgs_() {
  const c = CacheService.getScriptCache(), em = c.get('lu_cfgs');
  if (em) { try { return JSON.parse(em); } catch (e) { } }
  const t = luLinhasParciais_('Config'), o = {};
  t.rows.forEach(function (r) { try { const j = JSON.parse(r[1]); o[String(r[0])] = { nome: j.nome || '', colaboradores: (j.colaboradores || []).map(function (k) { return { cod: String(k.cod || '').trim(), nome: k.nome || '', funcao: k.funcao || '', lider: k.lider || '', ativo: k.ativo !== false }; }), emailCodigos: j.emailCodigos || {}, gerenteEmail: (j.destinos && j.destinos.gerente && j.destinos.gerente.email) || '' }; } catch (e) { } });
  try { const s = JSON.stringify(o); if (s.length < 90000) c.put('lu_cfgs', s, 300); } catch (e) { }
  return o;
}
function luUsuariosParciais_() {
  const t = luLinhasParciais_('Usuarios'), i = function (n) { return t.cab.indexOf(n); };
  return t.rows.map(function (r) { return { usuario: String(r[i('Usuario')] || '').trim(), posto: String(r[i('Posto')] || ''), nome: String(r[i('Nome')] || ''), lider: String(r[i('LiderId')] || ''), papel: String(r[i('Papel')] || 'lider'), ativo: String(r[i('Ativo')]) !== 'NAO', codigo: i('Codigo') >= 0 ? String(r[i('Codigo')] || '').trim() : '' }; });
}
/** Perfil de cada app a partir do papel (Usuarios do Parciais) e da função (colaboradores). */
function luPerfis_(papel, funcao) {
  const f = luNorm_(funcao);
  if (papel === 'admin') return { parciais: 'admin', comanda: 'ADMIN', troca: 'ADMIN', encerrante: 'admin' };
  if (papel === 'gerente' || /gerente/.test(f)) return { parciais: papel === 'gerente' ? 'gerente' : 'pista', comanda: 'GERENTE', troca: 'GERENTE', encerrante: 'gerente' };
  if (papel === 'lider' || /lider|chefe|supervisor|encarregad/.test(f)) return { parciais: papel === 'lider' ? 'lider' : 'pista', comanda: 'LIDER', troca: 'IMPORTACAO', encerrante: 'lider' };
  if (papel === 'triagem' || /triagem/.test(f)) return { parciais: papel === 'triagem' ? 'triagem' : 'pista', comanda: 'CAIXA', troca: 'IMPORTACAO', encerrante: '' };
  if (/caixa/.test(f)) return { parciais: 'pista', comanda: 'CAIXA', troca: 'CAIXA', encerrante: '' };
  if (/troca|lubrific/.test(f)) return { parciais: 'pista', comanda: 'FRENTISTA', troca: 'TROCADOR', encerrante: '' };
  return { parciais: 'pista', comanda: 'FRENTISTA', troca: '', encerrante: '' };
}
/** Devolve a pessoa do código, ou null se não existe/inativa. */
function luPessoa_(codigo) {
  codigo = String(codigo || '').trim().toLowerCase();
  if (!codigo) return null;
  if (codigo === 'admin') return { codigo: 'admin', nome: 'Administrador', posto: '*', funcao: 'Administrador', papel: 'admin', usuario: 'admin', lider: '', admin: true, tipo: 'senha', perfis: luPerfis_('admin', '') };
  const cfgs = luCfgs_(); let col = null, posto = '';
  Object.keys(cfgs).forEach(function (p) { cfgs[p].colaboradores.forEach(function (k) { if (!col && k.cod.toLowerCase() === codigo) { col = k; posto = p; } }); });
  const us = luUsuariosParciais_().filter(function (u) { return u.codigo.toLowerCase() === codigo; })[0] || null;
  if (col && !col.ativo && !(us && us.ativo)) return null;
  if (!col && !(us && us.ativo)) return null;
  const papel = us && us.ativo ? us.papel : '';
  const funcao = col ? col.funcao : (papel === 'gerente' ? 'Gerente' : papel === 'triagem' ? 'Triagem' : 'Líder');
  const p = {
    codigo: col ? col.cod : us.codigo, nome: (col && col.nome) || (us && us.nome) || codigo, posto: posto || (us && us.posto) || '',
    funcao: funcao, papel: papel, usuario: papel ? us.usuario : '', lider: (us && papel ? us.lider : '') || (col ? col.lider : ''), admin: false
  };
  p.perfis = luPerfis_(papel, funcao);
  p.tipo = /^(gerente|lider|triagem)$/.test(papel) || /^(GERENTE|LIDER)$/.test(p.perfis.comanda) ? 'senha' : 'pin';
  return p;
}
function luRegraSenha_(tipo, nova) {
  nova = String(nova || '');
  if (tipo === 'pin') { if (!/^\d{4}$/.test(nova)) return 'O PIN tem 4 números.'; if (/^(\d)\1{3}$|^1234$|^4321$|^0123$/.test(nova)) return 'PIN fácil demais. Escolha outro.'; return ''; }
  return nova.length < 6 ? 'A senha precisa ter 6 caracteres ou mais.' : '';
}

/* ---------- senhas ---------- */
function luLinhaSenha_(codigo, comApelido) {
  codigo = String(codigo || '').trim().toLowerCase();
  const l = luLer_('LoginSenhas');
  let r = l.filter(function (x) { return x.Codigo.toLowerCase() === codigo; })[0];
  if (!r && comApelido && luAgora_().slice(0, 10) <= LU_APELIDO_ATE) r = l.filter(function (x) { return x.Apelidos && x.Apelidos.toLowerCase().split(',').map(function (s) { return s.trim(); }).indexOf(codigo) >= 0; })[0];
  return r || null;
}
function luCandidatos_(r) {
  const c = []; if (r.Hash) c.push({ alg: r.Alg || 'C', sal: r.Sal, hash: r.Hash });
  try { (JSON.parse(r.Extra || '[]') || []).forEach(function (h) { c.push(h); }); } catch (e) { }
  return c;
}
function luDefinirHash_(r, senha, trocar) {
  const h = luNovoHash_(senha); r.Alg = h.alg; r.Sal = h.sal; r.Hash = h.hash; r.Extra = ''; r.TrocarSenha = trocar ? 'SIM' : 'NAO'; r.Erros = '0'; r.BloqueadoAte = ''; r.AlteradoEm = luAgora_();
}
function luMascara_(e) { const m = String(e || '').match(/^(.{2})(.*)(@.*)$/); return m ? m[1] + '***' + m[3] : ''; }

/* ---------- sessões ---------- */
function luCriarSessao_(p, app, aparelho) {
  const tok = 'U' + Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  const ag = luAgora_();
  luGravar_('LoginSessoes', { Token: tok, Codigo: p.codigo, Pessoa: JSON.stringify(p), Criada: ag, UltimoUso: ag, App: app || '', Aparelho: String(aparelho || '').slice(0, 120) });
  return tok;
}
/** Pessoa da sessão (ou null). Guarda 5 min no cache deste servidor. */
function luSessao_(tok) {
  tok = String(tok || '');
  if (!/^U[0-9a-f]{40}$/.test(tok)) return null;
  const c = CacheService.getScriptCache(), k = 'lus_' + tok, em = c.get(k);
  if (em) { try { return JSON.parse(em); } catch (e) { } }
  const sh = luAba_('LoginSessoes'), f = sh.getRange('A:A').createTextFinder(tok).matchEntireCell(true).findNext();
  if (!f) return null;
  const row = sh.getRange(f.getRow(), 1, 1, LU_ABAS.LoginSessoes.length).getValues()[0];
  let p = null; try { p = JSON.parse(String(row[2])); } catch (e) { return null; }
  const ag = luAgora_();
  if (String(row[4]).slice(0, 10) !== ag.slice(0, 10)) { try { sh.getRange(f.getRow(), 5).setValue(ag); } catch (e) { } }
  try { c.put(k, JSON.stringify(p), 300); } catch (e) { }
  return p;
}
function luApagarSessoes_(filtro) {
  const sh = luAba_('LoginSessoes'), l = luLer_('LoginSessoes').filter(filtro).map(function (x) { return x._l; }).sort(function (a, b) { return b - a; });
  l.forEach(function (n) { sh.deleteRow(n); });
  return l.length;
}
/** Encerra as sessões de quem foi desativado no Parciais (o Parciais chama ao salvar o cadastro). */
function luLimparInativos_() {
  CacheService.getScriptCache().remove('lu_cfgs');
  const vistos = {};
  return luApagarSessoes_(function (s) { if (s.Codigo === 'admin') return false; if (!(s.Codigo in vistos)) vistos[s.Codigo] = !!luPessoa_(s.Codigo); return !vistos[s.Codigo]; });
}

/* ---------- ações (sem login, exceto as marcadas) ---------- */
function luAcao_(b, app) {
  const A = String(b.action || b.acao || '');
  if (A.indexOf('lu') !== 0) return null;
  try {
    if (A === 'luLogin') return luLogin_(b, app);
    if (A === 'luPedirCodigo') return luPedirCodigo_(b);
    if (A === 'luRedefinir') return luRedefinir_(b, app);
    const p = luSessao_(b.tok);
    if (!p) return { erro: 'SESSAO', msg: 'Sua sessão terminou. Entre de novo.' };
    if (A === 'luSessao') return { ok: true, pessoa: p };
    if (A === 'luSair') { luTrava_(function () { luApagarSessoes_(function (s) { return s.Token === b.tok; }); }); CacheService.getScriptCache().remove('lus_' + b.tok); return { ok: true }; }
    if (A === 'luTrocar') return luTrocar_(p, b);
    if (A === 'luDefinir') return luDefinir_(p, b);
    if (A === 'luSituacao') return luSituacao_(p, b);
    return { erro: 'Ação desconhecida: ' + A };
  } catch (e) { return { erro: 'Erro no login: ' + String(e && e.message || e).slice(0, 150) }; }
}
function luLogin_(b, app) {
  const cod0 = String(b.codigo || '').trim().toLowerCase(), senha = String(b.senha || '');
  if (!cod0 || !senha) return { erro: 'Digite o código e a senha.' };
  return luTrava_(function () {
    let r = luLinhaSenha_(cod0, true);
    const codigo = r ? r.Codigo.toLowerCase() : cod0, apelido = r && codigo !== cod0;
    const p = luPessoa_(codigo);
    if (!p) return { erro: 'Código não encontrado ou inativo no cadastro do Parciais. Fale com o gerente.' };
    if (r && r.Ativo === 'NAO') return { erro: 'Acesso bloqueado. Fale com o gerente.' };
    const cands = r ? luCandidatos_(r) : [];
    if (!cands.length) return { erro: 'PRIMEIRO_ACESSO', msg: 'Primeiro acesso: toque em "Primeiro acesso / esqueci" para criar ' + (p.tipo === 'pin' ? 'seu PIN.' : 'sua senha.'), tipo: p.tipo, codigo: p.codigo };
    const ag = luAgora_();
    if (r.BloqueadoAte && r.BloqueadoAte > ag) return { erro: 'Muitas tentativas erradas. Tente de novo às ' + r.BloqueadoAte.slice(11, 16) + ' ou peça ao gerente uma senha nova.' };
    const ok = cands.filter(function (h) { return luConfere_(h, senha); })[0];
    if (!ok) {
      r.Erros = String((+r.Erros || 0) + 1);
      if (+r.Erros >= LU_MAX_ERROS) { r.BloqueadoAte = Utilities.formatDate(new Date(Date.now() + LU_BLOQUEIO_MIN * 60000), 'America/Recife', 'yyyy-MM-dd HH:mm:ss'); r.Erros = '0'; }
      luGravar_('LoginSenhas', r);
      return { erro: r.BloqueadoAte > ag ? 'Muitas tentativas erradas. Bloqueado por ' + LU_BLOQUEIO_MIN + ' minutos.' : 'Código ou senha incorretos.' };
    }
    if (ok.alg !== 'C' || r.Extra) { r.Alg = 'C'; r.Sal = Utilities.getUuid().replace(/-/g, '').slice(0, 16); r.Hash = luB64_(r.Sal + '|' + senha); r.Extra = ''; }
    r.Erros = '0'; r.BloqueadoAte = ''; r.Nome = p.nome; r.Posto = p.posto;
    luGravar_('LoginSenhas', r);
    const tok = luCriarSessao_(p, app, b.aparelho);
    return { ok: true, tok: tok, pessoa: p, trocar: r.TrocarSenha === 'SIM', apelido: apelido ? p.codigo : '' };
  });
}
function luDestinoCodigo_(p) {
  if (p.admin) return 'apoio.escada@pichilau.com.br';
  const c = luCfgs_()[p.posto] || {}, e = c.emailCodigos || {};
  return String(e[p.tipo] || e.senha || c.gerenteEmail || 'apoio.escada@pichilau.com.br').split(/[;,\s]+/).filter(function (x) { return /@/.test(x); })[0] || 'apoio.escada@pichilau.com.br';
}
function luPedirCodigo_(b) {
  const r0 = luLinhaSenha_(b.codigo, true), codigo = r0 ? r0.Codigo : String(b.codigo || '').trim().toLowerCase();
  const p = luPessoa_(codigo);
  if (!p) return { erro: 'Código não encontrado ou inativo no cadastro do Parciais. Fale com o gerente.' };
  const c = CacheService.getScriptCache();
  if (c.get('lucw_' + p.codigo)) return { erro: 'Já enviei um código há pouco. Espere 1 minuto.' };
  const cod = String(Math.floor(100000 + Math.random() * 900000)), para = luDestinoCodigo_(p);
  c.put('luc_' + p.codigo, JSON.stringify({ h: luB64_('cod|' + cod), t: 0 }), 15 * 60); c.put('lucw_' + p.codigo, '1', 60);
  MailApp.sendEmail({ to: para, subject: 'Código de acesso de ' + p.nome + ' (' + p.codigo + '): ' + cod,
    htmlBody: '<p>Código para criar ou trocar ' + (p.tipo === 'pin' ? 'o PIN' : 'a senha') + ' de <b>' + p.nome + '</b> (código ' + p.codigo + ') nos apps do posto:</p><p style="font-size:28px;font-weight:bold;letter-spacing:4px">' + cod + '</p><p>Vale 15 minutos. Entregue só para a própria pessoa. Se ninguém pediu, ignore.</p>' });
  return { ok: true, msg: 'Código enviado para ' + luMascara_(para) + ' (vale 15 minutos). Peça o código a quem recebe esse e-mail.', tipo: p.tipo, codigo: p.codigo };
}
function luRedefinir_(b, app) {
  const r0 = luLinhaSenha_(b.codigo, true), codigo = r0 ? r0.Codigo : String(b.codigo || '').trim().toLowerCase();
  const p = luPessoa_(codigo); if (!p) return { erro: 'Código não encontrado.' };
  const c = CacheService.getScriptCache(), k = 'luc_' + p.codigo; let j = null; try { j = JSON.parse(c.get(k) || 'null'); } catch (e) { }
  if (!j) return { erro: 'Código vencido ou não pedido. Peça outro.' };
  if (luB64_('cod|' + String(b.cod || '').replace(/\D/g, '')) !== j.h) { j.t++; if (j.t >= 5) c.remove(k); else c.put(k, JSON.stringify(j), 15 * 60); return { erro: j.t >= 5 ? 'Muitas tentativas. Peça outro código.' : 'Código incorreto.' }; }
  const regra = luRegraSenha_(p.tipo, b.nova); if (regra) return { erro: regra };
  c.remove(k);
  return luTrava_(function () {
    const r = luLinhaSenha_(p.codigo, false) || { Codigo: p.codigo, Ativo: 'SIM', Apelidos: '' };
    r.Nome = p.nome; r.Posto = p.posto; luDefinirHash_(r, b.nova, false); luGravar_('LoginSenhas', r);
    luApagarSessoes_(function (s) { return s.Codigo.toLowerCase() === p.codigo.toLowerCase(); });
    return { ok: true, tok: luCriarSessao_(p, app, b.aparelho), pessoa: p, trocar: false };
  });
}
function luTrocar_(p, b) {
  const regra = luRegraSenha_(p.tipo, b.nova); if (regra) return { erro: regra };
  return luTrava_(function () {
    const r = luLinhaSenha_(p.codigo, false);
    if (!r) return { erro: 'Cadastro de senha não encontrado.' };
    if (r.TrocarSenha !== 'SIM' && !luCandidatos_(r).some(function (h) { return luConfere_(h, b.atual); })) return { erro: 'Senha atual incorreta.' };
    luDefinirHash_(r, b.nova, false); luGravar_('LoginSenhas', r);
    luApagarSessoes_(function (s) { return s.Codigo.toLowerCase() === p.codigo.toLowerCase() && s.Token !== b.tok; });
    return { ok: true };
  });
}
/** Gerente (do posto) ou admin define uma senha/PIN provisório; a pessoa troca no próximo acesso. */
function luDefinir_(eu, b) {
  if (!(eu.admin || eu.papel === 'gerente' || eu.perfis.comanda === 'GERENTE')) return { erro: 'Só o gerente ou o administrador pode fazer isso.' };
  const p = luPessoa_(b.codigo); if (!p) return { erro: 'Código não encontrado ou inativo.' };
  if (!eu.admin && (p.admin || p.posto !== eu.posto)) return { erro: 'Esse colaborador é de outro posto.' };
  if (b.bloquear !== undefined) return luTrava_(function () { const r = luLinhaSenha_(p.codigo, false) || { Codigo: p.codigo, Nome: p.nome, Posto: p.posto }; r.Ativo = b.bloquear ? 'NAO' : 'SIM'; luGravar_('LoginSenhas', r); if (b.bloquear) luApagarSessoes_(function (s) { return s.Codigo === p.codigo; }); return { ok: true }; });
  const regra = luRegraSenha_(p.tipo, b.nova); if (regra) return { erro: regra };
  return luTrava_(function () {
    const r = luLinhaSenha_(p.codigo, false) || { Codigo: p.codigo, Ativo: 'SIM', Apelidos: '' };
    r.Nome = p.nome; r.Posto = p.posto; luDefinirHash_(r, b.nova, true); luGravar_('LoginSenhas', r);
    luApagarSessoes_(function (s) { return s.Codigo === p.codigo; });
    return { ok: true, msg: (p.tipo === 'pin' ? 'PIN' : 'Senha') + ' provisório definido para ' + p.nome + '. Ele troca no próximo acesso.' };
  });
}
/** Lista de quem tem senha, quem falta fazer o primeiro acesso e quem está bloqueado (gerente/admin). */
function luSituacao_(eu, b) {
  if (!(eu.admin || eu.papel === 'gerente' || eu.perfis.comanda === 'GERENTE')) return { erro: 'Só o gerente ou o administrador.' };
  const posto = eu.admin ? String(b.posto || '') : eu.posto, senhas = {};
  luLer_('LoginSenhas').forEach(function (r) { senhas[r.Codigo.toLowerCase()] = r; });
  const cfg = luCfgs_()[posto] || { colaboradores: [] }, l = [];
  const add = function (cod, nome) { const p = luPessoa_(cod); if (!p) return; const r = senhas[String(cod).toLowerCase()]; l.push({ codigo: p.codigo, nome: nome || p.nome, funcao: p.funcao, tipo: p.tipo, temSenha: !!(r && (r.Hash || r.Extra)), provisoria: !!(r && r.TrocarSenha === 'SIM'), bloqueado: !!(r && r.Ativo === 'NAO') }); };
  cfg.colaboradores.filter(function (k) { return k.ativo && k.cod; }).forEach(function (k) { add(k.cod, k.nome); });
  luUsuariosParciais_().filter(function (u) { return u.ativo && u.codigo && u.posto === posto && !l.some(function (x) { return x.codigo === u.codigo; }); }).forEach(function (u) { add(u.codigo, u.nome); });
  return { ok: true, lista: l };
}
