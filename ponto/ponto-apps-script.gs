/**
 * CARTÃO DE PONTO — Mantena Solar v2.0
 * Cole TODO este código em script.google.com → Novo projeto → salvar → Implantar.
 *
 * Novidade: cada mês vira uma ABA própria (PONTO 2026-10, PONTO 2026-11...)
 * e a planilha já calcula as horas extras no fim do mês.
 */

// 1) COLE AQUI o ID da sua planilha (o trecho entre /d/ e /edit na URL)
var SHEET_ID = 'COLE_AQUI_O_ID_DA_PLANILHA';

var CABECALHO = ['ID', 'DATA', 'HORA', 'COLABORADOR', 'TIPO', 'DISPOSITIVO', 'CARIMBO'];
var ABA_RESUMO = 'RESUMO MENSAL';

/* ============ ESTRUTURA ============ */
function garantirAba_(nome) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.appendRow(CABECALHO);
    var h = sh.getRange(1, 1, 1, CABECALHO.length);
    h.setFontWeight('bold').setBackground('#0f1729').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.setColumnWidth(2, 100);
    sh.setColumnWidth(3, 75);
    sh.setColumnWidth(4, 170);
  }
  return sh;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    var dados = JSON.parse(e.postData.contents);
    var nomeAba = dados.sheet || 'PONTO';
    var sh = garantirAba_(nomeAba);

    // ids já gravados (evita duplicar quando o celular reenvia a fila)
    var ult = sh.getLastRow();
    var existentes = {};
    if (ult > 1) {
      sh.getRange(2, 1, ult - 1, 1).getValues().forEach(function (r) {
        if (r[0]) existentes[String(r[0])] = true;
      });
    }

    var linhas = dados.rows || [];
    var novas = [];
    for (var i = 0; i < linhas.length; i++) {
      var l = linhas[i];
      if (!l || !l[0]) continue;
      if (existentes[String(l[0])]) continue;
      existentes[String(l[0])] = true;
      novas.push(l);
    }
    if (novas.length) {
      sh.getRange(sh.getLastRow() + 1, 1, novas.length, 7).setValues(novas);
      sh.getRange(2, 2, sh.getLastRow() - 1, 2).setHorizontalAlignment('center');
      // recalcula o resumo do mês
      try { resumoMes_(nomeAba.replace('PONTO ', '')); } catch (x) {}
    }
    return ContentService.createTextOutput(JSON.stringify({
      ok: true, gravadas: novas.length, recebidas: linhas.length, aba: nomeAba
    })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function doGet(e) {
  try {
    var aba = e && e.parameter && e.parameter.sheet ? e.parameter.sheet : 'PONTO ' + mesAtual_();
    var sh = garantirAba_(aba);
    var ult = sh.getLastRow();
    var valores = ult > 0 ? sh.getRange(1, 1, ult, 7).getValues() : [CABECALHO];
    return ContentService.createTextOutput(JSON.stringify({ ok: true, rows: valores, aba: aba }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function mesAtual_() {
  var d = new Date();
  return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2);
}

/* ============ RESUMO MENSAL AUTOMÁTICO ============ */
/**
 * Cria/atualiza a aba RESUMO MENSAL com as horas de cada colaborador,
 * já separando normal / extra 50% / extra 100%.
 * Regra: dia útil = jornada diária normal; sábado = 50%; domingo e feriado = 100%.
 * A jornada diária vem da célula B1 de CONFIG (padrão 8h24 para 42h/semana).
 */
function resumoMes_(mes) {
  if (!mes) mes = mesAtual_();
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName('PONTO ' + mes);
  if (!sh) return;

  var jornadaDiariaMin = cargaDiariaMin_();
  var feriados = feriadosDoMes_(mes);
  var ult = sh.getLastRow();
  if (ult < 2) return;
  var dados = sh.getRange(2, 1, ult - 1, 7).getValues();

  // agrupa por colaborador e dia
  var porPessoa = {};
  dados.forEach(function (r) {
    if (!r[0] || !r[3] || !r[1]) return;
    var nome = String(r[3]);
    var dataKey = dataParaISO_(r[1]);
    var tipo = String(r[4] || '');
    var hora = String(r[2] || '');
    if (!porPessoa[nome]) porPessoa[nome] = {};
    if (!porPessoa[nome][dataKey]) porPessoa[nome][dataKey] = [];
    porPessoa[nome][dataKey].push({ tipo: tipo, hora: hora });
  });

  var linhas = [['COLABORADOR', 'DIAS TRABALHADOS', 'HORAS NORMAIS', 'EXTRA 50%', 'EXTRA 100%', 'TOTAL', 'FALTAS']];
  var totalGeral = { dias: 0, norm: 0, e50: 0, e100: 0, tot: 0, faltas: 0 };

  Object.keys(porPessoa).sort().forEach(function (nome) {
    var dias = porPessoa[nome];
    var norm = 0, e50 = 0, e100 = 0, ndias = 0, faltas = 0;

    Object.keys(dias).sort().forEach(function (dataKey) {
      var min = minutosDia_(dias[dataKey]);
      if (min <= 0) return;
      ndias++;
      var td = tipoDia_(dataKey, feriados);
      if (td === 'util') {
        norm += Math.min(min, jornadaDiariaMin);
        e50 += Math.max(0, min - jornadaDiariaMin);
      } else if (td === 'sabado') {
        e50 += min;
      } else {
        e100 += min;
      }
    });

    // faltas: dias úteis do mês até hoje sem nenhum registro
    faltas = contarFaltas_(dias, mes, feriados);

    var tot = norm + e50 + e100;
    linhas.push([nome, ndias, hMin_(norm), hMin_(e50), hMin_(e100), hMin_(tot), faltas]);
    totalGeral.dias += ndias; totalGeral.norm += norm;
    totalGeral.e50 += e50; totalGeral.e100 += e100; totalGeral.tot += tot; totalGeral.faltas += faltas;
  });

  linhas.push(['TOTAL', totalGeral.dias, hMin_(totalGeral.norm), hMin_(totalGeral.e50),
    hMin_(totalGeral.e100), hMin_(totalGeral.tot), totalGeral.faltas]);

  var shR = ss.getSheetByName(ABA_RESUMO);
  if (!shR) {
    shR = ss.insertSheet(ABA_RESUMO, 0);
  }
  shR.clear();

  var titulo = 'RESUMO — ' + nomeMes_(mes);
  shR.getRange(1, 1).setValue(titulo).setFontWeight('bold').setFontSize(14);
  shR.getRange(2, 1).setValue('Jornada: ' + (cargaSemanal_()) + 'h/semana · ' + hMin_(jornadaDiariaMin) + '/dia útil');
  shR.getRange(2, 1).setFontColor('#666').setFontSize(9);

  var start = 4;
  var rng = shR.getRange(start, 1, linhas.length, linhas[0].length);
  rng.setValues(linhas);

  // formatação
  var head = shR.getRange(start, 1, 1, linhas[0].length);
  head.setFontWeight('bold').setBackground('#0f1729').setFontColor('#ffffff');
  shR.getRange(start + 1, 3, linhas.length - 1, 4).setHorizontalAlignment('center');
  shR.getRange(start + linhas.length - 1, 1, 1, linhas[0].length)
    .setFontWeight('bold').setBackground('#eef2f8');
  shR.setColumnWidth(1, 180);
  for (var c = 2; c <= 7; c++) shR.setColumnWidth(c, 120);
  shR.setFrozenRows(start);

  // mês a mês: mantém uma aba de resumo por mês também
  try {
    var copia = ss.getSheetByName(ABA_RESUMO + ' ' + mes);
    if (!copia) { shR.copyTo(ss).setName(ABA_RESUMO + ' ' + mes); }
    else { shR.copyTo(ss); ss.deleteSheet(copia); }
  } catch (x) {}
}

/* ============ AJUDANTES ============ */
function config_() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName('CONFIG');
  if (!sh) {
    sh = ss.insertSheet('CONFIG');
    sh.getRange(1, 1).setValue('Horas por semana');
    sh.getRange(1, 2).setValue(42);
    sh.getRange(2, 1).setValue('Dias úteis por semana');
    sh.getRange(2, 2).setValue(5);
    sh.getRange(3, 1).setValue('Feriados (uma data por linha, AAAA-MM-DD)');
    sh.getRange(1, 1, 3, 1).setFontWeight('bold');
    sh.setColumnWidth(1, 300);
  }
  return sh;
}
function cargaSemanal_() {
  try {
    var v = config_().getRange(1, 2).getValue();
    return Number(v) || 42;
  } catch (x) { return 42; }
}
function cargaDiariaMin_() {
  try {
    var sem = cargaSemanal_();
    var dias = Number(config_().getRange(2, 2).getValue()) || 5;
    return Math.round(sem * 60 / dias);
  } catch (x) { return 504; } // 8h24
}
function feriadosDoMes_(mes) {
  var out = {};
  try {
    var sh = config_();
    var ult = sh.getLastRow();
    if (ult >= 3) {
      var vals = sh.getRange(3, 1, ult - 2, 1).getValues();
      vals.forEach(function (r) {
        var iso = dataParaISO_(r[0]);
        if (iso && iso.indexOf(mes) === 0) out[iso] = true;
      });
    }
  } catch (x) {}
  return out;
}
function tipoDia_(iso, feriados) {
  if (feriados && feriados[iso]) return 'feriado';
  var p = iso.split('-');
  var d = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12, 0, 0);
  var dow = d.getDay();
  if (dow === 0) return 'domingo';
  if (dow === 6) return 'sabado';
  return 'util';
}
function dataParaISO_(v) {
  if (v instanceof Date) {
    return v.getFullYear() + '-' + ('0' + (v.getMonth() + 1)).slice(-2) + '-' + ('0' + v.getDate()).slice(-2);
  }
  var s = String(v || '').trim();
  var m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (m) return m[3] + '-' + m[2] + '-' + m[1];
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[0].slice(0, 10);
  return s.slice(0, 10);
}
function minutosDia_(batidas) {
  function ts(r) {
    var p = String(r.hora || '00:00').split(':');
    return (Number(p[0]) || 0) * 60 + (Number(p[1]) || 0);
  }
  batidas.sort(function (a, b) { return ts(a) - ts(b) });
  var ms = 0, ini = null;
  batidas.forEach(function (r) {
    if (r.tipo === 'ENTRADA' || r.tipo === 'FIM_ALMOCO') { if (ini === null) ini = ts(r); }
    else if (r.tipo === 'INICIO_ALMOCO' || r.tipo === 'SAIDA') { if (ini !== null) { ms += ts(r) - ini; ini = null; } }
  });
  return ms;
}
function contarFaltas_(dias, mes, feriados) {
  var hoje = new Date();
  var hojeISO = hoje.getFullYear() + '-' + ('0' + (hoje.getMonth() + 1)).slice(-2) + '-' + ('0' + hoje.getDate()).slice(-2);
  var p = mes.split('-');
  var ultimo = new Date(Number(p[0]), Number(p[1]), 0).getDate();
  var faltas = 0;
  for (var d = 1; d <= ultimo; d++) {
    var iso = mes + '-' + ('0' + d).slice(-2);
    if (iso >= hojeISO) break;
    if (tipoDia_(iso, feriados) !== 'util') continue;
    if (!dias[iso]) faltas++;
  }
  return faltas;
}
function hMin_(min) {
  min = Math.round(min || 0);
  return Math.floor(min / 60) + 'h' + ('0' + (min % 60)).slice(-2);
}
function nomeMes_(mes) {
  var N = ['', 'janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho',
    'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
  var p = mes.split('-');
  return N[Number(p[1])] + ' de ' + p[0];
}

/* ============ UTILITÁRIOS ============ */
/** Rode esta função para gerar os resumos de todos os meses que já têm dados */
function atualizarTodosResumos() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var abas = ss.getSheets().map(function (s) { return s.getName(); });
  abas.forEach(function (n) {
    var m = n.match(/^PONTO (\d{4}-\d{2})$/);
    if (m) { resumoMes_(m[1]); Logger.log('Resumo atualizado: ' + m[1]); }
  });
}

/** Rode para criar as abas de todos os meses do ano corrente de uma vez */
function criarAbasDoAno() {
  var ano = new Date().getFullYear();
  for (var m = 1; m <= 12; m++) {
    garantirAba_('PONTO ' + ano + '-' + ('0' + m).slice(-2));
  }
  Logger.log('Abas de ' + ano + ' criadas.');
}

/** Teste de conexão */
function teste() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  Logger.log('Planilha: ' + ss.getName());
  Logger.log('Carga diária: ' + hMin_(cargaDiariaMin_()));
  Logger.log('Abas: ' + ss.getSheets().map(function (s) { return s.getName() }).join(', '));
}
