/**
 * CARTÃO DE PONTO — Mantena Solar v3.0
 * Cole TODO este código em script.google.com → Novo projeto → salvar → Implantar.
 *
 * - cada mês vira uma ABA própria (PONTO 2026-10, PONTO 2026-11...)
 * - a aba RESUMO MENSAL calcula horas normais, extra 50%, extra 100%
 * - com os salários na aba SALARIOS, ela também calcula os valores em R$
 * Jornada padrão: 44h/semana (8h48/dia) · divisor 220
 */

// O ID da planilha JÁ ESTÁ PREENCHIDO abaixo (PONTO MANTENA SOLAR).
// Só troque se quiser usar outra planilha.
var SHEET_ID = '1UtfpWRwWpnNnL7MZiLyjKbURkVND1c7CAyPGFbUM3G8'; // PONTO MANTENA SOLAR (já configurado)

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

  var salarios = salariosMap_();
  var div = divisor_();
  var linhas = [['COLABORADOR', 'SALARIO', 'VALOR/HORA', 'DIAS', 'HORAS NORMAIS', 'EXTRA 50%', 'EXTRA 100%', 'TOTAL HORAS', 'FALTAS', 'R$ EXTRA 50', 'R$ EXTRA 100', 'R$ TOTAL EXTRA', 'R$ DESCONTO FALTA']];
  var totalGeral = { dias: 0, norm: 0, e50: 0, e100: 0, tot: 0, faltas: 0, r50: 0, r100: 0, rfaltas: 0, folha: 0 };

  Object.keys(porPessoa).sort().forEach(function (nome) {
    var dias = porPessoa[nome];
    var norm = 0, e50 = 0, e100 = 0, ndias = 0, faltas = 0;

    var auto = !!salarios['auto:' + nome.trim().toLowerCase()];
    Object.keys(dias).sort().forEach(function (dataKey) {
      var min = minutosDia_(dias[dataKey], auto, 60);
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
    var sal = salarios[nome.trim().toLowerCase()] || 0;
    var vh = sal ? sal / div : 0;
    var r50 = (e50 / 60) * vh * 1.5;
    var r100 = (e100 / 60) * vh * 2;
    var rFalta = sal ? (sal / 30) * faltas : 0;

    linhas.push([nome, sal || '', sal ? vh.toFixed(2).replace('.', ',') : '',
      ndias, hMin_(norm), hMin_(e50), hMin_(e100), hMin_(tot), faltas,
      sal ? r50.toFixed(2).replace('.', ',') : '',
      sal ? r100.toFixed(2).replace('.', ',') : '',
      sal ? (r50 + r100).toFixed(2).replace('.', ',') : '',
      sal ? rFalta.toFixed(2).replace('.', ',') : '']);

    totalGeral.dias += ndias; totalGeral.norm += norm;
    totalGeral.e50 += e50; totalGeral.e100 += e100; totalGeral.tot += tot; totalGeral.faltas += faltas;
    totalGeral.r50 += r50; totalGeral.r100 += r100; totalGeral.rfaltas += rFalta; totalGeral.folha += sal;
  });

  linhas.push(['TOTAL', totalGeral.folha.toFixed(2).replace('.', ','), '',
    totalGeral.dias, hMin_(totalGeral.norm), hMin_(totalGeral.e50),
    hMin_(totalGeral.e100), hMin_(totalGeral.tot), totalGeral.faltas,
    totalGeral.r50.toFixed(2).replace('.', ','),
    totalGeral.r100.toFixed(2).replace('.', ','),
    (totalGeral.r50 + totalGeral.r100).toFixed(2).replace('.', ','),
    totalGeral.rfaltas.toFixed(2).replace('.', ',')]);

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
  shR.getRange(start + 1, 4, linhas.length - 1, 6).setHorizontalAlignment('center');
  shR.getRange(start + linhas.length - 1, 1, 1, linhas[0].length)
    .setFontWeight('bold').setBackground('#eef2f8');
  shR.setColumnWidth(1, 170);
  for (var c = 2; c <= 13; c++) shR.setColumnWidth(c, 100);
  shR.setFrozenRows(start);

  // linha de fechamento
  var fRow = start + linhas.length + 1;
  shR.getRange(fRow, 1).setValue('FECHAMENTO: folha + extras - faltas');
  shR.getRange(fRow, 2).setValue(((totalGeral.folha + totalGeral.r50 + totalGeral.r100 - totalGeral.rfaltas))
    .toFixed(2).replace('.', ','));
  shR.getRange(fRow, 1, 1, 2).setFontWeight('bold').setBackground('#e8f5e9');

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
    sh.getRange(1, 2).setValue(44);
    sh.getRange(2, 1).setValue('Dias úteis por semana');
    sh.getRange(2, 2).setValue(5);
    sh.getRange(3, 1).setValue('Feriados (uma data por linha, AAAA-MM-DD)');
    sh.getRange(4, 1).setValue('Divisor mensal (h)');
    sh.getRange(4, 2).setValue(220);
    sh.getRange(1, 1, 4, 1).setFontWeight('bold');
    sh.setColumnWidth(1, 300);
  }
  return sh;
}
function cargaSemanal_() {
  try {
    var v = config_().getRange(1, 2).getValue();
    return Number(v) || 44;
  } catch (x) { return 44; }
}
function cargaDiariaMin_() {
  try {
    var sem = cargaSemanal_();
    var dias = Number(config_().getRange(2, 2).getValue()) || 5;
    return Math.round(sem * 60 / dias);
  } catch (x) { return 528; } // 8h48 (44h / 5 dias)
}
function divisor_() {
  try { return Number(config_().getRange(4, 2).getValue()) || 220; } catch (x) { return 220; }
}

/** Aba SALARIOS: coluna A = nome, coluna B = salário mensal */
function salariosMap_() {
  var map = {};
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = ss.getSheetByName('SALARIOS');
    if (!sh) {
      sh = ss.insertSheet('SALARIOS');
      sh.getRange(1, 1, 1, 3).setValues([['COLABORADOR', 'SALARIO', 'ALMOCO_AUTO (S/N)']])
        .setFontWeight('bold').setBackground('#0f1729').setFontColor('#ffffff');
      var seed = [['Anderson', 5000, 'N'], ['Wilson', 7000, 'N'], ['Sofia', 2200, 'N'],
        ['Sandra', 2900, 'N'], ['Junia', 1621, 'N'], ['Antônio', 6000, 'S'],
        ['Graciano', 3000, 'S'], ['Stênio', 1621, 'S'], ['Vitor', 1621, 'S']];
      sh.getRange(2, 1, seed.length, 3).setValues(seed);
      sh.setColumnWidth(1, 180);
      sh.setColumnWidth(2, 120);
      sh.setColumnWidth(3, 190);
      // instrução fica na coluna E (não sobrescreve nenhum salário)
      sh.getRange(1, 5).setValue('ALMOCO_AUTO: S = trabalha externo (desconta 1h de almoço) · N = bate o almoço');
      sh.getRange(1, 5).setFontColor('#666').setFontSize(9);
    }
    var ult = sh.getLastRow();
    if (ult > 1) {
      sh.getRange(2, 1, ult - 1, 3).getValues().forEach(function (r) {
        if (!r[0]) return;
        var k = String(r[0]).trim().toLowerCase();
        map[k] = Number(r[1]) || 0;
        map['auto:' + k] = String(r[2] || 'N').trim().toUpperCase().charAt(0) === 'S';
      });
    }
  } catch (x) {}
  return map;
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
function minutosDia_(batidas, almocoAuto, almocoMin) {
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
  // externo que só bateu entrada e saída: desconta o almoço
  if (almocoAuto) {
    var temAlmoco = batidas.some(function (r) {
      return r.tipo === 'INICIO_ALMOCO' || r.tipo === 'FIM_ALMOCO';
    });
    if (!temAlmoco && ms > 0) ms = Math.max(0, ms - (almocoMin || 60));
  }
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
