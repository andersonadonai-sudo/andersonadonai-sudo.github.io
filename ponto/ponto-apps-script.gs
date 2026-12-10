/**
 * REGISTRO DE PONTO — Mantena Solar
 * Cole TODO este código em script.google.com → Novo projeto → salvar → Implantar.
 *
 * O que ele faz:
 *  - grava cada batida de ponto na aba PONTO da planilha
 *  - respeita o fuso de Brasília
 *  - não duplica registro (confere o id antes de gravar)
 */

// 1) COLE AQUI o ID da sua planilha (o trecho entre /d/ e /edit na URL)
var SHEET_ID = 'COLE_AQUI_O_ID_DA_PLANILHA';

var ABA = 'PONTO';
var CABECALHO = ['ID', 'DATA', 'HORA', 'COLABORADOR', 'TIPO', 'DISPOSITIVO', 'CARIMBO'];

function garantirAba_() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName(ABA);
  if (!sh) {
    sh = ss.insertSheet(ABA);
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(CABECALHO);
    sh.getRange(1, 1, 1, CABECALHO.length).setFontWeight('bold').setBackground('#0f1729').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.setColumnWidth(2, 100);
    sh.setColumnWidth(3, 80);
    sh.setColumnWidth(4, 180);
  }
  return sh;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var dados = JSON.parse(e.postData.contents);
    var sh = garantirAba_();

    // ids que já existem (evita duplicar quando o celular reenvia a fila)
    var ult = sh.getLastRow();
    var existentes = {};
    if (ult > 1) {
      sh.getRange(2, 1, ult - 1, 1).getValues().forEach(function (r) {
        if (r[0]) existentes[String(r[0])] = true;
      });
    }

    var linhas = dados.rows || [];
    var gravadas = 0;
    var novas = [];
    for (var i = 0; i < linhas.length; i++) {
      var l = linhas[i];
      if (!l || !l[0]) continue;
      if (existentes[String(l[0])]) continue;
      existentes[String(l[0])] = true;
      novas.push(l);
      gravadas++;
    }
    if (novas.length) {
      sh.getRange(sh.getLastRow() + 1, 1, novas.length, novas[0].length).setValues(novas);
    }
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, gravadas: gravadas, recebidas: linhas.length }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function doGet(e) {
  try {
    var sh = garantirAba_();
    var ult = sh.getLastRow();
    var valores = ult > 0 ? sh.getRange(1, 1, ult, 7).getValues() : [CABECALHO];
    // devolve no formato {ok, rows:[[...]]} que o app lê
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, rows: valores }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/** Teste manual: rode esta função no editor para conferir a conexão */
function teste() {
  var sh = garantirAba_();
  Logger.log('Planilha: ' + SpreadsheetApp.openById(SHEET_ID).getName());
  Logger.log('Aba: ' + sh.getName() + ' | linhas: ' + sh.getLastRow());
}
