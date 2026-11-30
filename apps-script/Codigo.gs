/**
 * Formulário de elegibilidade para o implante de etonogestrel (Implanon).
 * Este script fica "dentro" de uma Planilha Google (Extensões > Apps Script).
 * Cada resposta vira uma linha na aba "Respostas".
 */

// ====== CONFIGURAÇÕES (pode alterar) ======
var NOME_ABA = 'Respostas';
// ==========================================

/** Abre o formulário quando alguém acessa o link do app da Web. */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Implante contraceptivo – Avaliação')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    // Permite que o formulário apareça incorporado dentro do Google Sites
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Recebe respostas enviadas pela página hospedada fora do Google (GitHub Pages / Google Sites). */
function doPost(e) {
  var linha = JSON.parse(e.postData.contents);
  salvarResposta(linha);
  return ContentService.createTextOutput('ok');
}

/**
 * Recebe as respostas do formulário.
 * @param {Array<Array>} linha lista de pares [nomeDaColuna, valor]
 */
function salvarResposta(linha) {
  if (!Array.isArray(linha) || !linha.length) throw new Error('Resposta vazia.');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000); // evita que duas respostas ao mesmo tempo se sobreponham
  try {
    var aba = obterAba_();
    var cabecalho = ['Data/hora do envio'];
    if (aba.getLastRow() > 0) {
      cabecalho = aba.getRange(1, 1, 1, aba.getLastColumn()).getValues()[0];
    }

    // Acrescenta colunas novas, caso alguma pergunta tenha sido incluída depois
    var novas = [];
    linha.forEach(function (par) {
      if (cabecalho.indexOf(par[0]) < 0 && novas.indexOf(par[0]) < 0) novas.push(par[0]);
    });
    if (novas.length) {
      cabecalho = cabecalho.concat(novas);
      aba.getRange(1, 1, 1, cabecalho.length).setValues([cabecalho])
        .setFontWeight('bold').setBackground('#f4ecf7').setWrap(true);
      aba.setFrozenRows(1);
    }

    var valores = cabecalho.map(function () { return ''; });
    valores[0] = new Date();
    linha.forEach(function (par) {
      var v = par[1];
      if (v === null || v === undefined) v = '';
      v = String(v);
      // Impede que um texto digitado seja interpretado como fórmula
      if (/^[=+\-@]/.test(v)) v = "'" + v;
      valores[cabecalho.indexOf(par[0])] = v;
    });
    aba.appendRow(valores);

    // Cor da linha conforme a classificação
    var iClasse = cabecalho.indexOf('Classificação');
    var classe = iClasse >= 0 ? valores[iClasse] : '';
    var cor = classe === 'ELEGÍVEL' ? '#e6f5ed' : classe === 'NÃO ELEGÍVEL' ? '#fdeaea' : '#fff6dc';
    aba.getRange(aba.getLastRow(), 1, 1, cabecalho.length).setBackground(cor);

    return true;
  } finally {
    lock.releaseLock();
  }
}

function obterAba_() {
  var planilha = SpreadsheetApp.getActiveSpreadsheet();
  return planilha.getSheetByName(NOME_ABA) || planilha.insertSheet(NOME_ABA);
}

/** Rode esta função uma vez pelo editor para autorizar o script e testar a gravação. */
function testarGravacao() {
  salvarResposta([['Nome', 'TESTE – pode apagar'], ['Classificação', 'ELEGÍVEL']]);
}
