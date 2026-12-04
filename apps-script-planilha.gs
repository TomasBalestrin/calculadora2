/**
 * Recebe os leads da Calculadora de Transação Tributária
 * e grava uma linha por lead na planilha.
 *
 * Como instalar:
 *  1. Crie uma planilha nova no Google Sheets.
 *  2. Extensões > Apps Script. Apague o conteúdo e cole este arquivo.
 *  3. Implantar > Nova implantação > tipo "App da Web".
 *       Executar como: Eu
 *       Quem tem acesso: Qualquer pessoa
 *  4. Copie a URL que termina em /exec e cole em webhookUrl no index.html.
 *
 * Ao reimplantar depois de editar: Implantar > Gerenciar implantações >
 * ícone de lápis > Versão: Nova versão > Implantar. A URL continua a mesma.
 */

// Ordem das colunas na planilha. Mexer aqui muda a planilha, não o site.
var COLUNAS = [
  ['criado_em',          'Data e hora'],
  ['nome',               'Nome'],
  ['cnpj',               'CNPJ'],
  ['whatsapp',           'WhatsApp'],
  ['email',              'E-mail'],
  ['valor_divida',       'Valor da dívida (R$)'],
  ['situacao_debitos',   'Situação dos débitos'],
  ['faturamento_mensal', 'Faturamento mensal (R$)'],
  ['sem_faturamento',    'Sem faturamento'],
  ['utm_source',         'utm_source'],
  ['utm_medium',         'utm_medium'],
  ['utm_campaign',       'utm_campaign'],
  ['utm_content',        'utm_content'],
  ['utm_term',           'utm_term'],
  ['fbclid',             'fbclid'],
  ['gclid',              'gclid'],
  ['whatsapp_digitos',   'WhatsApp (dígitos)'],
  ['cnpj_digitos',       'CNPJ (dígitos)'],
  ['event_id',           'Event ID (Pixel)'],
  ['pagina',             'Página']
];

var ABA = 'Leads';

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000); // evita duas submissões gravarem na mesma linha
  try {
    var dados = (e && e.parameter) ? e.parameter : {};
    var aba = prepararAba_();

    var linha = COLUNAS.map(function (col) {
      var chave = col[0];
      var valor = dados[chave];

      if (chave === 'criado_em') {
        return valor ? new Date(valor) : new Date();
      }
      // números entram como número, para somar e ordenar na planilha
      if (chave === 'valor_divida' || chave === 'faturamento_mensal') {
        var n = parseFloat(valor);
        return isNaN(n) ? '' : n;
      }
      // CNPJ e telefone só de dígitos viram texto, para não perder o zero à esquerda
      if (chave === 'whatsapp_digitos' || chave === 'cnpj_digitos') {
        return valor ? "'" + valor : '';
      }
      return valor || '';
    });

    aba.appendRow(linha);
    return resposta_({ ok: true });
  } catch (err) {
    registrarErro_(err, e);
    return resposta_({ ok: false, erro: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Permite abrir a URL /exec no navegador só para conferir se está no ar.
function doGet() {
  return resposta_({ ok: true, status: 'Webhook ativo' });
}

/** Cria a aba e o cabeçalho na primeira execução. */
function prepararAba_() {
  var planilha = SpreadsheetApp.getActiveSpreadsheet();
  var aba = planilha.getSheetByName(ABA);

  if (!aba) {
    aba = planilha.insertSheet(ABA);
  }
  if (aba.getLastRow() === 0) {
    var titulos = COLUNAS.map(function (c) { return c[1]; });
    aba.appendRow(titulos);

    var cabecalho = aba.getRange(1, 1, 1, titulos.length);
    cabecalho.setFontWeight('bold');
    cabecalho.setBackground('#154B4C');
    cabecalho.setFontColor('#FFFFFF');
    aba.setFrozenRows(1);

    // formatos das colunas
    aba.getRange(2, indice_('criado_em'), aba.getMaxRows(), 1)
       .setNumberFormat('dd/mm/yyyy hh:mm');
    [indice_('valor_divida'), indice_('faturamento_mensal')].forEach(function (i) {
      aba.getRange(2, i, aba.getMaxRows(), 1).setNumberFormat('R$ #,##0.00');
    });

    aba.autoResizeColumns(1, titulos.length);
  }
  return aba;
}

/** Posição (1-based) de uma coluna pelo nome do campo. */
function indice_(chave) {
  for (var i = 0; i < COLUNAS.length; i++) {
    if (COLUNAS[i][0] === chave) return i + 1;
  }
  return 1;
}

function resposta_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Guarda falhas numa aba separada, para nenhum lead se perder em silêncio. */
function registrarErro_(err, e) {
  try {
    var planilha = SpreadsheetApp.getActiveSpreadsheet();
    var aba = planilha.getSheetByName('Erros') || planilha.insertSheet('Erros');
    if (aba.getLastRow() === 0) {
      aba.appendRow(['Data e hora', 'Erro', 'Dados recebidos']);
      aba.getRange(1, 1, 1, 3).setFontWeight('bold');
    }
    aba.appendRow([
      new Date(),
      String(err),
      JSON.stringify((e && e.parameter) || {})
    ]);
  } catch (ignorar) {}
}
