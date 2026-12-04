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

/**
 * Abrir a URL /exec no navegador mostra um diagnóstico: a qual planilha
 * este script está gravando, quantos leads já entraram e qual a última
 * linha. Serve para descobrir se o script está vinculado à planilha certa.
 */
function doGet() {
  var info = { ok: true, status: 'Webhook ativo' };
  try {
    var planilha = SpreadsheetApp.getActiveSpreadsheet();
    if (!planilha) {
      info.ok = false;
      info.erro = 'SpreadsheetApp.getActiveSpreadsheet() devolveu null: este ' +
                  'projeto do Apps Script NÃO está vinculado a uma planilha. ' +
                  'Crie o script por Extensões > Apps Script de dentro da ' +
                  'planilha, ou use SpreadsheetApp.openById("ID_DA_PLANILHA").';
      return resposta_(info);
    }
    info.planilha_nome = planilha.getName();
    info.planilha_id = planilha.getId();
    info.planilha_url = planilha.getUrl();
    info.abas = planilha.getSheets().map(function (a) { return a.getName(); });

    var aba = planilha.getSheetByName(ABA);
    info.aba_leads_existe = !!aba;
    if (aba) {
      info.total_linhas = aba.getLastRow();
      info.leads_gravados = Math.max(0, aba.getLastRow() - 1);
      if (aba.getLastRow() > 1) {
        var ult = aba.getRange(aba.getLastRow(), 1, 1, Math.min(6, aba.getLastColumn())).getDisplayValues()[0];
        info.ultima_linha = ult;
      }
    }
    var erros = planilha.getSheetByName('Erros');
    if (erros && erros.getLastRow() > 1) {
      info.erros_registrados = erros.getLastRow() - 1;
      info.ultimo_erro = erros.getRange(erros.getLastRow(), 1, 1, 3).getDisplayValues()[0];
    }
  } catch (err) {
    info.ok = false;
    info.erro = String(err);
  }
  return resposta_(info);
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
