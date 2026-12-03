/**
 * ============================================================================
 * GOOGLE APPS SCRIPT — INTENÇÕES DA SANTA MISSA (PASTORAL UNIVERSITÁRIA UNICAMP)
 * ============================================================================
 * COMO ATUALIZAR NO APPS SCRIPT (sem mudar a URL de dados.js!):
 * 1. Abra sua planilha → Extensões → Apps Script.
 * 2. Substitua tudo pelo código abaixo e salve (Ctrl+S).
 * 3. No menu superior do editor, selecione a função "autorizarEmail" e clique em "Executar"
 *    para aceitar a permissão de envio de e-mail (só precisa fazer isso 1 vez).
 * 4. Clique em: Implantar → Gerenciar implantações → ícone do lápis (Editar)
 *    → em "Versão", escolha "Nova versão" → clique em "Implantar".
 *    (Assim a URL /exec continua exatamente a mesma — não precisa mexer em dados.js!)
 */

const SHEET_NAME = 'Intenções';

// E-mail(s) que receberão o aviso a cada nova intenção (separe por vírgula se quiser mais de um)
const EMAIL_NOTIFICACAO = 'pu.unicamp@gmail.com';

const HEADERS = [
  'Data/Hora',
  'Missa',
  'Tipo',
  'Intenção',
  'Enviado por',
  'Autorizou mural',
  'Aprovado'
];

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.getSheets()[0];
    sheet.setName(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Rode esta função 1 vez pelo botão "Executar" no Apps Script
 * apenas para autorizar a permissão de envio de e-mail.
 */
function autorizarEmail() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  MailApp.sendEmail({
    to: EMAIL_NOTIFICACAO,
    subject: '[Pastoral Unicamp] Notificação de intenções ativada',
    body:
      'As notificações por e-mail da aba de Intenções da Missa foram ativadas com sucesso.\n\n' +
      'Link da planilha: ' + ss.getUrl()
  });
}

/**
 * GET: devolve ao site todas as intenções com Aprovado = SIM
 */
function doGet() {
  try {
    const sheet = getSheet();
    const values = sheet.getDataRange().getValues();
    const intencoes = [];

    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const missa = String(row[1] || '').trim();
      const tipo = String(row[2] || '').trim();
      const texto = String(row[3] || '').trim();
      const autor = String(row[4] || '').trim();
      const aprovado = String(row[6] || '').trim().toUpperCase();

      if (aprovado === 'SIM' && texto) {
        intencoes.push({
          missa: missa || 'Santa Missa',
          tipo: tipo || 'Intenção',
          texto: texto,
          autor: autor
        });
      }
    }

    return jsonResponse({ ok: true, intencoes: intencoes });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err), intencoes: [] });
  }
}

/**
 * POST: recebe uma nova intenção, grava na planilha e envia aviso por e-mail
 */
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const missa = String(body.missa || '').trim().slice(0, 80) || 'Quarta-feira (18h10)';
    const tipo = String(body.tipo || '').trim().slice(0, 80) || 'Intenção particular';
    const texto = String(body.texto || '').trim().slice(0, 320);
    const autor = String(body.autor || '').trim().slice(0, 80);
    const autorizouMural = body.autorizouMural ? 'SIM' : 'NÃO';

    if (!texto) {
      return jsonResponse({ ok: false, error: 'Intenção vazia' });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getSheet();
    const agora = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm');

    // Aprovado sempre começa como "NÃO" para evitar spam no quadro público
    sheet.appendRow([
      agora,
      missa,
      tipo,
      texto,
      autor,
      autorizouMural,
      'NÃO'
    ]);

    // Envia notificação por e-mail (protegido para não impedir o salvamento caso falhe)
    if (EMAIL_NOTIFICACAO) {
      try {
        const corpo = [
          'Nova intenção recebida pelo site da Pastoral Universitária da Unicamp:',
          '',
          'Data/Hora: ' + agora,
          'Missa: ' + missa,
          'Tipo: ' + tipo,
          'Intenção: ' + texto,
          'Enviado por: ' + (autor || 'Anônimo'),
          'Autorizou mural público: ' + autorizouMural,
          '',
          'Para aprovar e exibir no mural (trocar Aprovado para SIM), abra a planilha:',
          ss.getUrl()
        ].join('\n');

        MailApp.sendEmail({
          to: EMAIL_NOTIFICACAO,
          subject: '[Intenção de Missa] ' + missa + ' — ' + tipo,
          body: corpo
        });
      } catch (_) {}
    }

    return jsonResponse({ ok: true });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}
