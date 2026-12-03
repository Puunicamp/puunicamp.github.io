/**
 * ============================================================================
 * GOOGLE APPS SCRIPT — INTENÇÕES DA SANTA MISSA (PASTORAL UNIVERSITÁRIA UNICAMP)
 * ============================================================================
 * COMO ATUALIZAR NO APPS SCRIPT (sem mudar a URL de dados.js!):
 * 1. Abra sua planilha → Extensões → Apps Script.
 * 2. Substitua tudo pelo código abaixo e salve (Ctrl+S).
 * 3. Clique em: Implantar → Gerenciar implantações → ícone do lápis (Editar)
 *    → em "Versão", escolha "Nova versão" → clique em "Implantar".
 *
 * EXPIRAÇÃO AUTOMÁTICA:
 * - Quarta-feira (18h10): some automaticamente às 20h00 da quarta-feira da missa.
 * - Quinta-feira (12h15): some automaticamente às 14h00 da quinta-feira da missa.
 * - A coluna H ("Exibir até") é preenchida automaticamente e você pode editá-la
 *   manualmente se quiser estender ou encerrar antes. O histórico continua salvo na planilha!
 */

const SHEET_NAME = 'Intenções';
const TIMEZONE = 'America/Sao_Paulo';

// E-mail(s) que receberão o aviso a cada nova intenção (separe por vírgula se quiser mais de um)
const EMAIL_NOTIFICACAO = 'pu.unicamp@gmail.com';

const HEADERS = [
  'Data/Hora',
  'Missa',
  'Tipo',
  'Intenção',
  'Enviado por',
  'Autorizou mural',
  'Aprovado',
  'Exibir até'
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
  } else if (!String(sheet.getRange(1, 8).getValue() || '').trim()) {
    // Adiciona automaticamente a coluna H ("Exibir até") em planilhas já existentes
    sheet.getRange(1, 8).setValue('Exibir até').setFontWeight('bold');
  }
  return sheet;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Converte um valor de célula (Date ou string dd/MM/yyyy HH:mm) em objeto Date.
 */
function parseDataCelula(valor) {
  if (!valor) return null;
  if (valor instanceof Date && !isNaN(valor.getTime())) {
    return valor;
  }
  const str = String(valor).trim();
  if (!str) return null;

  try {
    if (/^\d{2}\/\d{2}\/\d{4}\s+\d{2}:\d{2}$/.test(str)) {
      return Utilities.parseDate(str, TIMEZONE, 'dd/MM/yyyy HH:mm');
    }
    if (/^\d{2}\/\d{2}\/\d{4}$/.test(str)) {
      return Utilities.parseDate(str + ' 23:59', TIMEZONE, 'dd/MM/yyyy HH:mm');
    }
  } catch (_) {}
  return null;
}

/**
 * Calcula até quando a intenção deve ficar no mural com base na data de envio e na missa escolhida:
 * - Quarta-feira (18h10): corte às 17h40, expira às 20h00 da quarta-feira da celebração.
 * - Quinta-feira (12h15): corte às 11h45, expira às 14h00 da quinta-feira da celebração.
 */
function calcularExpiracaoMissa(dataBase, missaTexto) {
  const base = dataBase instanceof Date && !isNaN(dataBase.getTime()) ? dataBase : new Date();
  const partes = Utilities.formatDate(base, TIMEZONE, 'yyyy-MM-dd-HH-mm-u').split('-').map(Number);
  const ano = partes[0];
  const mes = partes[1];
  const dia = partes[2];
  const hora = partes[3];
  const min = partes[4];
  const dow = partes[5]; // 1 = Segunda ... 3 = Quarta, 4 = Quinta ... 7 = Domingo

  const textoNorm = String(missaTexto || '').toLowerCase();
  const isQuinta = textoNorm.indexOf('quinta') !== -1;

  const targetDow = isQuinta ? 4 : 3;
  const corteMinutos = isQuinta ? (11 * 60 + 45) : (17 * 60 + 40);
  const horaFimStr = isQuinta ? '14:00' : '20:00';

  let diffDias = (targetDow - dow + 7) % 7;
  if (diffDias === 0 && (hora * 60 + min) >= corteMinutos) {
    // Passou do horário de corte da missa de hoje → vai para a próxima semana
    diffDias = 7;
  }

  const dataAlvoUTC = new Date(Date.UTC(ano, mes - 1, dia + diffDias, 12, 0, 0));
  const dataAlvoStr = Utilities.formatDate(dataAlvoUTC, 'UTC', 'dd/MM/yyyy');
  const expiraStr = dataAlvoStr + ' ' + horaFimStr;
  const expiraDate = Utilities.parseDate(expiraStr, TIMEZONE, 'dd/MM/yyyy HH:mm');

  return {
    expiraDate: expiraDate,
    expiraStr: expiraStr
  };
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
 * GET: devolve ao site todas as intenções com Aprovado = SIM que ainda não expiraram
 */
function doGet() {
  try {
    const sheet = getSheet();
    const values = sheet.getDataRange().getValues();
    const agora = new Date();
    const intencoes = [];

    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const dataEnvio = parseDataCelula(row[0]);
      const missa = String(row[1] || '').trim();
      const tipo = String(row[2] || '').trim();
      const texto = String(row[3] || '').trim();
      const autor = String(row[4] || '').trim();
      const autorizouMural = String(row[5] || '').trim().toUpperCase();
      const aprovado = String(row[6] || '').trim().toUpperCase();
      let expiraEm = parseDataCelula(row[7]);

      // Só exibe no quadro público se a pessoa autorizou E a Pastoral aprovou
      if (autorizouMural !== 'SIM' || aprovado !== 'SIM' || !texto) continue;

      // Compatibilidade com linhas antigas que ainda não tinham a coluna H ("Exibir até")
      if (!expiraEm && dataEnvio && missa) {
        expiraEm = calcularExpiracaoMissa(dataEnvio, missa).expiraDate;
      }

      // Se já passou do horário da missa, não exibe mais no site (mas mantém o histórico na planilha)
      if (expiraEm && agora.getTime() > expiraEm.getTime()) {
        continue;
      }

      intencoes.push({
        missa: missa || 'Santa Missa',
        tipo: tipo || 'Intenção',
        texto: texto,
        autor: autor
      });
    }

    return jsonResponse({ ok: true, intencoes: intencoes });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err), intencoes: [] });
  }
}

/**
 * POST: recebe uma nova intenção, grava na planilha (com expiração automática) e envia aviso por e-mail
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
    const agoraDate = new Date();
    const agora = Utilities.formatDate(agoraDate, TIMEZONE, 'dd/MM/yyyy HH:mm');
    const exp = calcularExpiracaoMissa(agoraDate, missa);

    // Aprovado sempre começa como "NÃO" para evitar spam no quadro público
    sheet.appendRow([
      agora,
      missa,
      tipo,
      texto,
      autor,
      autorizouMural,
      'NÃO',
      exp.expiraStr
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
          'Exibir no mural até: ' + exp.expiraStr,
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
