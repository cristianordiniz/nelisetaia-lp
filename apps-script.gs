/**
 * Recebe os leads da LP e grava na planilha.
 * Como usar:
 * 1. Crie uma planilha Google nova (ex.: "Leads Aula MDV").
 * 2. Extensões > Apps Script. Apague o que estiver lá e cole este arquivo.
 * 3. Implantar > Nova implantação > tipo "App da Web".
 *    Executar como: Eu.  Quem tem acesso: Qualquer pessoa.
 * 4. Autorize quando o Google pedir e copie a URL que termina em /exec.
 */
const ABA = 'Leads';
const CABECALHO = ['Data/hora', 'Nome', 'WhatsApp', 'Perfil', 'Consentimento', 'Origem', 'utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'utm_term', 'fbclid', 'gclid'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(ABA) || ss.insertSheet(ABA);
    if (sh.getLastRow() === 0) {
      sh.appendRow(CABECALHO);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, CABECALHO.length).setFontWeight('bold');
    }
    sh.appendRow([
      Utilities.formatDate(new Date(d.ts || Date.now()), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm:ss'),
      String(d.nome || '').slice(0, 120),
      "'" + String(d.whatsapp || '').replace(/\D/g, '').slice(0, 15),
      d.perfil || '',
      d.consentimento ? 'Sim' : 'Não',
      d.origem || '',
      d.utm_source || '', d.utm_medium || '', d.utm_campaign || '', d.utm_content || '', d.utm_term || '',
      d.fbclid || '', d.gclid || ''
    ]);
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, erro: String(err) })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('Webhook da LP ativo.');
}
