/**
 * Recebe os leads da LP e grava na planilha.
 * Como usar:
 * 1. Cole este arquivo em um projeto novo do Apps Script.
 * 2. Rode a função setup() uma vez: ela cria a planilha de leads.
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
    const ss = getPlanilha();
    const sh = ss.getSheetByName(ABA) || ss.insertSheet(ABA);
    if (sh.getLastRow() === 0) {
      sh.appendRow(CABECALHO);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, CABECALHO.length).setFontWeight('bold');
      sh.getRange('C:C').setNumberFormat('@');
    }
    sh.appendRow([
      Utilities.formatDate(new Date(d.ts || Date.now()), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm:ss'),
      String(d.nome || '').slice(0, 120),
      String(d.whatsapp || '').replace(/\D/g, '').slice(0, 15),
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

/** Cria a planilha na primeira execução e reaproveita nas seguintes. */
function getPlanilha() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create('Leads Aula MDV - Nelise Taia');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

/** Rode uma vez manualmente para criar a planilha e ver o link no log. */
function setup() {
  const ss = getPlanilha();
  Logger.log(ss.getUrl());
}

function doGet() {
  return ContentService.createTextOutput('Webhook da LP ativo.');
}
