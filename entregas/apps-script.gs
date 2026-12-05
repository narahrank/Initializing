// Planilha de leads do Guia Muse (RANK)
// Recebe os dados do quiz, grava uma linha e manda o link do guia por e-mail.
const COLUNAS = ['Recebido em','Data (quiz)','Material','Perfil','Dor','Pilar','Frase','Nome','WhatsApp','E-mail','Consentimento'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheets()[0];
    if (sh.getLastRow() === 0) { sh.appendRow(COLUNAS); sh.setFrozenRows(1); }
    sh.appendRow([new Date(), d.data, d.material, d.perfil, d.dor, d.pilar, d.frase,
                  d.nome, "'" + d.whatsapp, d.email, d.consentimento ? 'Sim' : 'Não']);
    if (d.email && d.pdf) {
      const primeiro = String(d.nome || '').split(' ')[0];
      MailApp.sendEmail({
        to: d.email,
        name: 'RANK',
        subject: 'Seu guia: O Muse como seu braço direito na gestão',
        htmlBody: 'Oi, ' + primeiro + '!<br><br>Aqui está o seu guia com o prompt-mestre e os 25 prompts:<br><br>' +
                  '<a href="' + d.pdf + '">Abrir o guia</a><br><br>' +
                  'Dica: comece pelo pilar <b>' + d.pilar + '</b>.<br><br>' +
                  'Qualquer dúvida, é só me chamar no direct: @narahrank<br><br>RANK · Soluções para Negócios'
      });
    }
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}
