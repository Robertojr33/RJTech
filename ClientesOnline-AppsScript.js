// ============================================================================
//  CLIENTES ONLINE — SERVIDOR (Google Apps Script + Planilha Google)
//  Acompanha o RadioPlayer.ps1 (heartbeat a cada 60 s + janela "Clientes online")
//
//  COMO PUBLICAR (uma vez só):
//    1) Crie uma Planilha Google nova. Na 1ª aba, renomeie para "Online" e
//       coloque na linha 1: Serial | PC | Usuario | Versao | Tocando | IP | VistoEm
//    2) Extensões > Apps Script > cole este arquivo inteiro > Salvar.
//    3) Implantar > Nova implantação > tipo: Aplicativo da Web
//       Executar como: Eu | Quem tem acesso: Qualquer pessoa
//       > Implantar > copie a URL (.../macros/s/SEU_ID/exec)
//    4) No RadioPlayer.ps1, preencha:
//       $script:ClientesOnlineUrl = 'https://script.google.com/macros/s/SEU_ID/exec'
//    5) Publique a nova versão do app. A partir dela, todo cliente aberto
//       aparece na janela "Clientes online" (menu do cabeçalho).
//
//  REGRA DE ONLINE: só aparece quem mandou heartbeat nos últimos 3 minutos.
//  Quem fechou o app, ficou sem internet ou está em versão antiga (sem
//  heartbeat) some da lista sozinho — não precisa apagar nada à mão.
// ============================================================================

const ABA = 'Online';
const ONLINE_SEGUNDOS = 3 * 60; // 3 minutos sem heartbeat = offline

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (!d.serial) return _ok();
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA);
    const rows = sheet.getDataRange().getValues();
    const agora = new Date();
    // Atualiza a linha do serial se já existir (não duplica o cliente)
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(d.serial)) {
        sheet.getRange(i + 1, 2, 1, 6).setValues([[
          d.pc || '', d.usuario || '', d.versao || '',
          d.tocando || '', '', agora
        ]]);
        return _ok();
      }
    }
    sheet.appendRow([d.serial, d.pc || '', d.usuario || '', d.versao || '', d.tocando || '', '', agora]);
    return _ok();
  } catch (err) { return _ok(); } // heartbeat nunca pode travar o app do cliente
}

function doGet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA);
  const rows = sheet.getDataRange().getValues().slice(1);
  const agora = new Date().getTime();
  const online = rows
    .filter(r => r[0] && r[6] && (agora - new Date(r[6]).getTime()) < ONLINE_SEGUNDOS * 1000)
    .map(r => ({ serial: r[0], pc: r[1], usuario: r[2], versao: r[3], tocando: r[4], visto: r[6] }));
  return ContentService.createTextOutput(JSON.stringify(online))
    .setMimeType(ContentService.MimeType.JSON);
}

function _ok() { return ContentService.createTextOutput('ok'); }
