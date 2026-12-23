// Confirmações de presença: João & Bruna
// Cole este código em https://script.google.com, execute "configurar" uma vez
// e implante como app da Web (executar como: eu; acesso: qualquer pessoa).

const CONFIRMADOS = 'Confirmados';
const NAO_VAO = 'Não vão';

// Cria a planilha no seu Drive e agenda o e-mail diário com o Excel.
function configurar() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PLANILHA_ID')) {
    const ss = SpreadsheetApp.create('Confirmações de presença - João e Bruna', 1000, 6);
    ss.setSpreadsheetTimeZone('America/Sao_Paulo');
    const a = ss.getSheets()[0].setName(CONFIRMADOS);
    a.appendRow(['Nome', 'Idade', 'Convidado por', 'Recado', 'Respondeu em', 'Observação']);
    const b = ss.insertSheet(NAO_VAO);
    b.appendRow(['Nome', 'Recado', 'Respondeu em']);
    [a, b].forEach((s) => { s.setFrozenRows(1); s.getRange('1:1').setFontWeight('bold'); s.setColumnWidth(1, 240); });
    props.setProperty('PLANILHA_ID', ss.getId());
  }
  ScriptApp.getProjectTriggers().forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('enviarExcel').timeBased().everyDays(1).atHour(8).inTimezone('America/Sao_Paulo').create();
  props.setProperty('NOVAS', '1');
  enviarExcel(); // manda o primeiro e-mail, para você ver que funciona
}

function planilha() {
  return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('PLANILHA_ID'));
}

// Impede que um texto digitado pelo convidado vire fórmula na planilha.
function seguro(v) {
  v = String(v || '');
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

// Chamado pelo site a cada confirmação.
function doPost(e) {
  const lock = LockService.getScriptLock();
  let ok = false;
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    if (d.nome && typeof d.vai === 'boolean') {
      const ss = planilha();
      const agora = new Date();
      if (d.vai) {
        const s = ss.getSheetByName(CONFIRMADOS);
        const chave = (n) => String(n).trim().toLowerCase();
        const ja = s.getRange(1, 1, s.getLastRow(), 1).getValues().map((r) => chave(r[0]));
        const obs = (n) => (ja.includes(chave(n)) ? 'Nome repetido, confira' : '');
        const linhas = [[seguro(d.nome), 'Adulto', '', seguro(d.recado), agora, obs(d.nome)]];
        (d.acompanhantes || []).forEach((a) => linhas.push([seguro(a.nome), a.idade, seguro(d.nome), '', agora, obs(a.nome)]));
        s.getRange(s.getLastRow() + 1, 1, linhas.length, 6).setValues(linhas);
      } else {
        ss.getSheetByName(NAO_VAO).appendRow([seguro(d.nome), seguro(d.recado), agora]);
      }
      SpreadsheetApp.flush();
      PropertiesService.getScriptProperties().setProperty('NOVAS', '1');
      ok = true;
    }
  } catch (err) {
    console.error(err);
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify({ ok })).setMimeType(ContentService.MimeType.JSON);
}

// Todo dia por volta das 8h: envia o Excel completo, se houver resposta nova.
function enviarExcel() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('NOVAS') !== '1') return;
  props.setProperty('NOVAS', '0');
  try {
    const arquivo = DriveApp.getFileById(props.getProperty('PLANILHA_ID')); // DriveApp dá a permissão para exportar
    const ss = planilha();
    const total = ss.getSheetByName(CONFIRMADOS).getLastRow() - 1;
    const nao = ss.getSheetByName(NAO_VAO).getLastRow() - 1;
    const xlsx = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx', {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    }).getBlob().setName('Confirmados - João e Bruna.xlsx');
    MailApp.sendEmail({
      to: Session.getEffectiveUser().getEmail(),
      subject: 'Confirmações de presença: ' + total + ' confirmados',
      body: 'Pessoas confirmadas: ' + total + '\nRespostas "não poderei ir": ' + nao +
        '\n\nO Excel com todos está em anexo. Planilha sempre atualizada:\n' + arquivo.getUrl(),
      attachments: [xlsx],
    });
  } catch (err) {
    props.setProperty('NOVAS', '1'); // tenta de novo no próximo dia
    throw err;
  }
}
