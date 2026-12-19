/**
 * Pesquisa São João de Patos — recebe as respostas da página e grava na planilha.
 * Cole este código em Extensões > Apps Script da planilha de respostas e implante como "App da Web".
 */
const ABA = 'Respostas';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = JSON.parse(e.postData.contents);
    const cel = String(data.cel || '').replace(/\D/g, '');
    const cpf = String(data.cpf || '').replace(/\D/g, '');
    if (!/^\d{10,11}$/.test(cel)) return out({ status: 'erro', msg: 'celular inválido' });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(ABA) || ss.insertSheet(ABA);
    if (sh.getLastRow() === 0) sh.appendRow(['recebidoEm', 'cel', 'cpf']);

    let head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const n = sh.getLastRow() - 1;
    if (n > 0) {
      const cols = sh.getRange(2, 2, n, 2).getValues();
      if (cols.some(r => String(r[0]) === cel)) return out({ status: 'dup' });
      if (cpf && cols.some(r => String(r[1]) === cpf)) return out({ status: 'dupcpf' });
    }

    data.cel = cel; data.cpf = cpf;
    const novas = Object.keys(data).filter(k => head.indexOf(k) < 0 && k !== 'recebidoEm');
    if (novas.length) {
      sh.getRange(1, head.length + 1, 1, novas.length).setValues([novas]);
      head = head.concat(novas);
    }
    const row = head.map(k => {
      if (k === 'recebidoEm') return new Date();
      const v = data[k];
      return v === undefined ? '' : Array.isArray(v) ? v.join('; ') : v;
    });
    sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setNumberFormat('@').setValues([row.map(String)]);
    return out({ status: 'ok' });
  } catch (err) {
    return out({ status: 'erro', msg: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return out({ status: 'online' }); }

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
