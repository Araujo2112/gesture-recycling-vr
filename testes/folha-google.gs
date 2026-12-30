/* Recebe as respostas do inquérito e escreve-as numa folha Google privada.
   Na folha: Extensões > Apps Script, colar este código e guardar.
   Depois: Implementar > Nova implementação > Aplicação Web; executar como "Eu"; acesso "Qualquer pessoa".
   Quem tem o endereço só consegue acrescentar respostas: nunca ler, mudar ou apagar. */
const COLUNAS = ["timestamp", "session", "participant", "mode", "item", "expected", "chosen", "gesture", "gesture_score", "correct", "rt_ms"];

function doPost(e) {
  const trinco = LockService.getScriptLock();
  try {
    if (e.postData.contents.length > 1000000) return responder({ ok: false });
    const dados = JSON.parse(e.postData.contents);
    if (!/^[\w-]{1,12}\|[\dT:.Z-]{20,30}$/.test(dados.id) || !Array.isArray(dados.linhas) || !dados.linhas.length || dados.linhas.length > 3000) return responder({ ok: false });
    trinco.waitLock(20000);                       // duas pessoas a acabar ao mesmo tempo: uma de cada vez
    const envios = folha("Envios", ["recebido", "id", "linhas"]);
    const n = envios.getLastRow() - 1;
    if (n > 0 && envios.getRange(2, 2, n, 1).getValues().some(l => l[0] === dados.id)) return responder({ ok: true, repetido: true });
    escrever(folha("Respostas", COLUNAS), dados.linhas.map(l => COLUNAS.map(c => limpo(l[c]))));
    escrever(envios, [[new Date().toISOString(), dados.id, String(dados.linhas.length)]]);
    return responder({ ok: true });
  } catch (erro) {
    return responder({ ok: false });
  } finally {
    trinco.releaseLock();
  }
}

function folha(nome, cabecalho) {
  const ficheiro = SpreadsheetApp.getActiveSpreadsheet();
  let f = ficheiro.getSheetByName(nome);
  if (!f) { f = ficheiro.insertSheet(nome); escrever(f, [cabecalho]); f.setFrozenRows(1); }
  return f;
}

function escrever(f, linhas) {
  const inicio = f.getLastRow() + 1, falta = inicio + linhas.length - 1 - f.getMaxRows();
  if (falta > 0) f.insertRowsAfter(f.getMaxRows(), falta);
  // "@" = texto simples: sem isto, 0.9 podia virar uma data
  f.getRange(inicio, 1, linhas.length, linhas[0].length).setNumberFormat("@").setValues(linhas);
  SpreadsheetApp.flush();
}

function limpo(v) {
  const t = String(v === null || v === undefined ? "" : v).slice(0, 1000);
  return /^[=+\-@]/.test(t) ? "'" + t : t;        // nunca deixar entrar fórmulas
}

function responder(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
