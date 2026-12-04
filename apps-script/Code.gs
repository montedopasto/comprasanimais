const COMPRAS_SHEET_ID = "1smmgVlrQ9Aks6HAag3GrhA0dqDg-dznjw3sbnZjCmDI";
const COMPRAS_ORIGIN = "https://montedopasto.github.io";

function prepararLigacao() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const book = SpreadsheetApp.openById(COMPRAS_SHEET_ID);
    lerNegocios_(book);
    const properties = PropertiesService.getScriptProperties();
    if (!properties.getProperty("COMPRAS_BACKUP_ID")) {
      const file = DriveApp.getFileById(COMPRAS_SHEET_ID).makeCopy(
        "Compras de Animais - cópia anterior à ligação automática " +
        Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH-mm")
      );
      properties.setProperty("COMPRAS_BACKUP_ID", file.getId());
    }
    if (!book.getSheetByName("Alterações")) {
      book.insertSheet("Alterações").appendRow([
        "Pedido", "Data", "ID do negócio", "Dados anteriores",
        "Dados seguintes", "Estado", "Ação", "Resposta"
      ]);
    }
    console.log("Preparado. Cópia de segurança: https://docs.google.com/spreadsheets/d/" +
      properties.getProperty("COMPRAS_BACKUP_ID") + "/edit");
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const bridgeId = String(e && e.parameter && e.parameter.bridgeId || "");
  const page = '<!doctype html><meta charset="utf-8"><script>' +
    'const origin=' + JSON.stringify(COMPRAS_ORIGIN) + ';const bridgeId=' + JSON.stringify(bridgeId) + ';' +
    'window.addEventListener("message",function(event){' +
    'if(event.origin!==origin||event.source!==top)return;' +
    'const input=event.data;' +
    'if(!input||input.channel!=="compras-sheet"||!input.id)return;' +
    'google.script.run.withSuccessHandler(function(result){' +
    'top.postMessage({channel:"compras-sheet",bridgeId:bridgeId,id:input.id,result:result},origin);' +
    '}).withFailureHandler(function(error){' +
    'top.postMessage({channel:"compras-sheet",bridgeId:bridgeId,id:input.id,result:{ok:false,error:String(error.message||error)}},origin);' +
    '}).comprasPedido(input.request);' +
    '});' +
    'top.postMessage({channel:"compras-sheet",bridgeId:bridgeId,ready:true},origin);' +
    '</script>';
  return HtmlService.createHtmlOutput(page)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function comprasPedido(request) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const book = SpreadsheetApp.openById(COMPRAS_SHEET_ID);
    const journal = book.getSheetByName("Alterações");
    if (!journal || !PropertiesService.getScriptProperties().getProperty("COMPRAS_BACKUP_ID")) {
      throw new Error("Executa primeiro a função prepararLigacao no editor.");
    }
    if (!request || !["list", "save", "archive"].includes(request.action)) {
      throw new Error("Pedido inválido.");
    }
    recuperarPendentes_(book, journal);
    const records = lerNegocios_(book);
    if (request.action === "list") {
      return { ok: true, deals: Array.from(records.values()).map(function(item) {
        return item.deal;
      }) };
    }
    const requestId = String(request.requestId || "");
    if (!/^[a-zA-Z0-9_-]{16,100}$/.test(requestId)) {
      throw new Error("Identificador de pedido inválido.");
    }
    const logRows = journal.getLastRow() > 1
      ? journal.getRange(2, 1, journal.getLastRow() - 1, 8).getValues() : [];
    const repeated = logRows.find(function(row) { return row[0] === requestId; });
    const id = String(request.id || (request.deal && request.deal.id) || "");
    if (repeated) {
      if (String(repeated[2]) !== id || repeated[6] !== request.action) {
        throw new Error("O identificador do pedido já foi utilizado.");
      }
      return JSON.parse(repeated[7]);
    }
    if (!id || id.length > 150) throw new Error("ID do negócio inválido.");
    const existing = records.get(id);
    if (request.createOnly && existing) {
      return { ok: true, skipped: true, deal: existing.deal };
    }
    if (existing && existing.deal.apagadoEm) {
      throw new Error("O negócio está arquivado. Atualiza a lista.");
    }
    const currentRevision = existing ? Number(existing.deal._revision || 0) : 0;
    if (Number(request.expectedRevision || 0) !== currentRevision) {
      throw new Error("Este negócio foi alterado por outro utilizador. Atualiza a lista antes de guardar.");
    }
    let deal;
    if (request.action === "archive") {
      if (!existing) throw new Error("O negócio já não existe.");
      deal = Object.assign({}, existing.deal, { apagadoEm: new Date().toISOString() });
    } else {
      if (!request.deal || typeof request.deal !== "object" || Array.isArray(request.deal)) {
        throw new Error("Dados de negócio inválidos.");
      }
      deal = JSON.parse(JSON.stringify(request.deal));
      deal.id = id;
      if (existing && existing.deal.criadoEm) deal.criadoEm = existing.deal.criadoEm;
    }
    deal._revision = currentRevision + 1;
    deal.atualizadoEm = new Date().toISOString();
    const serialized = JSON.stringify(deal);
    if (serialized.length > 45000) throw new Error("O negócio excede o tamanho permitido.");
    const result = { ok: true, deal: deal };
    const logRow = journal.getLastRow() + 1;
    journal.getRange(logRow, 1, 1, 8).setValues([[
      requestId, new Date().toISOString(), textoCelula_(id),
      existing ? JSON.stringify(existing.deal) : "", serialized,
      "Pendente", request.action, JSON.stringify(result)
    ]]);
    SpreadsheetApp.flush();
    gravarNegocio_(book, records, deal);
    SpreadsheetApp.flush();
    journal.getRange(logRow, 6).setValue("Concluído");
    return result;
  } catch (error) {
    return { ok: false, error: String(error.message || error) };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function lerNegocios_(book) {
  const sheet = book.getSheetByName("Negócios");
  if (!sheet) throw new Error("O separador Negócios não existe.");
  const header = sheet.getRange(1, 1, 1, 8).getValues()[0];
  if (header[0] !== "ID" || header[7] !== "Dados do negócio") {
    throw new Error("Os cabeçalhos da folha diferem da estrutura da app.");
  }
  const records = new Map();
  const rows = sheet.getLastRow() > 1
    ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues() : [];
  rows.forEach(function(row, index) {
    if (!row[0]) return;
    let deal;
    try { deal = JSON.parse(row[7]); }
    catch (error) { throw new Error("Dados inválidos na linha " + (index + 2) + "."); }
    const id = String(row[0]);
    if (!deal || String(deal.id) !== id || records.has(id)) {
      throw new Error("ID inválido ou duplicado na linha " + (index + 2) + ".");
    }
    records.set(id, { row: index + 2, deal: deal });
  });
  return records;
}

function recuperarPendentes_(book, journal) {
  if (journal.getLastRow() < 2) return;
  const rows = journal.getRange(2, 1, journal.getLastRow() - 1, 8).getValues();
  rows.forEach(function(row, index) {
    if (row[5] !== "Pendente") return;
    const records = lerNegocios_(book);
    const current = records.get(String(row[2]));
    const desired = JSON.parse(row[4]);
    const before = row[3] ? JSON.parse(row[3]) : null;
    const currentJson = current ? JSON.stringify(current.deal) : "";
    if (currentJson === JSON.stringify(desired)) {
      journal.getRange(index + 2, 6).setValue("Concluído");
      return;
    }
    if (currentJson !== (before ? JSON.stringify(before) : "")) {
      throw new Error("Existe uma alteração pendente em conflito no negócio " + row[2] + ".");
    }
    gravarNegocio_(book, records, desired);
    SpreadsheetApp.flush();
    journal.getRange(index + 2, 6).setValue("Concluído");
  });
}

function textoCelula_(value) {
  const text = value == null ? "" : String(value);
  return text.charAt(0) === "=" ? "'" + text : text;
}

function gravarNegocio_(book, records, deal) {
  const sheet = book.getSheetByName("Negócios");
  const existing = records.get(String(deal.id));
  const row = existing ? existing.row : sheet.getLastRow() + 1;
  sheet.getRange(row, 1, 1, 8).setValues([[
    textoCelula_(deal.id), textoCelula_(deal.vendedor),
    textoCelula_(deal.dataCarregamento), textoCelula_(deal.semanaCarregamento),
    deal.nAnimais == null ? "" : deal.nAnimais,
    textoCelula_(deal.carregamentoPor), textoCelula_(deal.classificacao),
    JSON.stringify(deal)
  ]]);
}
