// Todos Correm · recebe os contatos do site e grava na planilha
const COLS = ["Data","Nome","WhatsApp","Idade","Peso (kg)","Altura (cm)","Cidade","Experiência","Objetivo","Tempo 5 km","Local","Dias","Trilha","PAR-Q alerta","PAR-Q (perguntas sim)","Origem","Campanha","Link WhatsApp"];
const KEYS = ["nome","whatsapp","idade","peso","altura","cidade","experiencia","objetivo","tempo5k","local","dias","trilha","parq_alerta","parq_respostas","origem","campanha"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const p = (e && e.parameter) || {};
    const clean = v => String(v == null ? "" : v).slice(0, 200).replace(/^[=+\-@]/, "'$&");
    const row = [new Date()].concat(KEYS.map(k => clean(p[k])));
    const num = String(p.whatsapp || "").replace(/\D/g, "");
    row.push(num ? "https://wa.me/" + (num.length <= 11 ? "55" + num : num) : "");
    sh.appendRow(row);
    return ContentService.createTextOutput("ok");
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return ContentService.createTextOutput("Todos Correm: ativo"); }

function getSheet_() {
  const ss = SpreadsheetApp.openById("1w2TG7fUW26VDvWbIWlY9U5iM9Cz6knin-WGeg9SuPU8");
  let sh = ss.getSheetByName("Leads");
  if (!sh) { sh = ss.insertSheet("Leads"); }
  if (sh.getLastRow() === 0) {
    sh.appendRow(COLS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, COLS.length).setFontWeight("bold").setBackground("#FF5A1F");
  }
  return sh;
}
