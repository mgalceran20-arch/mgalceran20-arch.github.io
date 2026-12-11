/**
 * Recibe los resultados del examen y los añade a este Google Sheets.
 * Pegar en: Hoja de cálculo > Extensiones > Apps Script. Ver LLEGEIX-ME.txt.
 */
const CLAU = "examen formulacio quimica"; // debe coincidir con CONFIG.CLAU de index.html
const CAP_RES = ["Data", "Alumne", "Grup", "Nota", "Encerts", "Total", "Temps (s)", "Sortides", "Estat", "ID"];
const CAP_DET = ["Data", "Alumne", "Grup", "Num", "Pregunta", "Resposta", "Correcta", "ID"];

function resposta_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function full_(ss, nom, cap) {
  let sh = ss.getSheetByName(nom);
  if (!sh) {
    sh = ss.insertSheet(nom);
    sh.appendRow(cap);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, cap.length).setFontWeight("bold");
  }
  return sh;
}

function txt_(v) { return String(v == null ? "" : v).slice(0, 300); }

function doGet() { return resposta_({ ok: true, missatge: "Servidor de l'examen actiu" }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  let bloquejat = false;
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.clau !== CLAU) return resposta_({ ok: false, error: "clau incorrecta" });
    lock.waitLock(20000);
    bloquejat = true;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const res = full_(ss, "Resultats", CAP_RES);
    const det = full_(ss, "Detall", CAP_DET);
    const id = txt_(d.id);
    if (id && res.createTextFinder(id).matchEntireCell(true).findNext()) return resposta_({ ok: true, duplicat: true });

    const data = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm:ss");
    const nom = txt_(d.nom), grup = txt_(d.grup);
    const r = res.getLastRow() + 1;
    res.getRange(r, 2, 1, 2).setNumberFormat("@"); // nom i grup com a text: res no s'interpreta com a fórmula
    res.getRange(r, 1, 1, CAP_RES.length).setValues([[data, nom, grup, Number(d.nota) || 0, Number(d.encerts) || 0,
      Number(d.total) || 0, Number(d.segons) || 0, Number(d.sortides) || 0, txt_(d.estat), id]]);

    const files = (Array.isArray(d.respostes) ? d.respostes : []).slice(0, 60).map((x, i) =>
      [data, nom, grup, i + 1, txt_(x.p), txt_(x.r), x.ok ? "Sí" : "No", id]);
    if (files.length) {
      const r2 = det.getLastRow() + 1;
      det.getRange(r2, 2, files.length, 5).setNumberFormat("@");
      det.getRange(r2, 1, files.length, CAP_DET.length).setValues(files);
    }
    return resposta_({ ok: true });
  } catch (err) {
    return resposta_({ ok: false, error: "error intern" });
  } finally {
    if (bloquejat) lock.releaseLock();
  }
}
