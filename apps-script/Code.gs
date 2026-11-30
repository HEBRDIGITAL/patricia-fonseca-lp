/**
 * Dra. Patrícia Fonseca — recebe os leads do formulário da LP (empresários) e grava na planilha.
 *
 * Como usar (no MESMO projeto da URL que já está no site, para a URL não mudar):
 * 1. Na planilha: Extensões > Apps Script. Apague o que houver e cole este arquivo. Salve.
 * 2. Rode a função setup() uma vez e autorize (cria as abas "Leads" e "Origem").
 * 3. Implantar > Gerenciar implantações > lápis na implantação atual >
 *    Versão: "Nova versão" > Implantar.
 *    (Executar como: Eu. Quem pode acessar: Qualquer pessoa.)
 *    NÃO crie implantação nova: a URL /exec mudaria e o site pararia de gravar.
 * 4. Abra a URL /exec no navegador: deve aparecer {"ok":true,"service":"patricia-leads"}.
 *
 * Sem API de Conversões de propósito: o docx pede para não mandar dados do formulário
 * nem termos de saúde ao Meta, e pixel de saúde costuma ter o Lead bloqueado.
 */

const SHEET_LEADS = "Leads";
const SHEET_ORIGEM = "Origem";

// Mesma ordem das colunas da planilha. A chave é o nome do campo enviado pelo formulário.
const HEADERS = [
  "data_hora", "nome", "email", "telefone", "profissao",
  "lead_score", "faixa", "pagina", "headline", "botao",
  // último toque
  "utm_source", "utm_medium", "utm_campaign", "utm_content", "utm_term", "gclid", "fbclid",
  // primeiro toque
  "first_utm_source", "first_utm_medium", "first_utm_campaign", "first_utm_content", "first_utm_term",
  "first_gclid", "first_fbclid", "first_landing_page", "first_referrer", "first_touch_em",
  "landing_page", "referrer", "dispositivo", "lead_id",
  "ga_cid", "ga_sid", "fbp", "fbc",
  // "sim · data e hora" do aceite do checkbox (LGPD)
  "consentimento",
];
const col_ = (key) => HEADERS.indexOf(key) + 1;
const LEAD_ID_COL = col_("lead_id");
const PHONE_COL = col_("telefone");
const DATE_COL = col_("data_hora");
// IDs com ponto: sem o apóstrofo, o Sheets em pt-BR lê como número e corta os dígitos.
const TEXT_COLS = ["ga_cid", "ga_sid", "fbp", "fbc"];
// Mesmo telefone em menos de 24 h (outro aparelho, outro navegador): não grava de novo.
const SAME_PHONE_HOURS = 24;

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse(e.postData.contents);
    const sheet = leadsSheet_();
    if (isDuplicate_(sheet, data.lead_id)) return json_({ ok: true, duplicate: true });
    if (isRecentPhone_(sheet, data.telefone)) return json_({ ok: true, duplicate: "phone" });
    sheet.appendRow(HEADERS.map((key) => (TEXT_COLS.indexOf(key) >= 0 ? asText_(data[key]) : clean_(data[key]))));
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json_({ ok: true, service: "patricia-leads" });
}

function setup() {
  const sheet = leadsSheet_();
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#2E4B45").setFontColor("#FFFFFF");

  const faixaCol = letter_(col_("faixa"));
  const faixa = sheet.getRange(faixaCol + "2:" + faixaCol);
  const rule = (text, color) =>
    SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith(text).setBackground(color).setFontColor("#ffffff").setRanges([faixa]).build();
  sheet.setConditionalFormatRules([rule("A", "#2E4B45"), rule("B", "#7E9A8E"), rule("C", "#C3A49B")]);

  const ss = SpreadsheetApp.getActive();
  const origem = ss.getSheetByName(SHEET_ORIGEM) || ss.insertSheet(SHEET_ORIGEM);
  origem.clear();
  const range = SHEET_LEADS + "!A:" + letter_(HEADERS.length);
  const L = (key) => letter_(col_(key));
  const resumo = (cols, labels) =>
    "=QUERY(" + range + '; "select ' + cols.join(", ") + ", count(A), avg(" + L("lead_score") + ") where A is not null group by " +
    cols.join(", ") + " order by count(A) desc label " +
    cols.map((c, i) => c + " '" + labels[i] + "'").join(", ") + ", count(A) 'Leads', avg(" + L("lead_score") + ") 'Score médio'\"; 1)";

  origem.getRange("A1").setValue("Leads por origem (primeiro toque)");
  origem.getRange("A2").setFormula(
    resumo(
      [L("first_utm_source"), L("first_utm_medium"), L("first_utm_campaign"), L("first_utm_term"), L("first_utm_content")],
      ["Origem", "Mídia", "Campanha", "Termo / conjunto", "Conteúdo / anúncio"]
    )
  );
  origem.getRange("I1").setValue("Leads por origem (último toque)");
  origem.getRange("I2").setFormula(resumo([L("utm_source"), L("utm_medium"), L("utm_campaign")], ["Origem", "Mídia", "Campanha"]));
  origem.getRange("P1").setValue("Profissão por campanha (último toque)");
  origem.getRange("P2").setFormula(
    "=QUERY(" + range + '; "select ' + L("utm_campaign") + ", count(A) where A is not null group by " + L("utm_campaign") +
    " pivot " + L("profissao") + " label " + L("utm_campaign") + " 'Campanha'\"; 1)"
  );
  origem.getRange("A1:P1").setFontWeight("bold");
}

function leadsSheet_() {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(SHEET_LEADS) || ss.insertSheet(SHEET_LEADS);
  if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);
  return sheet;
}

function isDuplicate_(sheet, leadId) {
  if (!leadId) return false;
  const last = sheet.getLastRow();
  if (last < 2) return false;
  const from = Math.max(2, last - 200);
  const ids = sheet.getRange(from, LEAD_ID_COL, last - from + 1, 1).getValues();
  return ids.some((row) => row[0] === leadId);
}

function isRecentPhone_(sheet, phone) {
  const digits = String(phone || "").replace(/\D/g, "");
  if (digits.length < 8) return false;
  const last = sheet.getLastRow();
  if (last < 2) return false;
  const from = Math.max(2, last - 300);
  const n = last - from + 1;
  const phones = sheet.getRange(from, PHONE_COL, n, 1).getValues();
  const dates = sheet.getRange(from, DATE_COL, n, 1).getValues();
  const limit = Date.now() - SAME_PHONE_HOURS * 36e5;
  return phones.some((r, i) => String(r[0]).replace(/\D/g, "") === digits && toTime_(dates[i][0]) >= limit);
}

// data_hora chega como "2026-11-30 20:27:36" (horário de Brasília) ou como Date da planilha.
function toTime_(value) {
  if (value instanceof Date) return value.getTime();
  const m = String(value).match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2}):(\d{2})/);
  return m ? Date.parse(m[1] + "-" + m[2] + "-" + m[3] + "T" + m[4] + ":" + m[5] + ":" + m[6] + "-03:00") : 0;
}

// 1 -> A, 27 -> AA
function letter_(n) {
  let s = "";
  while (n > 0) {
    s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function asText_(value) {
  if (value === undefined || value === null || value === "") return "";
  return "'" + String(value).slice(0, 200);
}

// Evita que um texto começando com = + - @ vire fórmula na planilha
function clean_(value) {
  if (value === undefined || value === null) return "";
  if (typeof value === "number") return value;
  const text = String(value).slice(0, 500);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
