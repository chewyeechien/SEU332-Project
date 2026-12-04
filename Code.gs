const FIELDS = [
  // [key sent by the page, column title shown in the Sheet, question wording for the Codebook]
  ["age_group", "Age group", "Which age group are you in? 18-20 / 21-23 / 24-26"],
  ["gender", "Gender", "What is your gender? Male / Female / Prefer not to say"],
  ["field", "Field of study", "What is your field of study? (5 faculty groups)"],
  ["income", "Monthly income range", "No income / Below RM1700 / At least RM1700"],
  ["greed", "Greed scale (0-5)", "How strongly do you want to gain as much as possible for yourself? 0 = not at all, 5 = extremely"],
  ["fear", "Fear scale (0-5)", "How strongly do you fear losing or ending up worse off? 0 = not at all, 5 = extremely"],
  ["Unknown", "Unknown | Contribution, unknown others (0-10)", "Public goods game: how many of your 10 tokens do you put in when you do not know what others do?"],
  ["G0", "G0 | Contribution if previous avg = 0 (0-10)", "Previous round average contribution of the other 4 = 0 token. How many do you put in?"],
  ["G1", "G1 | Contribution if previous avg = 1 (0-10)", "Previous round average contribution of the other 4 = 1 token. How many do you put in?"],
  ["G2", "G2 | Contribution if previous avg = 2 (0-10)", "Previous round average contribution of the other 4 = 2 tokens. How many do you put in?"],
  ["G3", "G3 | Contribution if previous avg = 3 (0-10)", "Previous round average contribution of the other 4 = 3 tokens. How many do you put in?"],
  ["G4", "G4 | Contribution if previous avg = 4 (0-10)", "Previous round average contribution of the other 4 = 4 tokens. How many do you put in?"],
  ["G5", "G5 | Contribution if previous avg = 5 (0-10)", "Previous round average contribution of the other 4 = 5 tokens. How many do you put in?"],
  ["G6", "G6 | Contribution if previous avg = 6 (0-10)", "Previous round average contribution of the other 4 = 6 tokens. How many do you put in?"],
  ["G7", "G7 | Contribution if previous avg = 7 (0-10)", "Previous round average contribution of the other 4 = 7 tokens. How many do you put in?"],
  ["G8", "G8 | Contribution if previous avg = 8 (0-10)", "Previous round average contribution of the other 4 = 8 tokens. How many do you put in?"],
  ["G9", "G9 | Contribution if previous avg = 9 (0-10)", "Previous round average contribution of the other 4 = 9 tokens. How many do you put in?"],
  ["G10", "G10 | Contribution if previous avg = 10 (0-10)", "Previous round average contribution of the other 4 = 10 tokens. How many do you put in?"]
];
const TYPES = ["Risk-averse", "Risk-neutral", "Risk-seeking", "Loss-averse"];
const HEADERS = ["Timestamp", "Respondent ID"]
  .concat(FIELDS.map(f => f[1]))
  .concat(["Risk type (closest match)"], TYPES.map(t => t + " %"));

// ---- Risk-type rule: identical to index.html (uses only Greed and Fear scales) ----
// prototype = [greed/5, fear/5]
const PROTOTYPES = {
  "Risk-averse":  [0.2, 0.8],
  "Risk-neutral": [0.5, 0.5],
  "Risk-seeking": [0.8, 0.2],
  "Loss-averse":  [0.8, 0.8]
};
const POWER = 4;
function riskProfile(a) {
  const x = [Number(a.greed) / 5, Number(a.fear) / 5];
  const w = {}; let tot = 0;
  TYPES.forEach(t => {
    const sim = 1 - PROTOTYPES[t].reduce((s, p, k) => s + Math.abs(x[k] - p), 0) / 2;
    w[t] = Math.pow(sim, POWER); tot += w[t];
  });
  const pct = {}; TYPES.forEach(t => pct[t] = 100 * w[t] / tot);
  const top = TYPES.reduce((b, t) => pct[t] > pct[b] ? t : b, TYPES[0]);
  return { top: top, pct: pct };
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    const h = sheet.getRange(1, 1, 1, HEADERS.length);
    h.setFontWeight("bold").setBackground("#e8eaf6").setWrap(true).setVerticalAlignment("middle");
    sheet.setFrozenRows(1);
    sheet.setFrozenColumns(2);
    sheet.setColumnWidths(1, HEADERS.length, 130);
    sheet.setRowHeight(1, 80);
  }
  if (!ss.getSheetByName("Codebook")) {
    const cb = ss.insertSheet("Codebook");
    cb.appendRow(["Column in the data sheet", "Question wording / meaning"]);
    FIELDS.forEach(f => cb.appendRow([f[1], f[2]]));
    cb.appendRow(["Risk type (closest match) and the four % columns",
      "Calculated from the Greed and Fear scales only (never the game questions G0-G10). Percentages add up to 100."]);
    cb.getRange(1, 1, 1, 2).setFontWeight("bold").setBackground("#e8eaf6");
    cb.setColumnWidth(1, 330); cb.setColumnWidth(2, 600);
    cb.getRange(1, 1, cb.getLastRow(), 2).setWrap(true).setVerticalAlignment("top");
  }
  return sheet;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse(e.postData.contents);
    const sheet = getSheet();
    const rp = riskProfile(data);
    const row = [new Date(), data.respondent_id || ""]
      .concat(FIELDS.map(f => {
        const v = data[f[0]];
        return (v === undefined || v === null) ? "" : v;
      }))
      .concat([rp.top], TYPES.map(t => Math.round(rp.pct[t] * 10) / 10));
    sheet.appendRow(row);
    return ContentService.createTextOutput("ok");
  } catch (err) {
    return ContentService.createTextOutput("error: " + err);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput("Survey endpoint is running.");
}
