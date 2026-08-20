// Zehn Personality Test — Google Sheets + Gemini backend
//
// SETUP:
// 1. Extensions > Apps Script mein is poore code ko paste karo, Save karo.
// 2. Gear icon (Project Settings) > Script Properties > "Add script property".
//    Property: GEMINI_API_KEY   Value: <apni Gemini API key>
//    (Key kabhi bhi is .gs file ke andar likh kar hardcode mat karo.)
// 3. Deploy > Manage deployments > pencil icon > Version: "New version" > Deploy.

const GEMINI_MODEL = "gemini-2.5-flash"; // free-tier friendly, fast model
const TRAIT_KEYS = ["analytical", "empathy", "leadership", "independence", "risk", "security", "privacy", "adventure"];

function doPost(e) {
  const data = JSON.parse(e.postData.contents);

  if (data.type === "generate_questions") {
    return jsonResponse(generateQuestions(data.count || 5));
  }
  if (data.type === "analyze") {
    return jsonResponse(analyzePersonality(data.name, data.qa || []));
  }
  if (data.type === "email_update") {
    updateEmailForRecord(getRecordsSheet(), data.date, data.name, data.email);
    return jsonResponse({ status: "ok" });
  }

  // Default: save a completed test record
  const sheet = getRecordsSheet();
  sheet.appendRow([
    data.date || new Date().toISOString(),
    data.name || "Unknown",
    JSON.stringify(data.scores || {}),
    JSON.stringify(data.sessionQuestions || []),
    JSON.stringify(data.answers || {}),
    "", // email — filled in later only if the person opts in
    JSON.stringify(data.analysis || null)
  ]);
  return jsonResponse({ status: "ok" });
}

function doGet(e) {
  const sheet = getRecordsSheet();
  const values = sheet.getDataRange().getValues();
  const rows = values.slice(1); // header row skip karo
  const records = rows.map(function(row) {
    return {
      date: row[0],
      name: row[1],
      scores: safeParse(row[2], {}),
      sessionQuestions: safeParse(row[3], []),
      answers: safeParse(row[4], {}),
      email: row[5] || "",
      analysis: safeParse(row[6], null)
    };
  }).filter(function(r) { return r.name; });

  return jsonResponse(records);
}

/* ---------------- GEMINI: QUESTION GENERATION ---------------- */
function generateQuestions(count) {
  const prompt =
    'Tum ek Roman Urdu/Hinglish personality-quiz writer ho. Bilkul ' + count + ' naye scenario-based sawal likho ' +
    '(jaise "agar tumhe X mile / X ho jaye tou tum kya karoge" style — superpowers, mushkil faislay, stressful situations, ' +
    'relationships, career waghera). Har sawal ke bilkul 4 options do. Roman Urdu/Hinglish mein likho jaisa log likhte hain ' +
    '(English words mix karna theek hai). Har option ko in traits mein se 1 ya 2 tag karo (sirf yeh exact keys use karo): ' +
    TRAIT_KEYS.join(", ") + '. ' +
    'Sirf raw JSON array return karo — koi markdown fence (```), koi extra text nahi, sirf JSON. Format bilkul yeh:\n' +
    '[{"q":"...","options":[{"text":"...","traits":{"analytical":2}},{"text":"...","traits":{"empathy":1,"leadership":1}},' +
    '{"text":"...","traits":{"risk":2}},{"text":"...","traits":{"privacy":2}}]}]';

  const raw = callGemini(prompt);
  const parsed = extractJson(raw);
  if (!Array.isArray(parsed)) return { questions: null };

  const cleaned = parsed.map(function(item) {
    if (!item || typeof item.q !== "string" || !Array.isArray(item.options)) return null;
    const options = item.options.map(function(o) {
      if (!o || typeof o.text !== "string") return null;
      const traits = {};
      if (o.traits && typeof o.traits === "object") {
        Object.keys(o.traits).forEach(function(k) {
          if (TRAIT_KEYS.indexOf(k) !== -1) {
            const v = Number(o.traits[k]);
            traits[k] = (v === 1 || v === 2) ? v : 1;
          }
        });
      }
      return { text: o.text, traits: traits };
    }).filter(Boolean);
    if (options.length < 2) return null;
    return { q: item.q, options: options };
  }).filter(Boolean);

  return { questions: cleaned.length > 0 ? cleaned : null };
}

/* ---------------- GEMINI: PERSONALITY ANALYSIS ---------------- */
function analyzePersonality(name, qa) {
  const lines = qa.map(function(item, i) {
    return (i + 1) + ". " + item.q + " → " + item.a;
  }).join("\n");

  const prompt =
    'Tum ek friendly personality analyst ho jo Roman Urdu/Hinglish mein likhta hai (jaisa log WhatsApp par likhte hain, ' +
    'English words mix karke). "' + name + '" naam ke insaan ne yeh sawalon ke jawab diye:\n\n' + lines + '\n\n' +
    'In answers ke base par ' + name + ' ki personality ka ek warm, specific 3-4 sentence ka analysis likho — unke actual ' +
    'choices ka reference do (generic baatein mat likho, specific raho). End mein ek chota "personality type" ka naam bhi ' +
    'do (2-3 words, jaise "The Calm Strategist"). Sirf raw JSON object return karo, koi markdown fence: ' +
    '{"title":"...","analysis":"..."}';

  const raw = callGemini(prompt);
  const parsed = extractJson(raw);
  if (parsed && typeof parsed.analysis === "string") {
    return { title: parsed.title || "", analysis: parsed.analysis };
  }
  return null;
}

/* ---------------- GEMINI: CORE CALL ---------------- */
function callGemini(prompt) {
  const apiKey = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (!apiKey) return "";

  const url = "https://generativelanguage.googleapis.com/v1beta/models/" + GEMINI_MODEL + ":generateContent";
  const options = {
    method: "post",
    contentType: "application/json",
    headers: { "x-goog-api-key": apiKey },
    payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] }),
    muteHttpExceptions: true
  };

  try {
    const res = UrlFetchApp.fetch(url, options);
    const json = JSON.parse(res.getContentText());
    const text = json.candidates && json.candidates[0] && json.candidates[0].content &&
      json.candidates[0].content.parts && json.candidates[0].content.parts[0] &&
      json.candidates[0].content.parts[0].text;
    return text || "";
  } catch (e) {
    return "";
  }
}

function extractJson(text) {
  if (!text) return null;
  let cleaned = text.trim().replace(/^```json/i, "").replace(/^```/, "").replace(/```$/, "").trim();
  try {
    return JSON.parse(cleaned);
  } catch (e) {
    const match = cleaned.match(/[\[{][\s\S]*[\]}]/);
    if (match) {
      try { return JSON.parse(match[0]); } catch (e2) { return null; }
    }
    return null;
  }
}

/* ---------------- SHEET HELPERS ---------------- */
function getRecordsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Records");
  if (!sheet) {
    sheet = ss.insertSheet("Records");
    sheet.appendRow(["date", "name", "scores", "sessionQuestions", "answers", "email", "analysis"]);
  }
  return sheet;
}

function updateEmailForRecord(sheet, date, name, email) {
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === date && values[i][1] === name) {
      sheet.getRange(i + 1, 6).setValue(email);
      break;
    }
  }
}

function safeParse(value, fallback) {
  try { return JSON.parse(value); } catch (e) { return fallback; }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
