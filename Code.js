ï»¿// ============================================================
// PHELWICK & CO. â€” INTELLIGENCE PIPELINE v5
// Fresh project. bootstrapProject() creates sheet + triggers.
// ============================================================

// â”€â”€ SHEET NAMES â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
const SS = () => {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch(e) {}
  const id = PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID")
    || "1IAlnmv0A_hMGvqd_a3VAFAQuvq3YMHqLqLVettlXxKM";
  return SpreadsheetApp.openById(id);
};
const SHEET = (name) => SS().getSheetByName(name);

const S_CAND  = "CANDIDATES";
const S_PIPE  = "PIPELINE";
const S_CONF  = "CONFIRMED";
const S_ARCH  = "ARCHIVE";
const S_LOGS  = "LOGS";
const S_BLACK = "BLACKLIST";
const S_TOKENS = "TOKENS";

// â”€â”€ COLUMN MAPS â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
const CAND = { ROW_ID:1, NAME:2, TITLE:3, COMPANY:4, LOCATION:5, LINKEDIN:6, SOURCE_URL:7, SOURCE_TYPE:8, DECISION:9 };
const PIPE = { ROW_ID:1, NAME:2, TITLE:3, COMPANY:4, LOCATION:5, SOURCE_URL:6, LINKEDIN:7, EMAIL:8, EMAIL_CONF:9, PORTFOLIO:10, RESEARCH:11, SCORE:12, RATIONALE:13, RESEARCH_OK:14, DEEP:15, EMAIL_DUP:16, DRAFT_A:17, DRAFT_B:18, APPROVAL:19, SEND_FROM:20, SEND_STATUS:21, REPLY:22, REPLY_CLASS:23, FOLLOWUP_COUNT:24, FOLLOWUP_DRAFT:25, CLIENT_STATUS:26, MARKET:27, SOURCE_TAG:28, NOTES:29, SUBJECT_A:30, SUBJECT_B:31 };
const CONF = { ROW_ID:1, NAME:2, TITLE:3, COMPANY:4, LOCATION:5, EMAIL:6, MARKET:7, DATE_CONF:8, CARD_ORD:9, CARD_VENDOR:10, CARD_TRACK:11, CERT_ORD:12, CERT_VENDOR:13, DELIVERY:14, NOTES:15 };
const LOG  = { TS:1, BOT:2, PROCESSED:3, SUCCESS:4, FAILURES:5, KEYS:6, EXEC_TIME:7, NOTES:8 };
const TOK  = { TOKEN:1, CLIENT_ROW_ID:2, CLIENT_NAME:3, NDA_DATE:4, CREATED_AT:5, EXPIRES_AT:6, USED:7 };

// â”€â”€ AI MODEL â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
const MODEL_LARGE = "nvidia/nemotron-3-ultra-550b-a55b:free";
const MODEL_JSON  = "mistralai/mistral-7b-instruct:free";
const MODEL_DRAFT = "nvidia/nemotron-3-ultra-550b-a55b:free";

// â”€â”€ MARKET TIMEZONES â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
const MARKET_TZ = { UAE:"Asia/Dubai", UK:"Europe/London", SG:"Asia/Singapore", US:"America/New_York", EU:"Europe/Berlin", SAUDI:"Asia/Riyadh", GULF:"Asia/Dubai" };

// â”€â”€ QUERY ROTATION POOLS â”€â”€
const QUERY_POOL = [
  // UAE â€” rental portfolio owners
  "rental portfolio owner Dubai site:linkedin.com/in",
  "property rental director Dubai site:linkedin.com/in",
  "car rental owner fleet Dubai site:linkedin.com/in",
  "rental company founder UAE site:linkedin.com/in",
  "apartment rental owner Dubai site:linkedin.com/in",
  "equipment rental director UAE site:linkedin.com/in",
  "rental portfolio investor Abu Dhabi site:linkedin.com/in",
  "property rental owner Sharjah site:linkedin.com/in",
  "rental fleet owner Dubai site:linkedin.com/in",
  "short term rental owner Dubai site:linkedin.com/in",
  "holiday rental portfolio Dubai site:linkedin.com/in",
  "retail rental owner UAE site:linkedin.com/in",
  "office rental director Dubai site:linkedin.com/in",
  "labour accommodation rental UAE site:linkedin.com/in",
  "mixed rental portfolio owner Dubai site:linkedin.com/in",
  // Saudi / Gulf
  "rental portfolio owner Riyadh site:linkedin.com/in",
  "property rental director Jeddah site:linkedin.com/in",
  "car rental owner Saudi Arabia site:linkedin.com/in",
  "rental company founder Kuwait site:linkedin.com/in",
  "apartment rental owner Bahrain site:linkedin.com/in",
  // UK
  "rental portfolio owner London site:linkedin.com/in",
  "property rental director Manchester site:linkedin.com/in",
  "buy to let rental owner UK site:linkedin.com/in",
  "rental portfolio investor London site:linkedin.com/in",
  "short term rental owner London site:linkedin.com/in",
  "HMO rental owner UK site:linkedin.com/in",
  "rental fleet owner UK site:linkedin.com/in",
  "equipment rental director London site:linkedin.com/in",
  // Singapore
  "rental portfolio owner Singapore site:linkedin.com/in",
  "property rental director Singapore site:linkedin.com/in",
  "car rental owner Singapore site:linkedin.com/in",
  "short term rental owner Singapore site:linkedin.com/in",
  // US
  "rental portfolio owner New York site:linkedin.com/in",
  "property rental director Miami site:linkedin.com/in",
  "car rental owner Los Angeles site:linkedin.com/in",
  "rental fleet director Chicago site:linkedin.com/in",
  "short term rental owner Miami site:linkedin.com/in",
  // EU
  "rental portfolio owner Amsterdam site:linkedin.com/in",
  "property rental director Berlin site:linkedin.com/in",
  "car rental owner Paris site:linkedin.com/in",
  "rental portfolio investor Frankfurt site:linkedin.com/in",
  // Additional UAE depth
  "rental income portfolio Dubai site:linkedin.com/in",
  "residential rental owner JVC Dubai site:linkedin.com/in",
  "rental units owner Al Barsha site:linkedin.com/in",
  "rental property owner JLT Dubai site:linkedin.com/in",
  "vacation rental owner Dubai site:linkedin.com/in",
  "rental income director UAE site:linkedin.com/in",
  "rental assets owner Abu Dhabi site:linkedin.com/in",
  "rental business founder Dubai site:linkedin.com/in"
];

// â”€â”€ NEWS QUERY POOL â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
const NEWS_QUERY_POOL = [
  "rental portfolio owner Dubai expansion 2026",
  "car rental fleet owner UAE growth 2026",
  "property rental investor Dubai 2026",
  "rental business founder UAE 2026",
  "short term rental portfolio Dubai 2026",
  "equipment rental company owner UAE 2026",
  "rental fleet expansion Dubai 2026",
  "property rental owner London 2026",
  "rental portfolio growth Singapore 2026",
  "holiday rental owner Dubai 2026"
];

// ============================================================
// BOOTSTRAP â€” creates spreadsheet, sheets, headers, triggers
// Run this ONCE after clasp login --creds creds.json
// ============================================================
function bootstrapProject() {
  const props = PropertiesService.getScriptProperties();

  const ss   = SpreadsheetApp.create("Phelwick Intelligence Pipeline");
  const ssId = ss.getId();
  props.setProperty("SPREADSHEET_ID", ssId);
  console.log("Created spreadsheet: " + ss.getUrl());

  ss.getActiveSheet().setName(S_CAND);
  [S_PIPE, S_CONF, S_ARCH, S_LOGS, S_BLACK].forEach(name => ss.insertSheet(name));

  ss.getSheetByName(S_CAND).appendRow([
    "ROW_ID","NAME","TITLE","COMPANY","LOCATION","LINKEDIN","SOURCE_URL","SOURCE_TYPE","DECISION"
  ]);
  ss.getSheetByName(S_PIPE).appendRow([
    "ROW_ID","NAME","TITLE","COMPANY","LOCATION","SOURCE_URL","LINKEDIN","EMAIL","EMAIL_CONF",
    "PORTFOLIO","RESEARCH","SCORE","RATIONALE","RESEARCH_OK","DEEP","EMAIL_DUP",
    "DRAFT_A","DRAFT_B","APPROVAL","SEND_FROM","SEND_STATUS","REPLY","REPLY_CLASS",
    "FOLLOWUP_COUNT","FOLLOWUP_DRAFT","CLIENT_STATUS","MARKET","SOURCE_TAG","NOTES"
  ]);
  ss.getSheetByName(S_CONF).appendRow([
    "ROW_ID","NAME","TITLE","COMPANY","LOCATION","EMAIL","MARKET","DATE_CONF",
    "CARD_ORD","CARD_VENDOR","CARD_TRACK","CERT_ORD","CERT_VENDOR","DELIVERY","NOTES"
  ]);
  ss.getSheetByName(S_ARCH).appendRow([
    "ROW_ID","SOURCE_SHEET","NAME","TITLE","COMPANY","ARCHIVED_AT","REASON"
  ]);
  ss.getSheetByName(S_LOGS).appendRow([
    "TIMESTAMP","BOT","PROCESSED","SUCCESS","FAILURES","KEYS_USED","EXEC_TIME_S","NOTES"
  ]);
  ss.getSheetByName(S_BLACK).appendRow([
    "DOMAIN","COMPANY","REASON","ADDED_AT"
  ]);

  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("bot1_findCandidates").timeBased().atHour(21).everyDays(1).inTimezone("Asia/Dubai").create();
  ScriptApp.newTrigger("bot5_monitorReplies").timeBased().everyHours(2).create();
  ScriptApp.newTrigger("dailyHealthCheck").timeBased().atHour(8).everyDays(1).inTimezone("Asia/Dubai").create();

  const url = ss.getUrl();
  console.log("=== BOOTSTRAP COMPLETE ===");
  console.log("Spreadsheet URL: " + url);
  console.log("Sheets: CANDIDATES, PIPELINE, CONFIRMED, ARCHIVE, LOGS, BLACKLIST");
  console.log("Triggers: Bot1 daily 21:00 Dubai | Bot5 every 2h | HealthCheck 08:00 Dubai");
  console.log("Next: add API keys in Script Properties, then clasp run debugAll");
  writeLog("BOOTSTRAP", 0, 1, 0, [], 0, "Project bootstrapped. ID: " + ssId);
  return url;
}

// ============================================================
// MENU
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Phelwick")
    .addItem("Bot 1 â€” Find Candidates",      "bot1_findCandidates")
    .addItem("Bot 2 â€” Enrich & Score",        "bot2_enrichAndScore")
    .addItem("Bot 3 â€” Deep Research + Email", "bot3_deepResearch")
    .addItem("Bot 4 â€” Draft Emails",          "bot4_draftEmails")
    .addItem("Bot 5 â€” Monitor Replies",       "bot5_monitorReplies")
    .addSeparator()
    .addItem("Promote KEEP to PIPELINE",      "promoteKeepers")
    .addItem("Run Quarterly Archive",         "quarterlyArchive")
    .addItem("Run Weekly Backup",             "weeklyBackup")
    .addSeparator()
    .addItem("Debug: Test All APIs",          "debugAll")
    .addToUi();
}

// ============================================================
// API KEY GETTERS
// ============================================================
function getORKeys()          { return getPropKeys(["OR_KEY_1","OR_KEY_2","OR_KEY_3","OR_KEY_4"]); }
function getSERPKeys()        { return getPropKeys(["SERP_KEY_1","SERP_KEY_2","SERP_KEY_3","SERP_KEY_4","SERP_KEY_5","SERP_KEY_6"]); }
function getHunterKeys()      { return getPropKeys(["HUNTER_KEY_1","HUNTER_KEY_2","HUNTER_KEY_3"]); }
function getTombaKeys()       { return getPropKeys(["TOMBA_KEY_1","TOMBA_KEY_2","TOMBA_KEY_3"]); }
function getGetProspectKeys() { return getPropKeys(["GETPROSPECT_KEY_1","GETPROSPECT_KEY_2"]); }
function getApolloKeys()      { return getPropKeys(["APOLLO_KEY_1","APOLLO_KEY_2"]); }
function getSnovKeys()        { return getPropKeys(["SNOV_CLIENT_ID","SNOV_CLIENT_SECRET"]); }
function getSkrappKeys()      { return getPropKeys(["SKRAPP_KEY_1","SKRAPP_KEY_2"]); }

function getPropKeys(names) {
  const props = PropertiesService.getScriptProperties();
  const keys  = names.map(n => props.getProperty(n)).filter(Boolean);
  if (keys.length === 0) throw new Error("No keys found for: " + names[0]);
  return keys;
}

// ============================================================
// UTILITIES
// ============================================================
function generateRowId() {
  return "PH-" + Date.now() + "-" + Math.floor(Math.random() * 9000 + 1000);
}

function isBlacklisted(company, email) {
  const data       = SHEET(S_BLACK).getDataRange().getValues();
  const domains    = data.slice(1).map(r => (r[0] || "").toLowerCase().trim());
  const companies  = data.slice(1).map(r => (r[1] || "").toLowerCase().trim());
  const emailDomain = email ? email.split("@")[1] : "";
  const companyLow  = (company || "").toLowerCase();
  return domains.includes(emailDomain) || companies.some(c => c && companyLow.includes(c));
}

function buildDedupIndex() {
  const data   = SHEET(S_CAND).getDataRange().getValues();
  const urls   = new Set();
  const hashes = new Set();
  data.slice(1).forEach(r => {
    const linkedin = (r[CAND.LINKEDIN - 1] || "").toLowerCase().trim();
    const name     = (r[CAND.NAME     - 1] || "").toLowerCase().trim();
    const company  = (r[CAND.COMPANY  - 1] || "").toLowerCase().trim();
    const domain   = company.replace(/\s+(ltd|llc|inc|group|properties|capital|real estate|realty|assets|fund|partners|holdings|investments|management)\.?$/i, "").trim();
    if (linkedin) urls.add(linkedin);
    if (name && domain) hashes.add(name + "|" + domain);
  });
  return { urls, hashes };
}

function isDuplicate(name, company, linkedin, index) {
  const linkedinLow = (linkedin || "").toLowerCase().trim();
  const nameLow     = (name    || "").toLowerCase().trim();
  const domain      = (company || "").toLowerCase().replace(/\s+(ltd|llc|inc|group|properties|capital|real estate|realty|assets|fund|partners|holdings|investments|management)\.?$/i, "").trim();
  if (linkedinLow && index.urls.has(linkedinLow)) return true;
  if (nameLow && domain && index.hashes.has(nameLow + "|" + domain)) return true;
  return false;
}

function writeLog(bot, processed, success, failures, keys, execTime, notes) {
  const sheet = SHEET(S_LOGS);
  if (!sheet) return;
  sheet.appendRow([new Date().toISOString(), bot, processed, success, failures,
    keys.join(", "), execTime, notes]);
}

function detectMarket(location) {
  const l = (location || "").toLowerCase();
  if (l.includes("dubai") || l.includes("uae") || l.includes("abu dhabi") ||
      l.includes("sharjah") || l.includes("qatar") || l.includes("riyadh") ||
      l.includes("saudi") || l.includes("gulf") || l.includes("mena") ||
      l.includes("middle east") || l.includes("united arab")) return "UAE";
  if (l.includes("london") || l.includes("uk") || l.includes("united kingdom") ||
      l.includes("manchester") || l.includes("edinburgh") || l.includes("birmingham") ||
      l.includes("leeds") || l.includes("bristol")) return "UK";
  if (l.includes("singapore")) return "SG";
  if (l.includes("new york") || l.includes("los angeles") || l.includes("miami") ||
      l.includes("chicago") || l.includes("united states") || l.includes("usa") ||
      l.includes("san francisco") || l.includes("boston")) return "US";
  if (l.includes("amsterdam") || l.includes("frankfurt") || l.includes("paris") ||
      l.includes("berlin") || l.includes("madrid") || l.includes("milan") ||
      l.includes("europe") || l.includes("munich") || l.includes("zurich")) return "EU";
  return "OTHER";
}

function getOptimalSendTime(market) {
  const tz = MARKET_TZ[market] || "UTC";
  try {
    const localHour = parseInt(Utilities.formatDate(new Date(), tz, "H"), 10);
    const localDay  = Utilities.formatDate(new Date(), tz, "EEE");
    const isWeekend = localDay === "Sat" || localDay === "Sun";
    if (isWeekend || localHour >= 16) return "Queue: next business day 09:00 " + market + " (" + tz + ")";
    if (localHour < 9)                return "Queue: today 09:00 " + market + " (" + tz + ")";
    return "Queue: now (business hours) " + market + " (" + tz + ")";
  } catch(e) { return "Queue: check timezone â€” " + tz; }
}

function callAI(prompt, model, maxTokens, systemMsg) {
  const keys = getORKeys();
  const messages = [];
  if (systemMsg) messages.push({ role: "system", content: systemMsg });
  messages.push({ role: "user", content: prompt });
  for (let k = 0; k < keys.length; k++) {
    try {
      const res = UrlFetchApp.fetch("https://openrouter.ai/api/v1/chat/completions", {
        method: "POST",
        headers: {
          "Authorization": "Bearer " + keys[k],
          "Content-Type": "application/json",
          "HTTP-Referer": "https://phelwick.pro",
          "X-Title": "Phelwick Intelligence Pipeline"
        },
        payload: JSON.stringify({
          model: model || MODEL_LARGE,
          messages: messages,
          temperature: 0.2,
          max_tokens: maxTokens || 1000,
          reasoning: { effort: "none" }
        }),
        muteHttpExceptions: true
      });
      const json = JSON.parse(res.getContentText());
      if (json.error) { console.log("OR key " + k + " error: " + JSON.stringify(json.error)); if (json.error.code === 429) continue; continue; }
      if (!json.choices?.[0]) { console.log("OR key " + k + ": no choices in response"); continue; }
      const msg = json.choices[0].message;
      const answer = (msg.content || "").trim();
      if (!answer) { console.log("OR key " + k + ": empty content"); continue; }
      return answer;
    } catch(e) { continue; }
  }
  throw new Error("All OR keys exhausted.");
}

function callAIEmail(prompt) {
  const marked = prompt + '\n\nWrite the email between these exact markers and nowhere else:\n---BEGIN EMAIL---\n---END EMAIL---';
  const raw = callAI(marked, MODEL_DRAFT, 2000);
  const START_MARKER = '---BEGIN EMAIL---';
  const END_MARKER   = '---END EMAIL---';
  const s = raw.indexOf(START_MARKER);
  const e = raw.indexOf(END_MARKER);
  if (s !== -1 && e !== -1 && e > s) {
    const extracted = raw.slice(s + START_MARKER.length, e).trim();
    if (extracted === 'NEEDS_MANUAL_REVIEW') return 'NEEDS_MANUAL_REVIEW';
    // Reject if the model only put the sign-off inside the markers (body was in its reasoning)
    if (extracted.length > 100 && extracted.split('\n').filter(function(l){ return l.trim(); }).length > 3) {
      return extracted;
    }
  }
  // Check if the fallback output is also flagged
  if (raw.split('\n').some(function(l){ return l.trim() === 'NEEDS_MANUAL_REVIEW'; })) {
    return 'NEEDS_MANUAL_REVIEW';
  }
  // Fallback: extract by footer pattern
  const FOOTERS = [
    "Should you prefer not to receive further correspondence, do let us know.",
    "If you would prefer not to hear from us, a brief reply to that effect is sufficient."
  ];
  for (const f of FOOTERS) {
    const fi = raw.lastIndexOf(f);
    if (fi === -1) continue;
    const before = raw.slice(0, fi);
    const si = before.lastIndexOf("Phelwick & Co.");
    if (si === -1) continue;
    const lines = before.slice(0, si).split('\n');
    const REASONING = /^(The user|Let me|I (must|need|should|will|cannot|think)|Looking at|But |Wait|Actually|Now[, ]|This |For |The (issue|problem|task|key|structure|constraint|email|draft)|Total:|My draft:|Also,|Since )/i;
    let start = lines.length;
    for (let i = lines.length - 1; i >= 0; i--) {
      const l = lines[i].trim();
      if (!l) continue;
      if (REASONING.test(l) || l.length > 220) { start = i + 1; break; }
      start = i;
    }
    return lines.slice(start).join('\n').trim() + '\n\nPhelwick & Co.\n\n' + f;
  }
  return raw.trim();
}

function generateSubject(bodyText) {
  const prompt = `Apply these subject line rules to the email body. Return ONLY {"subject":"..."} â€” nothing else.

RULE 1 â€” A specific named place tied to a deal, acquisition, dollar amount, or asset count:
  QUALIFIES: "$126M into Tokyo residential" â†’ {"subject":"Tokyo â€” a note"}
             "expansion into Dubai South" â†’ {"subject":"Dubai South â€” a note"}
             "42 assets across Mohammed Bin Rashid City" â†’ {"subject":"Mohammed Bin Rashid City â€” a note"}
             "move into Canary Wharf" â†’ {"subject":"Canary Wharf â€” a note"}
  DOES NOT QUALIFY: "the Dubai market" / "London operations" / "UAE exposure" (general references)
  Strip possessives and qualifiers from the place name. Never abbreviate.
  If two places qualify, use the more specific one (district beats city).

  CRITICAL â€” Company names â‰  place names. If the body mentions a location that is also part of a company name, extract ONLY the place name by stripping the company-specific suffix:
    "DIFC Properties" â†’ "DIFC"
    "Canary Wharf Group" â†’ "Canary Wharf"
    "Dubai South Development" â†’ "Dubai South"
    "Tokyo Residential Holdings" â†’ "Tokyo"
  The subject line must never contain a company name. Locations only.

RULE 2 â€” No qualifying place, but email angle is operational complexity:
  â†’ {"subject":"A note on operations"}

RULE 3 â€” Everything else:
  â†’ {"subject":"A note"}

EMAIL BODY:
${bodyText}`;
  try {
    const result = callAIJson(prompt, MODEL_LARGE, 400);
    return (result && result.subject) ? result.subject.trim() : 'A note';
  } catch(e) {
    return 'A note';
  }
}

const JSON_SYSTEM = "You are a JSON API. Output ONLY valid JSON â€” no explanation, no preamble, no markdown.";

function _extractJson(raw) {
  // Strip <think>...</think> reasoning blocks (DeepSeek, Nemotron, etc.)
  let cleaned = raw.replace(/<think>[\s\S]*?<\/think>/gi, "");
  // Strip markdown fences
  cleaned = cleaned.replace(/```json\n?/g, "").replace(/```\n?/g, "").trim();
  const start = cleaned.indexOf("{");
  if (start === -1) return null;
  let end = cleaned.lastIndexOf("}");
  if (end === -1) {
    const fragment = cleaned.substring(start);
    const depth = (fragment.match(/\{/g)||[]).length - (fragment.match(/\}/g)||[]).length;
    cleaned = fragment + "\"\"}" + "}".repeat(Math.max(0, depth - 1));
  } else {
    cleaned = cleaned.substring(start, end + 1);
  }
  try { return JSON.parse(cleaned); } catch(e) { return null; }
}

function callAIJson(prompt, model, maxTokens) {
  const tokens = Math.max(maxTokens || 1000, 400);
  // First attempt with the requested model (Nemotron or similar)
  const raw1 = callAI(prompt, model || MODEL_LARGE, tokens, JSON_SYSTEM);
  const r1   = _extractJson(raw1);
  if (r1) return r1;
  // Retry with Mistral â€” no reasoning trace, reliable JSON output
  const raw2 = callAI(prompt, MODEL_JSON, tokens, JSON_SYSTEM);
  const r2   = _extractJson(raw2);
  if (r2) return r2;
  throw new Error("No JSON in response: " + raw1.substring(0, 120));
}

function serpSearch(query, type) {
  const keys = getSERPKeys();
  for (let k = 0; k < keys.length; k++) {
    try {
      const params = type === "news" ? "&tbm=nws&num=10" : "&num=10";
      const url = "https://serpapi.com/search.json?api_key=" + keys[k]
        + "&engine=google" + params + "&q=" + encodeURIComponent(query);
      const res  = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
      const json = JSON.parse(res.getContentText());
      if (json.error) { continue; }
      return type === "news" ? (json.news_results || []) : (json.organic_results || []);
    } catch(e) { continue; }
  }
  return [];
}

// ============================================================
// BOT 1 â€” FIND CANDIDATES
// ============================================================
function bot1_findCandidates() {
  const START  = Date.now();
  const MAX_MS = 270000;
  const sheet  = SHEET(S_CAND);
  const index  = buildDedupIndex();
  const props  = PropertiesService.getScriptProperties();
  let added = 0, failures = 0;

  console.log("Bot 1 starting. Target: 3 candidates from unified pool.");

  // Rotate through unified query pool
  let qIdx = parseInt(props.getProperty("LAST_QUERY_IDX") || "0");
  const startIdx = qIdx;

  // Helper: run a single query and add a candidate if found
  function tryQuery(query, regionLabel, locationFallback) {
    if (Date.now() - START > MAX_MS) return false;
    const results = serpSearch(query, "web");
    for (const item of results) {
      if (!item.link || !item.link.includes("linkedin.com/in/")) continue;
      const person = extractPersonFromSnippet(item.title || "", item.snippet || "");
      if (!person) continue;
      if (isBlacklisted(person.company, "")) continue;
      if (isDuplicate(person.name, person.company, item.link, index)) continue;
      const location = person.location || locationFallback || inferLocationFromQuery(query);
      sheet.appendRow([generateRowId(), person.name, person.title, person.company,
        location, item.link, item.link, "LINKEDIN", ""]);
      index.urls.add(item.link.toLowerCase());
      added++;
      console.log(regionLabel + ": " + person.name + " | " + person.company);
      Utilities.sleep(600);
      return true;
    }
    return false;
  }

  // Try 3 queries from the pool (with news fallback on first miss)
  for (let attempt = 0; attempt < 3 && (Date.now() - START) < MAX_MS; attempt++) {
    const query = QUERY_POOL[qIdx % QUERY_POOL.length];
    const location = inferLocationFromQuery(query);
    console.log("--- ATTEMPT " + (attempt + 1) + ": " + query + " ---");
    qIdx++;

    if (tryQuery(query, location || "Global", location)) {
      continue; // got one, move on
    }

    // News fallback
    const newsOffset = qIdx % NEWS_QUERY_POOL.length;
    for (const nq of NEWS_QUERY_POOL.slice(newsOffset, newsOffset + 2)) {
      if (Date.now() - START > MAX_MS) break;
      const results = serpSearch(nq, "web");
      for (const item of results) {
        const person = extractPersonFromNews(item.title || "", item.snippet || "");
        if (!person || isBlacklisted(person.company, "") || isDuplicate(person.name, person.company, "", index)) continue;
        sheet.appendRow([generateRowId(), person.name, person.title, person.company,
          person.location || inferLocationFromQuery(nq), "", item.link, "NEWS", ""]);
        index.hashes.add(person.name.toLowerCase() + "|" + person.company.toLowerCase());
        added++;
        console.log("News: " + person.name + " | " + person.company);
        Utilities.sleep(600);
        break;
      }
      if (added >= attempt + 1) break;
    }

    if (added < attempt + 1) {
      failures++;
      console.log("No candidate found for attempt " + (attempt + 1) + ".");
    }
  }

  // Advance index by how many we consumed (wrap around)
  props.setProperty("LAST_QUERY_IDX", String(qIdx % QUERY_POOL.length));

  const execTime = Math.round((Date.now() - START) / 1000);
  writeLog("BOT1", added + failures, added, failures, ["SERP_KEY_1-3"], execTime,
    "queries:" + (qIdx - startIdx));
  console.log("Bot 1 done. Added: " + added + "  Time: " + execTime + "s");
}

function extractPersonFromSnippet(title, snippet) {
  const nameMatch  = title.match(/^([^-|]+)/);
  const titleMatch = title.match(/-\s*([^|at]+?)(?:\s+at\s+|\s*\|)/i);
  const compMatch  = title.match(/\bat\s+([^|]+)/i)
    || snippet.match(/(?:at|@)\s+([A-Z][^,.]+(?:Group|Capital|Properties|Real Estate|Realty|Assets|Fund|Partners|Holdings|Investments|Management)[^,.]*)(?:,|\.|\||$)/i);
  const name    = nameMatch ? nameMatch[1].trim() : "";
  const company = compMatch ? compMatch[1].trim() : "";
  if (!name || !company) return null;
  const locMatch = snippet.match(/([A-Z][a-z]+(?:\s+[A-Z][a-z]+)*),\s*([A-Z][a-z]+(?:\s+[A-Z][a-z]+)*)/);
  return { name, title: titleMatch ? titleMatch[1].trim() : "", company, location: locMatch ? locMatch[0] : "" };
}

function extractPersonFromNews(title, snippet) {
  const TITLE_KW = /\b(CEO|MD|Managing Director|Principal|Director|Chairman|Founder|President|Owner|Head of|Partner|Chief Executive Officer)\b/i;
  const combined = (title + " " + snippet).substring(0, 500);
  if (!TITLE_KW.test(combined)) return null;

  // Cleans name: keeps only properly-capitalised words (case-sensitive)
  const cleanName = (raw) => (raw || "").split(/\s+/).filter(w => /^[A-Z]/.test(w) && w.length > 1).slice(0, 5).join(" ");
  // Cleans company: strips leading junk up to the last recognisable company word
  const cleanCompany = (raw) => {
    if (!raw) return "";
    const m = raw.match(/([A-Z][a-zA-Z\s&'-]{2,50}(?:Group|Capital|Properties|Real Estate|Realty|Assets|Fund|Partners|Holdings|Investments|Management|Developments|Development|Group|LLC|Ltd|Inc|Corp|Company|Consultancy|Advisory)?)/);
    return m ? m[1].trim() : raw.trim().substring(0, 50);
  };

  // Pattern 1: "Company appointed Name as Title"
  const p1 = combined.match(/([A-Z][^.]{3,50}?)\s+(?:has |have )?appointed\s+([A-Z][a-zA-Z'-]+(?:\s[A-Z][a-zA-Z'-]+){1,4})\s+as\s+([^,.]{5,50})/i);
  if (p1 && TITLE_KW.test(p1[3])) return { name: cleanName(p1[2]), title: p1[3].trim(), company: cleanCompany(p1[1]), location: "" };

  // Pattern 2: "Name appointed as Title (at Company)?"
  const p2 = combined.match(/([A-Z][a-zA-Z'-]+(?:\s[A-Z][a-zA-Z'-]+){1,4})\s+(?:has been |was )?appointed\s+(?:as\s+)?([^,.]{5,50}?)(?:\s+(?:at|of)\s+([A-Z][^,.]{3,60}))?[.,]/i);
  if (p2 && TITLE_KW.test(p2[2])) return { name: cleanName(p2[1]), title: p2[2].trim(), company: cleanCompany(p2[3] || ""), location: "" };

  // Pattern 3: "Title Name" (CEO John Smith / Chairman Muhammad Binghatti)
  const p3 = combined.match(/\b(CEO|Chairman|Managing Director|MD|President|Founder|Principal)\s+((?:[A-Z][a-zA-Z'-]+\s){1,4}[A-Z][a-zA-Z'-]+)/);
  if (p3) {
    const compMatch = combined.match(/(?:at|of|for)\s+([A-Z][^,.]{3,50})/i);
    return { name: cleanName(p3[2]), title: p3[1].trim(), company: cleanCompany(compMatch ? compMatch[1] : ""), location: "" };
  }

  // Pattern 4: "Name (Title), Company"
  const p4 = combined.match(/([A-Z][a-zA-Z'-]+(?:\s[A-Z][a-zA-Z'-]+){1,4})\s*\(((?:CEO|MD|Managing Director|Director|Co-founder|Founder|President|Principal|Chairman|Owner|Partner)[^)]{0,40})\)[^,]{0,20},\s*([A-Z][^,.]{3,50})/i);
  if (p4) return { name: cleanName(p4[1]), title: p4[2].trim(), company: cleanCompany(p4[3]), location: "" };

  // AI fallback
  try {
    const result = callAIJson(`Extract any named real estate executive from this text. Names may be Western, Arabic, or Asian.
Text: ${combined.substring(0, 400)}
Return ONLY: {"name":"Full Name","title":"role","company":"company name","location":"city if found"}
If no named executive, return: {"name":null}`, MODEL_LARGE, 120);
    if (!result || !result.name || result.name === "null") return null;
    return { name: cleanName(result.name), title: result.title || "", company: cleanCompany(result.company || ""), location: result.location || "" };
  } catch(e) { return null; }
}

function inferLocationFromQuery(query) {
  if (query.includes("arabianbusiness") || query.includes("zawya") ||
      query.includes("gulfbusiness")    || query.includes("gulfnews") ||
      query.includes("thenationalnews")) return "Dubai, UAE";
  if (query.includes("propertyweek") || query.includes("estatesgazette")) return "London, UK";
  if (query.includes("businesstimes")) return "Singapore";
  if (query.includes("propertieu"))    return "Europe";
  return "";
}

function fetchCompaniesHouse() {
  const results = [];
  const queries = [
    "real estate Managing Director London site:linkedin.com/in",
    "property portfolio principal UK site:linkedin.com/in",
    "real estate CEO Edinburgh Manchester site:linkedin.com/in"
  ];
  for (const query of queries) {
    if (results.length >= 2) break;
    for (const item of serpSearch(query, "web").slice(0, 5)) {
      if (results.length >= 2) break;
      if (!item.link || !item.link.includes("linkedin.com/in/")) continue;
      const person = extractPersonFromSnippet(item.title || "", item.snippet || "");
      if (!person) continue;
      results.push({ name: person.name, title: person.title || "Director", company: person.company, sourceUrl: item.link });
    }
  }
  return results;
}

function fetchSingaporeEU() {
  const results = [];
  const queries = [
    "real estate CEO Singapore property principal site:linkedin.com/in",
    "property fund Managing Director Amsterdam Frankfurt site:linkedin.com/in",
    "real estate principal director Paris Berlin site:linkedin.com/in"
  ];
  for (const query of queries) {
    if (results.length >= 2) break;
    for (const item of serpSearch(query, "web").slice(0, 5)) {
      if (results.length >= 2) break;
      if (!item.link || !item.link.includes("linkedin.com/in/")) continue;
      const person = extractPersonFromSnippet(item.title || "", item.snippet || "");
      if (!person) continue;
      let location = person.location;
      if (!location) {
        if (query.includes("Singapore"))                                     location = "Singapore";
        else if (query.includes("Amsterdam") || query.includes("Frankfurt")) location = "Amsterdam, Netherlands";
        else if (query.includes("Paris") || query.includes("Berlin"))        location = "Europe";
      }
      results.push({ name: person.name, title: person.title || "Director",
        company: person.company, location: location || "Singapore/EU", sourceUrl: item.link });
    }
  }
  return results;
}

// ============================================================
// TEST HELPER â€” marks all pending CANDIDATES as KEEP
// ============================================================
function markAllKeep() {
  const sheet = SHEET(S_CAND);
  const data = sheet.getDataRange().getValues();
  let count = 0;
  for (let i = 1; i < data.length; i++) {
    const dec = (data[i][CAND.DECISION - 1] || "").toString().trim().toUpperCase();
    if (dec === "" || dec === "PENDING") {
      sheet.getRange(i + 1, CAND.DECISION).setValue("KEEP");
      count++;
    }
  }
  console.log("Marked " + count + " candidate(s) as KEEP.");
}

// TEST HELPER â€” enables TEST_MODE so Bot 3 processes HIGH + MEDIUM
// ============================================================
function enableTestMode() {
  PropertiesService.getScriptProperties().setProperty("TEST_MODE", "true");
  console.log("TEST_MODE enabled.");
}

// TEST HELPER â€” sets APPROVAL = "OK" on all rows that have a draft
// ============================================================
function approveAllDrafts() {
  const sheet = SHEET(S_PIPE);
  const data = sheet.getDataRange().getValues();
  let count = 0;
  for (let i = 1; i < data.length; i++) {
    const draftA = (data[i][PIPE.DRAFT_A - 1] || "").toString().trim();
    if (draftA) {
      sheet.getRange(i + 1, PIPE.APPROVAL).setValue("OK");
      count++;
    }
  }
  console.log("Set APPROVAL=OK on " + count + " row(s).");
}

// TEST HELPER â€” forces all PIPELINE rows to HIGH + RESEARCH_OK
// ============================================================
function setAllHigh() {
  const sheet = SHEET(S_PIPE);
  const data = sheet.getDataRange().getValues();
  let count = 0;
  for (let i = 1; i < data.length; i++) {
    const name = (data[i][PIPE.NAME - 1] || "").toString().trim();
    if (!name) continue;
    sheet.getRange(i + 1, PIPE.SCORE).setValue("HIGH");
    sheet.getRange(i + 1, PIPE.RESEARCH_OK).setValue("OK");
    if (!data[i][PIPE.RESEARCH - 1]) {
      sheet.getRange(i + 1, PIPE.RESEARCH).setValue("Confirmed senior real estate principal. Public profile indicates active portfolio management in target market.");
    }
    count++;
  }
  console.log("Forced HIGH score + RESEARCH_OK on " + count + " row(s).");
}

// TEST HELPER â€” clears injected email so Bot 3 can find the real one
// ============================================================
function clearInjectedEmail() {
  const sheet = SHEET(S_PIPE);
  const data = sheet.getDataRange().getValues();
  let count = 0;
  for (let i = 1; i < data.length; i++) {
    const email = (data[i][PIPE.EMAIL - 1] || "").toString().trim();
    const name  = (data[i][PIPE.NAME  - 1] || "").toString().trim();
    if (!name) continue;
    // Clear email/conf so Bot 3 retries; keep DEEP research already gathered
    sheet.getRange(i + 1, PIPE.EMAIL     ).setValue("");
    sheet.getRange(i + 1, PIPE.EMAIL_CONF).setValue("");
    sheet.getRange(i + 1, PIPE.EMAIL_DUP ).setValue("");
    sheet.getRange(i + 1, PIPE.DEEP      ).setValue("");
    sheet.getRange(i + 1, PIPE.SEND_STATUS).setValue("");
    count++;
    console.log("Cleared email for: " + name + " (was: " + email + ")");
  }
  console.log("Cleared " + count + " row(s) â€” ready for Bot 3 real email search.");
}

// TEST HELPER â€” injects a test email address on rows missing one
// ============================================================
function injectTestEmail(testAddress) {
  const addr = testAddress || PropertiesService.getScriptProperties().getProperty("TEST_EMAIL") || "ozain612@gmail.com";
  const sheet = SHEET(S_PIPE);
  const data = sheet.getDataRange().getValues();
  let count = 0;
  for (let i = 1; i < data.length; i++) {
    const name = (data[i][PIPE.NAME - 1] || "").toString().trim();
    if (!name) continue;
    sheet.getRange(i + 1, PIPE.EMAIL).setValue(addr);
    sheet.getRange(i + 1, PIPE.EMAIL_CONF).setValue(100);
    count++;
  }
  console.log("Injected test email (" + addr + ") on " + count + " row(s).");
}

// TEST HELPER â€” inject fake rows to exercise every UI view
// ============================================================
function injectTestRows() {
  const sheet = SHEET(S_PIPE);

  const FAKE_DEEP = "PORTFOLIO SCALE: 42 assets under active management across Dubai and Abu Dhabi.\nNAMED ASSETS OR LOCATIONS: Mohammed Bin Rashid City, Business Bay, Downtown Dubai.\nRECENT ACTIVITY: Acquired three Grade-A office blocks in DIFC, Q1 2025.\nGROWTH SIGNAL: Portfolio grew from 18 assets in 2020 to 42 in 2024 â€” consistent 15% YoY expansion.\nEMAIL OPENING FACT (Draft A): Al Faris Group's portfolio of 42 assets across Mohammed Bin Rashid City and Business Bay â€” expanded from 18 in 2020 â€” represents a depth of operational complexity few advisory firms are positioned to address.\nOPERATIONAL ANGLE (Draft B): Portfolios managing 40+ assets across two major UAE markets invariably reach a point where fragmented operational data becomes the constraint on further growth.";

  const FAKE_DRAFT_A = "Al Faris Group's portfolio of 42 assets across Mohammed Bin Rashid City and Business Bay â€” expanded steadily from 18 since 2020 â€” represents a depth of operational complexity that quietly outpaces most advisory arrangements.\n\nAt this scale, consolidated visibility across assets becomes the infrastructure problem that precedes everything else.\n\nPhelwick & Co. works with a select group of principals on exactly this. If a brief conversation is of interest, we are available.\n\nPhelwick & Co.\ndirector@phelwick.pro\n\nShould you prefer not to receive further correspondence, do let us know.";

  const FAKE_DRAFT_B = "Portfolios managing 40+ assets across two major UAE markets invariably reach a point where fragmented operational data becomes the constraint on further growth.\n\nAl Faris Group's expansion since 2020 into Mohammed Bin Rashid City and Business Bay reflects the kind of scaling complexity Phelwick & Co. was built to address.\n\nWe would welcome a brief introductory conversation at your convenience.\n\nPhelwick & Co.\npartnerships@phelwick.pro\n\nShould you prefer not to receive further correspondence, do let us know.";

  const rows = [
    // 1 â€” staged at Research review (scored HIGH, no RESEARCH_OK yet)
    ["TEST-01","Khalid Al Mansoori","Managing Director","Al Faris Group","Dubai, UAE","https://example.com","https://linkedin.com/in/test-khalid","","","42 assets, UAE","Khalid Al Mansoori is the MD of Al Faris Group, a Dubai-based real estate firm managing 42 assets across MBR City and Business Bay. The group has expanded steadily since 2020 with three DIFC acquisitions in Q1 2025.","HIGH","42 assets across MBR City and DIFC â€” Q1 2025 acquisition confirmed.","","","","","","","",""],
    // 2 â€” staged at Research review (scored MEDIUM, no RESEARCH_OK yet)
    ["TEST-02","Sophie Chambers","Head of Real Estate","Chambers Capital","London, UK","https://example.com","https://linkedin.com/in/test-sophie","","","Â£220m AUM, London","Sophie Chambers leads real estate at Chambers Capital, a London-based fund with Â£220m AUM focused on Central London offices and mixed-use developments.","MEDIUM","Â£220m AUM, Central London focus confirmed.","","","","","","","",""],
    // 3 â€” staged at Email Entry (HIGH, RESEARCH_OK, no email found)
    ["TEST-03","Wei Zhang","Principal","Xinhu Zhongbao","Singapore, SG","https://example.com","https://linkedin.com/in/test-wei","","","S$500m AUM, Singapore",FAKE_DEEP.substring(0,200),"HIGH","S$500m AUM across Singapore and Hong Kong office portfolios.","OK",FAKE_DEEP,"EMAIL NOT FOUND â€” LINKEDIN SOURCE ONLY","","","","",""],
    // 4 â€” staged at Drafts (HIGH, researched, email found, drafts ready, no approval yet)
    ["TEST-04","Marcus Elliot","Chief Investment Officer","Elliot Property Group","Dubai, UAE","https://example.com","https://linkedin.com/in/test-marcus","marcus.elliot@elliotegroup.ae","0.91","38 assets, UAE",FAKE_DEEP.substring(0,200),"HIGH","38 assets across JBR and Palm Jumeirah, confirmed in 2024 annual report.","OK",FAKE_DEEP,"",FAKE_DRAFT_A,FAKE_DRAFT_B,"","",""],
    // 5 â€” staged at Drafts (MEDIUM, draft ready)
    ["TEST-05","Priya Nair","Portfolio Manager","Nair Capital","Dubai, UAE","https://example.com","https://linkedin.com/in/test-priya","priya.nair@naircapital.com","0.78","18 assets, UAE","Priya Nair manages 18 residential and commercial assets for Nair Capital across Dubai Marina and JBR.","MEDIUM","18 assets, Dubai Marina and JBR confirmed.","OK","Deep research data for Priya Nair.","",FAKE_DRAFT_A,FAKE_DRAFT_B,"","",""],
    // 6 â€” approval picked (Draft A selected, not yet sent)
    ["TEST-06","Thomas Hargreave","Managing Partner","Hargreave Real Estate","London, UK","https://example.com","https://linkedin.com/in/test-thomas","t.hargreave@hargreave.co.uk","0.95","Â£180m AUM, London","Thomas Hargreave is Managing Partner at Hargreave Real Estate, a London-based principal firm managing Â£180m across Central London and Canary Wharf.","HIGH","Â£180m AUM across Central London and Canary Wharf.","OK","Deep research for Thomas.","",FAKE_DRAFT_A,FAKE_DRAFT_B,"A","director@phelwick.pro",""],
    // 7 â€” already sent
    ["TEST-07","Amira Al Rashid","Chief Executive Officer","Rashid Properties","Abu Dhabi, UAE","https://example.com","https://linkedin.com/in/test-amira","amira@rashidproperties.ae","0.97","55 assets, UAE","Amira Al Rashid is CEO of Rashid Properties, Abu Dhabi's third-largest private real estate operator with 55 assets across Yas Island and Al Reem.","HIGH","55 assets, Yas Island and Al Reem â€” largest Abu Dhabi private operator by asset count.","OK","Deep research for Amira.","",FAKE_DRAFT_A,FAKE_DRAFT_B,"A","director@phelwick.pro","SENT"]
  ];

  rows.forEach(function(r) { sheet.appendRow(r); });
  return { injected: rows.length };
}

// TEST HELPER â€” inject fake candidates to exercise Candidates view
// ============================================================
function injectTestCandidates() {
  const sheet = SHEET(S_CAND);
  // CAND columns: ROW_ID,NAME,TITLE,COMPANY,LOCATION,LINKEDIN,SOURCE_URL,SOURCE_TYPE,DECISION
  const rows = [
    ["TC-01","David Whitmore","Managing Director","Whitmore Capital Partners","London, UK","https://linkedin.com/in/test-dw","https://example.com/dw","linkedin",""],
    ["TC-02","Nadia Al Hamdan","Head of Asset Management","Gulf Real Estate Group","Dubai, UAE","https://linkedin.com/in/test-nadia","https://example.com/nadia","linkedin",""],
    ["TC-03","Benjamin Okafor","Chief Investment Officer","Okafor Property Fund","Singapore, SG","https://linkedin.com/in/test-ben","https://example.com/ben","news",""],
    ["TC-04","Isabelle Moreau","Portfolio Director","Moreau Patrimoine","Paris, France","https://linkedin.com/in/test-isabelle","https://example.com/isabelle","linkedin",""],
    ["TC-05","Rajan Mehta","Executive Director","Mehta Real Assets","Dubai, UAE","https://linkedin.com/in/test-rajan","https://example.com/rajan","news",""],
  ];
  rows.forEach(function(r) { sheet.appendRow(r); });
  return { injected: rows.length };
}

// TEST HELPER â€” remove all TEST-XX and TC-XX rows from both sheets
// ============================================================
function removeTestRows() {
  const pipeSheet = SHEET(S_PIPE);
  const candSheet = SHEET(S_CAND);
  let removed = 0;

  const pipeData = pipeSheet.getDataRange().getValues();
  for (let i = pipeData.length - 1; i >= 1; i--) {
    if (String(pipeData[i][PIPE.ROW_ID - 1]).startsWith("TEST-")) {
      pipeSheet.deleteRow(i + 1);
      removed++;
    }
  }
  const candData = candSheet.getDataRange().getValues();
  for (let i = candData.length - 1; i >= 1; i--) {
    if (String(candData[i][CAND.ROW_ID - 1]).startsWith("TC-")) {
      candSheet.deleteRow(i + 1);
      removed++;
    }
  }
  return { removed: removed };
}

// TEST HELPER â€” force LOW score on all still-unscored rows (when AI keeps failing)
// ============================================================
function forceScoreUnscored() {
  const sheet = SHEET(S_PIPE);
  const data  = sheet.getDataRange().getValues();
  let   count = 0;
  for (let i = 1; i < data.length; i++) {
    const name  = (data[i][PIPE.NAME  - 1] || "").toString().trim();
    const score = (data[i][PIPE.SCORE - 1] || "").toString().trim();
    if (!name || score) continue;
    sheet.getRange(i + 1, PIPE.SCORE    ).setValue("LOW");
    sheet.getRange(i + 1, PIPE.RESEARCH ).setValue("Insufficient public data to score. Manual review needed.");
    sheet.getRange(i + 1, PIPE.RATIONALE).setValue("Forced LOW â€” AI scoring timed out.");
    count++;
  }
  return { forced: count };
}

// TEST HELPER â€” sets RESEARCH_OK = "OK" on all scored PIPELINE rows
// ============================================================
function approveAllScored() {
  const sheet = SHEET(S_PIPE);
  const data = sheet.getDataRange().getValues();
  let count = 0;
  for (let i = 1; i < data.length; i++) {
    const score = (data[i][PIPE.SCORE - 1] || "").toString().trim();
    const resOk = (data[i][PIPE.RESEARCH_OK - 1] || "").toString().trim();
    if (score && resOk !== "OK") {
      sheet.getRange(i + 1, PIPE.RESEARCH_OK).setValue("OK");
      count++;
    }
  }
  console.log("Approved " + count + " scored row(s) for deep research.");
}

// TEST HELPER â€” checks if AI returns valid JSON
// ============================================================
function testAIJson() {
  try {
    const result = callAIJson('Return: {"status":"working","model":"ok"}', MODEL_LARGE, 400);
    return result;
  } catch(e) { return { error: e.message }; }
}

// TEST HELPER â€” debug why cleanCompanyFields finds 0 rows
// ============================================================
function debugCleanCompany() {
  const sheet = SHEET(S_PIPE);
  const data  = sheet.getDataRange().getValues();
  const results = [];
  for (let i = 1; i < data.length; i++) {
    const name    = (data[i][PIPE.NAME    - 1] || "").toString().trim();
    const company = (data[i][PIPE.COMPANY - 1] || "").toString();
    const score   = (data[i][PIPE.SCORE   - 1] || "").toString().trim();
    if (!name) continue;
    const firstChar = company.charCodeAt(0);
    const hasDot = company.includes("Â·") || company.includes("â€¢") || company.includes("Â·");
    const likelyGarbage = company.length > 60 || hasDot || /^[a-z'"]/.test(company) || company.trim() === "..." || company.trim() === "";
    results.push({ row: i+1, name: name.substring(0,20), company: company.substring(0,40), score: score||'â€”', firstCharCode: firstChar, hasDot: hasDot, likelyGarbage: likelyGarbage });
  }
  return results;
}

// TEST HELPER â€” AI-cleans company field for rows with garbage data
// ============================================================
function cleanCompanyFields() {
  const sheet  = SHEET(S_PIPE);
  const data   = sheet.getDataRange().getValues();
  let   fixed  = 0;
  const errors = [];
  for (let i = 1; i < data.length; i++) {
    const name    = (data[i][PIPE.NAME    - 1] || "").toString().trim();
    const company = (data[i][PIPE.COMPANY - 1] || "").toString().trim();
    const score   = (data[i][PIPE.SCORE   - 1] || "").toString().trim();
    if (!name || score) continue;
    const hasDot = company.includes("Â·") || company.includes("â€¢") || company.includes("Â·");
    const likelyGarbage = company.length > 60 || hasDot || /^[a-z'"]/.test(company) || company === "..." || company === "";
    if (!likelyGarbage) continue;
    try {
      const result = callAIJson(
        `A LinkedIn profile was scraped. The "company" field may contain bio/headline text instead of a company name.
Name: ${name}
Raw company field: ${company}

Extract ONLY the actual company or employer name (2-5 words). If genuinely ambiguous, use the most recognisable brand present.
Return ONLY: {"company":"Company Name"}`, MODEL_LARGE, 50);
      if (result.company && result.company.length < 80) {
        sheet.getRange(i + 1, PIPE.COMPANY).setValue(result.company);
        fixed++;
      }
    } catch(e) { errors.push('row' + (i+1) + ': ' + e.message); }
    Utilities.sleep(300);
  }
  return { fixed: fixed, errors: errors };
}

// DIAGNOSTIC â€” logs pipeline state summary via clasp run
// ============================================================
function pipelineStatus() {
  const data = SHEET(S_PIPE).getDataRange().getValues().slice(1);
  const rows = data.filter(r => (r[PIPE.NAME-1]||'').toString().trim());
  const summary = rows.map(function(r, idx) {
    return {
      row: idx + 2,
      name: r[PIPE.NAME-1],
      company: r[PIPE.COMPANY-1],
      score: r[PIPE.SCORE-1] || 'â€”',
      resOk: r[PIPE.RESEARCH_OK-1] || 'â€”',
      email: r[PIPE.EMAIL-1] ? 'YES' : 'NO',
      deep: r[PIPE.DEEP-1] ? 'YES' : 'NO',
      draftA: r[PIPE.DRAFT_A-1] ? 'YES' : 'NO',
      notes: (r[PIPE.NOTES-1]||'').toString().substring(0,80)
    };
  });
  return { total: rows.length, rows: summary };
}

// ============================================================
// SEND APPROVED â€” sends DRAFT_A for rows where APPROVAL = "OK"
// In TEST_MODE: sends to TEST_EMAIL instead of prospect email
// Uses SEND_FROM column (defaults to director@phelwick.pro)
// ============================================================
function sendApproved() {
  const sheet    = SHEET(S_PIPE);
  const data     = sheet.getDataRange().getValues();
  const testMode = PropertiesService.getScriptProperties().getProperty("TEST_MODE") === "true";
  const testAddr = PropertiesService.getScriptProperties().getProperty("TEST_EMAIL") || "";
  const DEFAULT_FROM = "director@phelwick.pro";
  let sent = 0, skipped = 0;

  for (let i = 1; i < data.length; i++) {
    const row      = data[i];
    const name     = (row[PIPE.NAME        - 1] || "").toString().trim();
    const email    = (row[PIPE.EMAIL       - 1] || "").toString().trim();
    const draftA   = (row[PIPE.DRAFT_A     - 1] || "").toString().trim();
    const draftB   = (row[PIPE.DRAFT_B     - 1] || "").toString().trim();
    const approval = (row[PIPE.APPROVAL    - 1] || "").toString().trim().toUpperCase();
    const status   = (row[PIPE.SEND_STATUS - 1] || "").toString().trim();
    const sendFrom = (row[PIPE.SEND_FROM   - 1] || "").toString().trim() || DEFAULT_FROM;
    if (!name || !email) continue;
    // Accept "A", "B", or legacy "OK" (OK defaults to Draft A)
    if (!["A", "B", "OK"].includes(approval)) continue;
    if (status === "SENT") { skipped++; continue; }

    const body = (approval === "B" && draftB) ? draftB : draftA;
    if (!body) continue;

    const subjectA   = (row[PIPE.SUBJECT_A - 1] || "").toString().trim();
    const subjectB   = (row[PIPE.SUBJECT_B - 1] || "").toString().trim();
    const subjectLine = (approval === "B" && subjectB) ? subjectB : (subjectA || "Phelwick & Co.");
    const recipient  = (testMode && testAddr) ? testAddr : email;
    const subject    = testMode ? "[TEST] " + subjectLine + " â€” " + name : subjectLine;

    try {
      GmailApp.sendEmail(recipient, subject, body, { from: sendFrom, name: "Phelwick & Co." });
      sheet.getRange(i + 1, PIPE.SEND_STATUS).setValue("SENT");
      sheet.getRange(i + 1, PIPE.SEND_FROM  ).setValue(sendFrom);
      sheet.getRange(i + 1, PIPE.NOTES).setValue(
        "Sent Draft " + approval + " from " + sendFrom +
        (testMode ? " [TESTâ†’" + recipient + "]" : "") + " " + new Date().toISOString()
      );
      console.log("Sent Draft " + approval + ": " + name + " | from: " + sendFrom + " | to: " + recipient);
      sent++;
    } catch(e) {
      sheet.getRange(i + 1, PIPE.NOTES).setValue("SEND_ERR: " + e.message);
      console.log("Send failed for " + name + ": " + e.message);
    }
    Utilities.sleep(1000);
  }
  console.log("sendApproved done. Sent: " + sent + ", skipped (already sent): " + skipped);
}

// TEST HELPER â€” resets SEND_STATUS so rows can be re-sent
// ============================================================
function resetSentStatus() {
  const sheet = SHEET(S_PIPE);
  const data = sheet.getDataRange().getValues();
  let count = 0;
  for (let i = 1; i < data.length; i++) {
    if ((data[i][PIPE.SEND_STATUS - 1] || "").toString().trim() === "SENT") {
      sheet.getRange(i + 1, PIPE.SEND_STATUS).setValue("");
      count++;
    }
  }
  console.log("Reset SEND_STATUS on " + count + " row(s).");
}

// ============================================================
// PROMOTE: KEEP rows -> PIPELINE
// ============================================================
function promoteKeepers() {
  const candSheet = SHEET(S_CAND);
  const pipeSheet = SHEET(S_PIPE);
  const data      = candSheet.getDataRange().getValues();
  const pipeIds   = new Set(pipeSheet.getDataRange().getValues().slice(1).map(r => r[0]));
  let promoted = 0;

  for (let i = 1; i < data.length; i++) {
    const row      = data[i];
    const decision = (row[CAND.DECISION - 1] || "").toString().trim().toUpperCase();
    const rowId    = row[CAND.ROW_ID - 1];
    if (decision !== "KEEP" || pipeIds.has(rowId)) continue;
    const location = row[CAND.LOCATION - 1];
    const emptyRow = new Array(29).fill("");
    emptyRow[PIPE.ROW_ID     - 1] = rowId;
    emptyRow[PIPE.NAME       - 1] = row[CAND.NAME       - 1];
    emptyRow[PIPE.TITLE      - 1] = row[CAND.TITLE      - 1];
    emptyRow[PIPE.COMPANY    - 1] = row[CAND.COMPANY    - 1];
    emptyRow[PIPE.LOCATION   - 1] = location;
    emptyRow[PIPE.SOURCE_URL - 1] = row[CAND.SOURCE_URL - 1];
    emptyRow[PIPE.LINKEDIN   - 1] = row[CAND.LINKEDIN   - 1];
    emptyRow[PIPE.MARKET     - 1] = detectMarket(location);
    emptyRow[PIPE.SOURCE_TAG - 1] = row[CAND.SOURCE_TYPE - 1];
    pipeSheet.appendRow(emptyRow);
    candSheet.getRange(i + 1, CAND.DECISION).setValue("PROMOTED");
    pipeIds.add(rowId);
    promoted++;
  }
  console.log(promoted + " candidate(s) promoted to PIPELINE.");
}

// ============================================================
// BOT 2 â€” ENRICH & SCORE
// ============================================================
function bot2_enrichAndScore() {
  const START   = Date.now();
  const sheet   = SHEET(S_PIPE);
  const data    = sheet.getDataRange().getValues();
  let processed = 0, success = 0, failures = 0;

  for (let i = 1; i < data.length; i++) {
    if (Date.now() - START > 270000) break;
    const row       = data[i];
    const name      = row[PIPE.NAME      - 1];
    const title     = row[PIPE.TITLE     - 1] || "";
    const company   = row[PIPE.COMPANY   - 1];
    const location  = row[PIPE.LOCATION  - 1] || "";
    const score     = row[PIPE.SCORE     - 1];
    const sourceUrl = row[PIPE.SOURCE_URL - 1];
    if (!name || !company || score) continue;
    if (processed >= 5) break;
    processed++;

    try {
      let articleText = "";
      let snippetOnly = false;

      // Source 1 â€” original source URL (skip LinkedIn, it blocks fetches)
      if (sourceUrl && !sourceUrl.includes("linkedin.com")) {
        try {
          const resp = UrlFetchApp.fetch(sourceUrl, { muteHttpExceptions: true });
          articleText = resp.getContentText().replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").substring(0, 3000);
          if (articleText.length < 200) { snippetOnly = true; articleText = ""; }
        } catch(e) { snippetOnly = true; }
      }

      // Source 2 â€” news search for person + company
      if (!articleText) {
        const newsResults = serpSearch('"' + name + '" "' + company + '"', "news");
        if (newsResults.length > 0) {
          try {
            const resp = UrlFetchApp.fetch(newsResults[0].link, { muteHttpExceptions: true });
            articleText = resp.getContentText().replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").substring(0, 3000);
            if (articleText.length < 200) { snippetOnly = true; articleText = newsResults[0].snippet || ""; }
          } catch(e) { snippetOnly = true; articleText = newsResults[0].snippet || ""; }
          // Append additional news snippets for richer context
          if (snippetOnly) {
            articleText += " " + newsResults.slice(1, 3).map(r => r.snippet || "").join(" ");
          }
        }
      }

      // Source 3 â€” company portfolio web search
      if (!articleText || (snippetOnly && articleText.length < 300)) {
        const compSnippets = serpSearch('"' + company + '" portfolio properties assets real estate', "web")
          .slice(0, 3).map(r => r.snippet || "").filter(Boolean).join(" ");
        articleText = (articleText + " " + compSnippets).trim();
        if (!articleText) snippetOnly = true;
      }

      // Source 4 â€” company website direct fetch (finds portfolio pages, about pages, asset lists)
      if (snippetOnly || articleText.length < 400) {
        const siteResults = serpSearch(company + ' real estate portfolio', "web").slice(0, 4);
        for (const r of siteResults) {
          if (!r.link) continue;
          if (r.link.includes("linkedin.com") || r.link.includes("twitter.com") || r.link.includes("facebook.com")) continue;
          try {
            const text = UrlFetchApp.fetch(r.link, { muteHttpExceptions: true })
              .getContentText().replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").substring(0, 2500);
            if (text.length > 300) {
              articleText = (articleText + " " + text).trim();
              snippetOnly = false;
              break;
            }
          } catch(e) { if (r.snippet) articleText = (articleText + " " + r.snippet).trim(); }
          Utilities.sleep(200);
        }
      }

      const result = callAIJson(`You are a due-diligence analyst at Phelwick & Co. Your output feeds an AI email drafter â€” fact quality determines outreach quality.

PROSPECT: ${name}, ${row[PIPE.TITLE-1]} at ${company} (${row[PIPE.LOCATION-1]})
SOURCE: ${sourceUrl || "LinkedIn"}
CONTENT: ${articleText || "No content available."}
SNIPPET_ONLY: ${snippetOnly}

CANDIDATE BASELINE (confirmed by Bot 1 from LinkedIn â€” treat as verified):
Name: ${name} | Title: ${title} | Company: ${company} | Location: ${location}

SCORING â€” apply in this order:
SCORE CRITERIA â€” RENTAL ASSET OWNERS:

We target anyone who owns or manages 15+ rentable assets
of any type â€” apartments, cars, offices, retail units,
equipment, labour accommodation, or mixed.

The operational pain: 15-20+ rental assets means 15-20+
contracts, renewal dates, payment records, maintenance
schedules, and availability windows running across
disconnected systems. We consolidate everything into
one private dashboard.

Score HIGH when ALL of these are true:
- Owns or manages 15+ rentable assets (any type)
- "Rent" or "rental" confirmed in profile, company name,
  or public description
- Private owner, founder, or director â€” not an employee
  of a large institutional rental company
- No sophisticated rental management platform visible
  (no Yardi, MRI, or dedicated fleet management software)

Score MEDIUM when:
- Right rental profile but asset count unclear or below 15
- OR rental keyword confirmed but scale ambiguous
- OR right scale but platform status unknown

Score LOW when:
- Insufficient information to confirm rental activity
- Single asset confirmed
- Pure investor with no operational rental activity

Flag as DISCARD when POSITIVE EVIDENCE of:
- Employee at large institutional rental company
  (Hertz, Avis, Budget, Emaar, Hamptons, Savills etc.)
- Broker or agent â€” not an owner
- Existing sophisticated rental management platform confirmed

CRITICAL RULE: Do NOT score LOW simply because no external article or content was found. LinkedIn-sourced candidates often have no press coverage â€” that is expected. If the candidate fits the building owner profile from their own profile, score at least MEDIUM.

FIELDS TO EXTRACT:
research â€” 4 sentences maximum. Cover: (1) who they are and what the company does, (2) portfolio scale with exact numbers if stated in source, (3) named properties/locations/markets if mentioned, (4) most recent deal, expansion, or appointment. Write plainly â€” no adjectives, no superlatives. If no external content found, summarise what can be inferred from the candidate profile alone.
rationale â€” The single most specific verifiable fact justifying the score. If external content exists, cite it (number, named asset, or location). If no external content, state: "Senior title [Title] at [Company] in premium market [Location] â€” no external content found." Do NOT state "no verifiable information" for senior-title candidates.
portfolio â€” Concise scale from source only. E.g. "40+ assets, UAE" or "Â£500m AUM, London" or "" if not in source.

If SNIPPET_ONLY is true and score would be HIGH, cap at MEDIUM. Append "[SNIPPET_ONLY]" to rationale.
Return ONLY raw JSON, no markdown:
{"score":"HIGH|MEDIUM|LOW","research":"...","rationale":"...","portfolio":"..."}`,
        MODEL_LARGE, 4000);

      sheet.getRange(i+1, PIPE.SCORE    ).setValue(result.score);
      sheet.getRange(i+1, PIPE.RESEARCH ).setValue(result.research);
      sheet.getRange(i+1, PIPE.RATIONALE).setValue(result.rationale + (snippetOnly && !result.rationale.includes("SNIPPET_ONLY") ? " [SNIPPET_ONLY]" : ""));
      sheet.getRange(i+1, PIPE.PORTFOLIO).setValue(result.portfolio || "");
      sheet.getRange(i+1, PIPE.RESEARCH_OK).setValue("");

      const scoreCell = sheet.getRange(i+1, PIPE.SCORE);
      if      (result.score === "HIGH")   scoreCell.setBackground("#0d2b1a").setFontColor("#34d399");
      else if (result.score === "MEDIUM") scoreCell.setBackground("#2b1f04").setFontColor("#f59e0b");
      else                                scoreCell.setBackground("#2b0a0a").setFontColor("#f87171");
      success++;
    } catch(e) {
      sheet.getRange(i+1, PIPE.NOTES).setValue("RETRY â€” BOT2_ERR: " + e.message);
      failures++;
    }
    Utilities.sleep(500);
  }

  const execTime = Math.round((Date.now() - START) / 1000);
  writeLog("BOT2", processed, success, failures, ["OR_KEY_1-4"], execTime, success + " scored.");
  console.log("Bot 2 done. " + success + " scored.");
}

// ============================================================
// BOT 3 â€” DEEP RESEARCH + EMAIL FINDING
// ============================================================
function bot3_deepResearch() {
  const START   = Date.now();
  const sheet   = SHEET(S_PIPE);
  const data    = sheet.getDataRange().getValues();
  let processed = 0, success = 0, failures = 0;
  const keysUsed = new Set();

  const targetScores = ["HIGH"];

  for (let i = 1; i < data.length; i++) {
    if (Date.now() - START > 270000) break;
    const row       = data[i];
    const score     = row[PIPE.SCORE       - 1];
    const resOk     = row[PIPE.RESEARCH_OK - 1];
    const deep      = row[PIPE.DEEP        - 1];
    if (!targetScores.includes(score) || resOk !== "OK" || deep) continue;
    if (processed >= 5) break;
    processed++;

    const name      = row[PIPE.NAME       - 1];
    const company   = row[PIPE.COMPANY    - 1];

    try {
      // One SERP search per row â€” snippets only, no article fetch
      const results = serpSearch('"' + name + '" "' + company + '" rental assets', "web");
      const snippets = results.slice(0, 3)
        .map(r => r.snippet || r.title || "")
        .filter(s => s)
        .join("\n");

      let deepContext = "";
      if (snippets.length > 20) {
        try {
          const parsed = callAIJson(`From these search snippets about ${name} at ${company}, extract ONLY:
1. How many rentable assets do they appear to own or manage?
   Give a number or range if exact count not found.
   If unknown write: UNKNOWN
2. What type of assets are they?
   (apartments / cars / offices / retail / equipment /
    labour accommodation / mixed â€” pick the closest)
   If unknown write: UNKNOWN

Return ONLY raw JSON:
{"assetCount": "23 apartments" or "40-50 vehicles" or "UNKNOWN", "assetType": "apartments" or "cars" or "mixed" or "UNKNOWN"}

SNIPPETS:
${snippets}`, MODEL_LARGE, 1000);
          const count = (parsed.assetCount || "UNKNOWN").toString().trim();
          const type  = (parsed.assetType  || "UNKNOWN").toString().trim();
          deepContext = "Asset count: " + count + " | Asset type: " + type;
        } catch(e) { deepContext = "Asset count: UNKNOWN | Asset type: UNKNOWN"; }
      } else {
        deepContext = "Asset count: UNKNOWN | Asset type: UNKNOWN";
      }

      sheet.getRange(i+1, PIPE.DEEP).setValue(deepContext);
      success++;
    } catch(e) {
      sheet.getRange(i+1, PIPE.NOTES).setValue("RETRY â€” BOT3_ERR: " + e.message);
      failures++;
    }
    Utilities.sleep(600);
  }

  const execTime = Math.round((Date.now() - START) / 1000);
  writeLog("BOT3", processed, success, failures, Array.from(keysUsed), execTime,
    success + " rows researched."
  );
  console.log("Bot 3 done. " + success + " rows researched.");
}

function tryTomba(linkedinUrl, keysUsed) {
  for (const key of getTombaKeys()) {
    try {
      const json = JSON.parse(UrlFetchApp.fetch(
        "https://api.tomba.io/v1/linkedin?url=" + encodeURIComponent(linkedinUrl),
        { headers: { "X-Tomba-Key": key, "X-Tomba-Secret": "" }, muteHttpExceptions: true }
      ).getContentText());
      if (json?.data?.email) { keysUsed.add("TOMBA"); return [json.data.email, Math.round((json.data.score || 0.7) * 100)]; }
    } catch(e) {}
  }
  return ["", 0];
}

function tryGetProspect(linkedinUrl, keysUsed) {
  for (const key of getGetProspectKeys()) {
    try {
      const json = JSON.parse(UrlFetchApp.fetch(
        "https://api.getprospect.com/public/v1/email/find?linkedInUrl=" + encodeURIComponent(linkedinUrl),
        { headers: { "apiKey": key }, muteHttpExceptions: true }
      ).getContentText());
      if (json?.email) { keysUsed.add("GETPROSPECT"); return [json.email, json.confidence || 75]; }
    } catch(e) {}
  }
  return ["", 0];
}

function tryHunter(name, company, keysUsed) {
  const parts     = name.split(" ");
  const firstName = parts[0] || "";
  const lastName  = parts[parts.length - 1] || "";
  const domain    = company.toLowerCase().replace(/[^a-z0-9]/g, "").substring(0, 20) + ".com";
  for (const key of getHunterKeys()) {
    try {
      const json = JSON.parse(UrlFetchApp.fetch(
        "https://api.hunter.io/v2/email-finder?first_name=" + encodeURIComponent(firstName)
        + "&last_name=" + encodeURIComponent(lastName) + "&domain=" + encodeURIComponent(domain)
        + "&api_key=" + key, { muteHttpExceptions: true }
      ).getContentText());
      if (json?.data?.email) { keysUsed.add("HUNTER"); return [json.data.email, json.data.confidence || 70]; }
    } catch(e) {}
  }
  return ["", 0];
}

function tryHunterLinkedIn(linkedinUrl, keysUsed) {
  if (!linkedinUrl) return ["", 0];
  for (const key of getHunterKeys()) {
    try {
      const json = JSON.parse(UrlFetchApp.fetch(
        "https://api.hunter.io/v2/email-finder?linkedin_url=" + encodeURIComponent(linkedinUrl)
        + "&api_key=" + key, { muteHttpExceptions: true }
      ).getContentText());
      if (json?.data?.email) { keysUsed.add("HUNTER_LI"); return [json.data.email, json.data.confidence || 70]; }
    } catch(e) {}
  }
  return ["", 0];
}

function tryApollo(linkedinUrl, keysUsed) {
  // Apollo /v1/people/match requires a paid plan â€” skip gracefully on 403
  if (!linkedinUrl) return ["", 0];
  for (const key of getApolloKeys()) {
    try {
      const resp = UrlFetchApp.fetch("https://api.apollo.io/v1/people/match", {
        method: "post",
        contentType: "application/json",
        headers: { "X-Api-Key": key, "Cache-Control": "no-cache" },
        payload: JSON.stringify({ linkedin_url: linkedinUrl, reveal_personal_emails: true }),
        muteHttpExceptions: true
      });
      const code = resp.getResponseCode();
      if (code === 403 || code === 422) continue;
      if (code !== 200) continue;
      const data = JSON.parse(resp.getContentText());
      const person = data?.person;
      if (person?.email) {
        const conf = person.email_status === "verified" ? 95 : person.email_status === "likely to engage" ? 80 : 70;
        keysUsed.add("APOLLO");
        return [person.email, conf];
      }
    } catch(e) {}
  }
  return ["", 0];
}

function trySkrapp(linkedinUrl, keysUsed) {
  if (!linkedinUrl) return ["", 0];
  for (const key of getSkrappKeys()) {
    try {
      const resp = UrlFetchApp.fetch(
        "https://api.skrapp.io/api/v1/find?linkedInUrl=" + encodeURIComponent(linkedinUrl) + "&apiKey=" + key,
        { muteHttpExceptions: true }
      );
      if (resp.getResponseCode() !== 200) continue;
      const data = JSON.parse(resp.getContentText());
      if (data?.email) {
        keysUsed.add("SKRAPP");
        return [data.email, data.accuracy || 70];
      }
    } catch(e) {}
  }
  return ["", 0];
}

function trySnov(linkedinUrl, keysUsed) {
  if (!linkedinUrl) return ["", 0];
  const keys = getSnovKeys();
  if (keys.length < 2) return ["", 0];
  const [clientId, clientSecret] = keys;
  try {
    const tokenResp = UrlFetchApp.fetch("https://api.snov.io/v1/oauth/access_token", {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify({ grant_type: "client_credentials", client_id: clientId, client_secret: clientSecret }),
      muteHttpExceptions: true
    });
    const tokenCode = tokenResp.getResponseCode();
    if (tokenCode !== 200) return ["", 0];
    const token = JSON.parse(tokenResp.getContentText()).access_token;
    if (!token) return ["", 0];

    const resp = UrlFetchApp.fetch("https://api.snov.io/v1/get-emails-by-linkedin-profile", {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify({ access_token: token, linkedInUrl: linkedinUrl }),
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) return ["", 0];
    const data = JSON.parse(resp.getContentText());
    if (data?.emails?.length > 0) {
      const top = data.emails[0];
      keysUsed.add("SNOV");
      return [top.email, top.confidence || 70];
    }
  } catch(e) {}
  return ["", 0];
}

// â”€â”€ PHELWICK VOICE RULES (shared by Bot 4 and Bot 5) â”€â”€â”€â”€â”€â”€â”€â”€
const VOICE_RULES = `
FIRM: Phelwick & Co. â€” a private, invitation-only intelligence and data infrastructure advisory for elite real estate principals.

ATTITUDE: We do not chase clients. We identify principals worthy of our attention, evaluate them quietly, and extend a considered invitation â€” on our terms. The email must feel like receiving a note from a private bank, not a vendor pitch. The recipient should feel selected, not targeted.

VOCABULARY â€” USE NATURALLY: principal, engagement, advisory, bespoke, mandate, stewardship, architecture, consolidate, intelligence, retained, invitation, portfolio, complexity, scale, infrastructure, discretion

VOCABULARY â€” NEVER USE: clients, customers, users, features, pricing, plans, packages, solutions, seamless, innovative, cutting-edge, revolutionary, disruptive, game-changing, excited, thrilled, passionate, leverage, synergy, unlock, empower, streamline, get started, sign up, reach out, touch base, circle back, hop on a call

TONE RULES:
- No exclamation points. Ever.
- No rhetorical questions.
- No flattery. No "I came across your impressive..."
- No urgency language.
- No social proof.
- Short sentences. Let them breathe.
- State facts plainly. Let the weight of the facts do the work.
- Never explain what Phelwick does in more than one sentence.
- Never use the word "I" more than once per email.
- We are not asking for their business. We are offering our attention.
- Open with the recipient's first name only â€” standalone, full stop. Never in a salutation phrase. "James." not "Dear James," not "Hi James."
- Never fabricate a fact. If no specific, verifiable fact exists in the research data, the draft must not be written.
- Name the actual things that break. Not "operational complexity" or "data challenges" â€” specific systems and records: transaction records, yield models, deal flow, subledgers, counterparty intelligence, LP reporting cadences, asset registers.

STRUCTURE (exactly â€” do not deviate from this format):
Line 1: Recipient's first name only, followed by a full stop. Nothing else on this line.
Paragraph 1: Start with "Your" â€” one specific, verifiable move or fact about their portfolio, stated plainly. Then describe the operational consequence of that move in precise technical terms â€” name the actual things that break or become constrained. Use a dash or second sentence to connect the fact to the consequence.
[Blank line]
Paragraph 2 (two to three short sentences): What Phelwick works on and who it works with. What Phelwick is not. What Phelwick does not do â€” stated as operational fact, not a marketing claim.
[Blank line]
Paragraph 3 (one sentence): Decision belongs entirely with them. No ask, no urgency, no link, no Calendly. "If this is a conversation worth having, we are easy to reach." or equivalent.
[Blank line]
Sign-off: Phelwick & Co. (nothing else â€” no name, no title, no phone)
[Blank line]
Market footer.`;

const WRONG_TONE_EXAMPLE = `WRONG â€” never write like either of these:

(1) Salesy/informal: "Hi Mohammed, I came across your impressive work at Middle World Group and I'm really excited about what you're building! We help real estate leaders like you streamline their data infrastructure. Would love to hop on a quick call to share some ideas. Let me know!"

(2) Third-person company description â€” reads like a pitch, not a selection: "Elite Property DXB's integrated platform across Dubai's commercial market reflects a position that few brokerages reach before outgrowing their operational infrastructure. Phelwick & Co. works with a carefully chosen group of principals each quarter. If this is of any relevance, we are glad to make the time."

Both are wrong. The first is too eager. The second opens with a company description instead of a specific move, and reads like a vendor pitch disguised as a note.`;

const RIGHT_TONE_EXAMPLE = `CALIBRATION EXAMPLES â€” study these exactly. Match the length, register, sentence rhythm, and structure precisely. Do not deviate.

DRAFT A (director@phelwick.pro):
James.

Your expansion into Dubai South's commercial corridor is the kind of move that tends to quietly fracture the data layer underneath it â€” transaction records, yield models, and deal flow across submarkets that were never designed to talk to each other.

Phelwick & Co. works with a small number of principals navigating exactly this. We are not a vendor. We do not take on more than we can work with closely.

If this is a conversation worth having, we are easy to reach.

Phelwick & Co.

Should you prefer not to receive further correspondence, do let us know.

DRAFT B (partnerships@phelwick.pro) â€” same structure, different technical angle on the operational consequence:
James.

Your expansion into Dubai South's commercial corridor surfaces a specific tension in the advisory layer beneath it â€” deal flow sequencing, counterparty intelligence, and market-positioning data that were each managed on separate cadences now need to operate as one.

Phelwick & Co. works with a small number of principals on exactly this kind of transition. We are not a software provider. We do not maintain mandates we cannot give close attention to.

If this is relevant to where things currently stand, we are easy to reach.

Phelwick & Co.

Should you prefer not to receive further correspondence, do let us know.`;

// ============================================================
// BOT 4 â€” DRAFT EMAILS
// ============================================================
function bot4_draftEmails() {
  const START   = Date.now();
  const sheet   = SHEET(S_PIPE);
  const data    = sheet.getDataRange().getValues();
  let drafted = 0, failures = 0;

  const targetScores = ["HIGH", "MEDIUM"];

  for (let i = 1; i < data.length; i++) {
    if (Date.now() - START > 270000) break;
    const row     = data[i];
    const score   = row[PIPE.SCORE       - 1];
    const resOk   = row[PIPE.RESEARCH_OK - 1];
    const email   = row[PIPE.EMAIL       - 1];
    const conf    = parseFloat(row[PIPE.EMAIL_CONF - 1] || 0);
    const draftA  = row[PIPE.DRAFT_A     - 1];
    const dupFlag = row[PIPE.EMAIL_DUP   - 1];
    const manualEmail = email && conf === 0;
    const notes = (row[PIPE.NOTES - 1] || '').toString();
    if (!targetScores.includes(score) || resOk !== "OK" || !email || (!manualEmail && conf < 80) || draftA) continue;
    if (dupFlag && dupFlag.includes("DUPLICATE")) continue;
    if (notes.includes("NEEDS_MANUAL_REVIEW")) continue;
    if (drafted >= 3) break;

    const name     = row[PIPE.NAME     - 1];
    const title    = row[PIPE.TITLE    - 1];
    const company  = row[PIPE.COMPANY  - 1];
    const market   = row[PIPE.MARKET   - 1];
    const research = row[PIPE.RESEARCH - 1];
    const deep     = row[PIPE.DEEP     - 1];
    const footer   = (market === "UK" || market === "EU")
      ? "\n\nIf you would prefer not to hear from us, a brief reply to that effect is sufficient."
      : "\n\nShould you prefer not to receive further correspondence, do let us know.";

    try {
      const base = `${VOICE_RULES}

${WRONG_TONE_EXAMPLE}

${RIGHT_TONE_EXAMPLE}

PROSPECT CONTEXT:
This person owns or manages a rental portfolio â€” any asset type (apartments, cars, offices, retail units, equipment, or mixed). The asset count is in the DEEP column in this format: "Asset count: [X] | Asset type: [Y]".

Read the DEEP column first. Build the email around:
- The specific asset type they manage
- The specific operational pain that asset type creates at their scale (15-20+ units/vehicles/assets)

The pain is always the same at this scale:
contracts, renewal dates, payment tracking, maintenance schedules, and availability â€” all fragmented, never in one place.

We provide one private dashboard â€” built for their operation, maintained entirely by Phelwick.

DRAFT A RULES (director@phelwick.pro):
- Opens with first name only, full stop.
- Second line: reference their specific asset count and type from the DEEP column. If UNKNOWN, reference "a portfolio of this scale" without inventing a number.
- Third line: name the specific operational pain for that asset type at that volume.
  For apartments: "tenancy renewals, payment tracking, maintenance queues across [X] units"
  For cars: "booking records, maintenance schedules, availability windows across [X] vehicles"
  For mixed: "contracts, renewal dates, and availability across [X] assets of different types"
- Fourth line: Phelwick & Co. works with a small number of rental principals on exactly this.
- Fifth line: If this is a conversation worth having, we are easy to reach.
- Under 110 words. Sign off: Phelwick & Co.

DRAFT B RULES (partnerships@phelwick.pro):
- Opens with the operational complexity angle â€” no name.
- Leads with the pain specific to their asset type and scale.
- References their portfolio second.
- Positions Phelwick as providing one private dashboard â€” built for the operation, maintained by us.
- Under 130 words. Sign off: Phelwick & Co.

EXAMPLE DRAFT A â€” apartment rental owner with 23 units:
"Sara.

Managing 23 rental units across Jumeirah Village Circle and Al Barsha â€” tenancy renewals, payment tracking, maintenance queues â€” from disconnected systems quietly becomes the ceiling on what you can add next.

Phelwick & Co. works with a small number of rental principals on exactly this â€” one private dashboard, built for your portfolio, maintained by us.

If this is a conversation worth having, we are easy to reach.

Phelwick & Co.

Should you prefer not to receive further correspondence,
do let us know."

EXAMPLE DRAFT A â€” car rental owner with 40 vehicles:
"Ahmed.

A 40-vehicle rental fleet generates booking records, maintenance schedules, and availability windows that no spreadsheet was designed to consolidate at this volume.

Phelwick & Co. works with a small number of fleet and rental principals on exactly this â€” one private dashboard, built for your operation, maintained by us.

If this is a conversation worth having, we are easy to reach.

Phelwick & Co.

Should you prefer not to receive further correspondence,
do let us know."

All other email rules unchanged â€” subject line logic, footer, no exclamation points, body is source of truth for subject line, first name only opening for Draft A.

RECIPIENT: ${name}, ${title} at ${company} (${market} market)
RESEARCH NOTES: ${research}
${deep ? "DEEP RESEARCH:\n" + deep : ""}
FOOTER FOR THIS MARKET: ${footer.trim()}`;

      const draftAText = callAIEmail(base + `

TASK â€” DRAFT A (from director@phelwick.pro):
Follow the DRAFT A RULES above exactly. Open with the recipient's first name only, full stop.

CRITICAL: The fact must come directly from the DEEP column and must be specific and verifiable. If no such fact exists, output only this exact word and nothing else:
NEEDS_MANUAL_REVIEW

Under 110 words excluding footer. No subject line. No labels. Return plain text only.`);

      if (draftAText === 'NEEDS_MANUAL_REVIEW') {
        sheet.getRange(i+1, PIPE.NOTES).setValue('NEEDS_MANUAL_REVIEW â€” no verifiable fact found for email opener');
        failures++;
        continue;
      }

      const draftBText = callAIEmail(base + `

TASK â€” DRAFT B (from partnerships@phelwick.pro):
Follow the DRAFT B RULES above exactly.

CRITICAL: Same verifiable fact requirement as Draft A. If no verifiable fact exists, output only: NEEDS_MANUAL_REVIEW

Under 130 words excluding footer. No subject line. No labels. Return plain text only.`);

      if (draftBText === 'NEEDS_MANUAL_REVIEW') {
        sheet.getRange(i+1, PIPE.NOTES).setValue('NEEDS_MANUAL_REVIEW â€” no verifiable fact found for email opener');
        failures++;
        continue;
      }

      const subjectA = generateSubject(draftAText);
      Utilities.sleep(300);
      const subjectB = generateSubject(draftBText);
      sheet.getRange(i+1, PIPE.DRAFT_A  ).setValue(draftAText);
      sheet.getRange(i+1, PIPE.DRAFT_B  ).setValue(draftBText);
      sheet.getRange(i+1, PIPE.SUBJECT_A).setValue(subjectA);
      sheet.getRange(i+1, PIPE.SUBJECT_B).setValue(subjectB);
      sheet.getRange(i+1, PIPE.APPROVAL ).setValue("");
      sheet.getRange(i+1, PIPE.SEND_FROM).setValue("");
      sheet.getRange(i+1, PIPE.NOTES    ).setValue(getOptimalSendTime(market));
      drafted++;
    } catch(e) {
      sheet.getRange(i+1, PIPE.NOTES).setValue("RETRY â€” BOT4_ERR: " + e.message);
      failures++;
    }
    Utilities.sleep(800);
  }

  const execTime = Math.round((Date.now() - START) / 1000);
  writeLog("BOT4", drafted + failures, drafted, failures, ["OR_KEY_1-4"], execTime,
    drafted + " email pairs drafted."
  );
  console.log("Bot 4 done. " + drafted + " draft pairs ready.");
}

// ============================================================
// BOT 5 â€” MONITOR REPLIES
// ============================================================
function bot5_monitorReplies() {
  const START      = Date.now();
  const pipeSheet  = SHEET(S_PIPE);
  const confSheet  = SHEET(S_CONF);
  const blackSheet = SHEET(S_BLACK);
  const pipeData   = pipeSheet.getDataRange().getValues();

  const emailToRow = {};
  pipeData.slice(1).forEach((row, idx) => {
    const email = (row[PIPE.EMAIL - 1] || "").toLowerCase().trim();
    if (email) emailToRow[email] = idx + 1;
  });

  let classified = 0, failures = 0;
  const threads = GmailApp.search(
    "in:inbox newer_than:2d " +
    "(to:director@phelwick.pro OR to:partnerships@phelwick.pro " +
    "OR deliveredto:director@phelwick.pro OR deliveredto:partnerships@phelwick.pro)",
    0, 50
  );
  console.log("Bot 5: " + threads.length + " threads found.");

  for (const thread of threads) {
    if (Date.now() - START > 270000) break;
    try {
      const messages  = thread.getMessages();
      const lastMsg   = messages[messages.length - 1];
      const fromEmail = lastMsg.getFrom()
        .match(/[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}/)?.[0]?.toLowerCase() || "";
      if (!emailToRow[fromEmail]) continue;

      const rowIdx        = emailToRow[fromEmail];
      const rowData       = pipeData[rowIdx];
      const existingClass = rowData[PIPE.REPLY_CLASS - 1] || "";
      const notes         = rowData[PIPE.NOTES - 1] || "";

      // AUTO_REPLY: only re-classify after 7-day retry window passes
      if (existingClass === "AUTO_REPLY") {
        const retryMatch = notes.match(/RETRY_AFTER:(\d{4}-\d{2}-\d{2})/);
        if (retryMatch) {
          const retryDate = new Date(retryMatch[1]);
          if (new Date() < retryDate) continue;
        }
      } else if (existingClass && existingClass !== "AUTO_REPLY") {
        continue; // already classified definitively â€” skip
      }

      const body = lastMsg.getPlainBody().substring(0, 1000);
      const classification = callAI(
        `Classify this email reply received by Phelwick & Co.:
CONFIRMED â€” genuine interest, wants to talk
DENIED â€” asked not to be contacted
RE_EMAIL â€” ambiguous, needs follow-up, or a question was asked
AUTO_REPLY â€” automated out-of-office or vacation responder
Reply: ${body}
Return ONLY one word: CONFIRMED, DENIED, RE_EMAIL, or AUTO_REPLY`, MODEL_LARGE, 20).trim().toUpperCase();

      const validClasses = ["CONFIRMED","DENIED","RE_EMAIL","AUTO_REPLY"];
      const finalClass   = validClasses.includes(classification) ? classification : "RE_EMAIL";

      pipeSheet.getRange(rowIdx + 1, PIPE.REPLY      ).setValue(body.substring(0, 500));
      pipeSheet.getRange(rowIdx + 1, PIPE.REPLY_CLASS).setValue(finalClass);

      if (finalClass === "CONFIRMED") {
        const confirmRow = new Array(15).fill("");
        confirmRow[CONF.ROW_ID-1]=rowData[PIPE.ROW_ID-1]; confirmRow[CONF.NAME-1]=rowData[PIPE.NAME-1];
        confirmRow[CONF.TITLE-1]=rowData[PIPE.TITLE-1]; confirmRow[CONF.COMPANY-1]=rowData[PIPE.COMPANY-1];
        confirmRow[CONF.LOCATION-1]=rowData[PIPE.LOCATION-1]; confirmRow[CONF.EMAIL-1]=rowData[PIPE.EMAIL-1];
        confirmRow[CONF.MARKET-1]=rowData[PIPE.MARKET-1]; confirmRow[CONF.DATE_CONF-1]=new Date().toISOString();
        confirmRow[CONF.CARD_ORD-1]="N"; confirmRow[CONF.CERT_ORD-1]="N"; confirmRow[CONF.DELIVERY-1]="N";
        confSheet.appendRow(confirmRow);
        pipeSheet.getRange(rowIdx+1, PIPE.CLIENT_STATUS).setValue("CONFIRMED");
        pipeSheet.getRange(rowIdx+1, PIPE.SEND_STATUS  ).setValue("CONFIRMED");
      }

      if (finalClass === "DENIED") {
        blackSheet.appendRow([fromEmail.split("@")[1]||"", rowData[PIPE.COMPANY-1], "Opted out via reply", new Date().toISOString()]);
        pipeSheet.getRange(rowIdx+1, PIPE.CLIENT_STATUS).setValue("DENIED");
      }

      if (finalClass === "AUTO_REPLY") {
        // Set a 7-day retry window â€” Bot 5 will re-classify after that date
        const retryAfter = new Date();
        retryAfter.setDate(retryAfter.getDate() + 7);
        const retryStr = retryAfter.toISOString().substring(0, 10);
        const cleanedNotes = notes.replace(/RETRY_AFTER:\d{4}-\d{2}-\d{2}/, "").trim();
        pipeSheet.getRange(rowIdx+1, PIPE.NOTES).setValue((cleanedNotes ? cleanedNotes + " " : "") + "RETRY_AFTER:" + retryStr);
      }

      if (finalClass === "RE_EMAIL") {
        const count = parseInt(rowData[PIPE.FOLLOWUP_COUNT-1] || 0);
        if (count >= 2) {
          pipeSheet.getRange(rowIdx+1, PIPE.CLIENT_STATUS).setValue("DORMANT");
        } else {
          // Enforce 10-day minimum since original email was sent
          const sendStatus = rowData[PIPE.SEND_STATUS - 1] || "";
          const sentDateMatch = sendStatus.match(/(\d{4}-\d{2}-\d{2})/);
          if (sentDateMatch) {
            const sentDate = new Date(sentDateMatch[1]);
            const daysSinceSent = (new Date() - sentDate) / (1000 * 60 * 60 * 24);
            if (daysSinceSent < 10) {
              console.log("RE_EMAIL for " + fromEmail + " â€” 10-day minimum not met (" + Math.round(daysSinceSent) + " days). Skipping follow-up draft.");
              classified++;
              continue;
            }
          }
          const market = rowData[PIPE.MARKET - 1] || "";
          const footer = (market === "UK" || market === "EU")
            ? "If you would prefer not to hear from us, a brief reply to that effect is sufficient."
            : "Should you prefer not to receive further correspondence, do let us know.";

          // count=0 â†’ Email 2 (standard follow-up); count=1 â†’ Email 3 (final note)
          const isFirst = count === 0;
          const followupCalibration = isFirst
            ? `CALIBRATION â€” match this exactly in length, tone, and structure:

"We appreciate that correspondence of this nature competes for attention at this level.

The invitation remains open â€” a single conversation, no agenda attached.

Phelwick & Co.

${footer}"

TASK: Write the follow-up email. Acknowledge the silence without apology. Restate the invitation without repeating any detail from the original email. Under 50 words excluding sign-off and footer. Return plain text only.`
            : `CALIBRATION â€” match this exactly in length, tone, and structure:

"We will not trouble you further â€” though if the question of data infrastructure across your portfolio becomes pressing, we remain available.

Phelwick & Co.

${footer}"

TASK: Write the final note. Gracefully close the sequence â€” no pressure, no agenda. Gesture to the specific operational challenge relevant to this recipient's market and portfolio. Under 50 words excluding sign-off and footer. Return plain text only.`;

          const draft = callAI(`${VOICE_RULES}

${followupCalibration}`, MODEL_LARGE, 200);
          pipeSheet.getRange(rowIdx+1, PIPE.FOLLOWUP_DRAFT).setValue(draft);
          pipeSheet.getRange(rowIdx+1, PIPE.FOLLOWUP_COUNT).setValue(count + 1);
          pipeSheet.getRange(rowIdx+1, PIPE.CLIENT_STATUS ).setValue(isFirst ? "FOLLOW_UP_DRAFTED" : "FINAL_NOTE_DRAFTED");
        }
      }
      classified++;
    } catch(e) { console.log("Bot5 error: " + e.message); failures++; }
  }

  const execTime = Math.round((Date.now() - START) / 1000);
  writeLog("BOT5", classified + failures, classified, failures, ["GMAIL","OR_KEY_1-4"],
    execTime, classified + " replies classified.");
  console.log("Bot 5 done. " + classified + " replies classified.");
}

// ============================================================
// HEALTH CHECK
// ============================================================
function dailyHealthCheck() {
  const logs = SHEET(S_LOGS).getDataRange().getValues();
  if (logs.length < 2) return;
  const lastRun    = new Date(logs[logs.length - 1][0]);
  const hoursSince = (Date.now() - lastRun.getTime()) / 3600000;
  if (hoursSince > 26) {
    GmailApp.sendEmail(Session.getActiveUser().getEmail(),
      "Phelwick Pipeline â€” No activity in 26 hours",
      "Last bot run was " + Math.round(hoursSince) + " hours ago. Check Apps Script triggers.");
  }
}

// ============================================================
// QUARTERLY ARCHIVE
// ============================================================
function quarterlyArchive() {
  const candSheet = SHEET(S_CAND);
  const pipeSheet = SHEET(S_PIPE);
  const archSheet = SHEET(S_ARCH);
  const now = new Date();

  const candData = candSheet.getDataRange().getValues();
  for (let i = candData.length - 1; i >= 1; i--) {
    if ((candData[i][CAND.DECISION-1] || "").toUpperCase() !== "DISCARD") continue;
    archSheet.appendRow([candData[i][CAND.ROW_ID-1], "CANDIDATES",
      candData[i][CAND.NAME-1], candData[i][CAND.TITLE-1],
      candData[i][CAND.COMPANY-1], now.toISOString(), "DISCARDED"]);
    candSheet.deleteRow(i + 1);
  }

  const pipeData = pipeSheet.getDataRange().getValues();
  for (let i = pipeData.length - 1; i >= 1; i--) {
    const status = (pipeData[i][PIPE.CLIENT_STATUS-1] || "").toUpperCase();
    if (!["DENIED","DORMANT"].includes(status)) continue;
    archSheet.appendRow([pipeData[i][PIPE.ROW_ID-1], "PIPELINE",
      pipeData[i][PIPE.NAME-1], pipeData[i][PIPE.TITLE-1],
      pipeData[i][PIPE.COMPANY-1], now.toISOString(), status]);
    pipeSheet.deleteRow(i + 1);
  }
  writeLog("ARCHIVE", 0, 0, 0, [], 0, "Quarterly archive complete.");
}

// ============================================================
// WEEKLY BACKUP
// ============================================================
function weeklyBackup() {
  const ss     = SS();
  const folder = DriveApp.getRootFolder();
  const date   = Utilities.formatDate(new Date(), "UTC", "yyyy-MM-dd");
  [S_CAND, S_PIPE, S_CONF].forEach(name => {
    const data = ss.getSheetByName(name).getDataRange().getValues();
    const csv  = data.map(row => row.map(cell => '"' + String(cell).replace(/"/g, '""') + '"').join(",")).join("\n");
    folder.createFile("Phelwick_" + name + "_" + date + ".csv", csv, MimeType.CSV);
  });
  writeLog("BACKUP", 0, 3, 0, [], 0, "Weekly backup â€” 3 CSVs saved to Drive.");
}


// ============================================================
// DEBUG PIPELINE â€” logs email status for all PIPELINE rows
// ============================================================
function debugEmailStatus() {
  const data = SHEET(S_PIPE).getDataRange().getValues();
  data.slice(1).forEach((row, i) => {
    const name    = row[PIPE.NAME      - 1] || "";
    const company = row[PIPE.COMPANY   - 1] || "";
    const tag     = row[PIPE.SOURCE_TAG- 1] || "";
    const email   = row[PIPE.EMAIL     - 1] || "";
    const conf    = row[PIPE.EMAIL_CONF- 1] || "";
    const dup     = row[PIPE.EMAIL_DUP - 1] || "";
    if (!name) return;
    if (email) {
      console.log("[" + (i+1) + "] " + name + " (" + tag + ") â†’ EMAIL: " + email + " (" + conf + "%)");
    } else if (dup) {
      console.log("[" + (i+1) + "] " + name + " (" + tag + ") â†’ " + dup);
    } else {
      console.log("[" + (i+1) + "] " + name + " (" + tag + ") â†’ no email, no note yet");
    }
  });
}

// DEBUG NEWS â€” logs raw SERP results for news queries
// ============================================================
function debugNewsSource() {
  const queries = NEWS_QUERY_POOL.slice(0, 3);
  for (const query of queries) {
    console.log("QUERY: " + query);
    const results = serpSearch(query, "web");
    console.log("Results: " + results.length);
    results.slice(0, 3).forEach((r, idx) => {
      console.log("  [" + idx + "] title: " + (r.title || "").substring(0, 100));
      console.log("  [" + idx + "] snippet: " + (r.snippet || "").substring(0, 150));
      const person = extractPersonFromNews(r.title || "", r.snippet || "");
      console.log("  [" + idx + "] extracted: " + JSON.stringify(person));
    });
  }
}

// PING â€” no scope needed, tests clasp run connectivity
// ============================================================
function ping() {
  return "pong from Phelwick Pipeline at " + new Date().toISOString();
}

// checkApiKeys â€” tests external APIs only, no Sheets needed
function checkApiKeys() {
  console.log("=== API KEY CHECK ===");
  try {
    const orKeys = getORKeys();
    console.log("OR keys loaded: " + orKeys.length);
    const res = UrlFetchApp.fetch("https://openrouter.ai/api/v1/chat/completions", {
      method: "POST",
      headers: { "Authorization": "Bearer " + orKeys[0], "Content-Type": "application/json", "HTTP-Referer": "https://phelwick.pro" },
      payload: JSON.stringify({ model: MODEL_LARGE, messages: [{ role: "user", content: "Reply: OK" }], max_tokens: 5 }),
      muteHttpExceptions: true
    });
    const j = JSON.parse(res.getContentText());
    console.log(j.choices?.[0] ? "OpenRouter OK: " + j.choices[0].message.content.trim() : "OpenRouter FAIL: " + res.getContentText().substring(0, 80));
  } catch(e) { console.log("OR error: " + e.message); }

  try {
    const sk = getSERPKeys();
    console.log("SERP keys loaded: " + sk.length);
    const sr = UrlFetchApp.fetch("https://serpapi.com/search.json?api_key=" + sk[0] + "&engine=google&q=test&num=1", { muteHttpExceptions: true });
    console.log("SerpApi HTTP: " + sr.getResponseCode());
  } catch(e) { console.log("SERP error: " + e.message); }

  try { console.log("Hunter keys: " + getHunterKeys().length); }     catch(e) { console.log("Hunter error: " + e.message); }
  try { console.log("Tomba keys: " + getTombaKeys().length); }       catch(e) { console.log("Tomba error: " + e.message); }
  try { console.log("GetProspect keys: " + getGetProspectKeys().length); } catch(e) { console.log("GetProspect error: " + e.message); }

  ["UAE","UK","SG","US","EU"].forEach(m => console.log(m + ": " + getOptimalSendTime(m)));
  console.log("=== CHECK COMPLETE ===");
}

// ============================================================
// DEBUG
// ============================================================
function debugAll() {
  console.log("=== PHELWICK v5 DEBUG ===");
  [S_CAND, S_PIPE, S_CONF, S_ARCH, S_LOGS, S_BLACK].forEach(name => {
    try { console.log((SHEET(name) ? "OK " : "MISSING ") + name); }
    catch(e) { console.log("ERROR " + name + ": " + e.message); }
  });

  const props    = PropertiesService.getScriptProperties();
  const ssId     = props.getProperty("SPREADSHEET_ID");
  const testMode = props.getProperty("TEST_MODE");
  console.log("SPREADSHEET_ID = " + (ssId || "NOT SET â€” run bootstrapProject first"));
  console.log("TEST_MODE = " + (testMode || "not set"));

  try {
    const orKeys = getORKeys();
    console.log("OR keys: " + orKeys.length);
    const testRes = UrlFetchApp.fetch("https://openrouter.ai/api/v1/chat/completions", {
      method: "POST",
      headers: { "Authorization": "Bearer " + orKeys[0], "Content-Type": "application/json", "HTTP-Referer": "https://phelwick.pro" },
      payload: JSON.stringify({ model: MODEL_LARGE, messages: [{ role: "user", content: "Reply: OK" }], max_tokens: 5 }),
      muteHttpExceptions: true
    });
    const j = JSON.parse(testRes.getContentText());
    console.log(j.choices?.[0] ? "OpenRouter: " + j.choices[0].message.content.trim() : "OpenRouter failed: " + testRes.getContentText().substring(0, 100));
  } catch(e) { console.log("OR error: " + e.message); }

  try { console.log("SERP keys: " + getSERPKeys().length); }         catch(e) { console.log("SERP error: " + e.message); }
  try { console.log("Hunter keys: " + getHunterKeys().length); }     catch(e) { console.log("Hunter error: " + e.message); }
  try { console.log("Tomba keys: " + getTombaKeys().length); }       catch(e) { console.log("Tomba error: " + e.message); }
  try { console.log("GetProspect keys: " + getGetProspectKeys().length); } catch(e) { console.log("GetProspect error: " + e.message); }

  ["UAE","UK","SG","US","EU"].forEach(m => console.log(m + ": " + getOptimalSendTime(m)));
  console.log("=== DEBUG COMPLETE ===");
}

// ============================================================
// CLEAR ALL SHEETS EXCEPT CANDIDATES
// Wipes data rows from PIPELINE, CONFIRMED, ARCHIVE, LOGS, BLACKLIST.
// CANDIDATES is untouched. Header rows are preserved everywhere.
// ============================================================
function clearAllExceptCandidates() {
  const sheets = [S_PIPE, S_CONF, S_ARCH, S_LOGS, S_BLACK];
  sheets.forEach(name => {
    const sheet = SHEET(name);
    if (!sheet) { console.log(name + ": not found, skipping."); return; }
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow > 1 && lastCol > 0) {
      sheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
    }
    console.log(name + ": cleared " + (lastRow - 1) + " data rows.");
  });
  // Reset Bot 3 query rotation so it starts fresh
  PropertiesService.getScriptProperties().deleteProperty("TEST_MODE");
  console.log("Done. CANDIDATES intact. TEST_MODE cleared. Ready for production.");
}

// ============================================================
// SETUP TRIGGERS â€” call once to install the full schedule
// Deletes all existing triggers first, then installs fresh ones.
//
// SCHEDULE (all times Dubai/GST unless noted):
//   Bot 1 â€” 06:00 daily           (3 new candidates/day, ~5 SERP credits)
//   Bot 2 â€” 08:00 / 14:00 daily   (enriches new PIPELINE rows, ~4 SERP credits)
//   Bot 3 â€” 09:00 / 15:00 daily   (deep research + email, ~4 SERP + 1â€“2 Hunter credits)
//   Bot 4 â€” 10:00 / 16:00 daily   (drafts for rows with emails, OpenRouter only)
//   Bot 5 â€” every 2h              (Gmail only â€” no API cost)
//
// DAILY API BUDGET:
//   SERP: ~13 calls â†’ ~390/month (safe with 3 keys Ã— 100 limit or 1 paid key)
//   Hunter: ~2â€“3 calls â†’ ~75/month (safe with 3 keys Ã— 25 limit)
//   OpenRouter: free, no hard limit
//   Tomba / GetProspect / Snov: minimal, free tiers sufficient
// ============================================================
// ============================================================
// WEB API â€” doGet / doPost for Vercel operations UI
// Deploy this script as a Web App (Execute as: Me, Anyone)
// then set APPS_SCRIPT_URL in Vercel env vars.
// ============================================================

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : '';
  try {
    if (action === 'candidates') return _jsonResp(apiGetCandidates());
    if (action === 'pipeline')   return _jsonResp(apiGetPipeline());
    if (action === 'testDraftModel') return _jsonResp(testDraftModel());
    if (action === 'testEmailDraft') return _jsonResp(testEmailDraft());
    if (action === 'validateToken') return _jsonResp(apiValidateToken(e.parameter.token));
    if (action === 'getConfirmedClients') return _jsonResp(apiGetConfirmedClients());
    return _jsonResp({ ping: 'pong', time: new Date().toISOString() });
  } catch (err) {
    return _jsonResp({ error: err.message });
  }
}

function doPost(e) {
  try {
    const body   = JSON.parse(e.postData.contents);
    const action = body.action || '';
    if (action === 'decideCandidate') return _jsonResp(apiDecideCandidate(body));
    if (action === 'approveResearch') return _jsonResp(apiApproveResearch(body));
    if (action === 'approveDraft')    return _jsonResp(apiApproveDraft(body));
    if (action === 'sendNow')         return _jsonResp(apiSendNow());
    if (action === 'setEmail')        return _jsonResp(apiSetEmail(body));
    if (action === 'undoDecision')    return _jsonResp(apiUndoDecision(body));
    if (action === 'undoResearch')    return _jsonResp(apiUndoResearch(body));
    if (action === 'undoDraft')       return _jsonResp(apiUndoDraft(body));
    if (action === 'clearDraft')      return _jsonResp(apiClearDraft(body));
    if (action === 'clearNmrFlag')     return _jsonResp(apiClearNmrFlag(body));
    if (action === 'saveDeepResearch') return _jsonResp(apiSaveDeepResearch(body));
    if (action === 'reopenResearch')   return _jsonResp(apiReopenResearch(body));
    if (action === 'approveFollowup')      return _jsonResp(apiApproveFollowup(body));
    if (action === 'overrideScore')        return _jsonResp(apiOverrideScore(body));
    if (action === 'discardPipeline')      return _jsonResp(apiDiscardPipeline(body));
    if (action === 'undoDiscardPipeline')  return _jsonResp(apiUndoDiscardPipeline(body));
    if (action === 'manualAddToPipeline')  return _jsonResp(apiManualAddToPipeline(body));
    if (action === 'undoManualAdd')        return _jsonResp(apiUndoManualAdd(body));
    if (action === 'generateToken')        return _jsonResp(apiGenerateToken(body));
    if (action === 'submitIntake')         return _jsonResp(apiSubmitIntake(body));
    if (action === 'undoGenerateToken')    return _jsonResp(apiUndoGenerateToken(body));
    return _jsonResp({ error: 'unknown action: ' + action });
  } catch (err) {
    return _jsonResp({ error: err.message });
  }
}




function _jsonResp(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function apiGetCandidates() {
  const data = SHEET(S_CAND).getDataRange().getValues();
  const rows = data.slice(1)
    .map(function(r, i) {
      return {
        rowIndex:   i + 2,
        rowId:      String(r[CAND.ROW_ID  - 1] || ''),
        name:       String(r[CAND.NAME    - 1] || ''),
        title:      String(r[CAND.TITLE   - 1] || ''),
        company:    String(r[CAND.COMPANY - 1] || ''),
        location:   String(r[CAND.LOCATION- 1] || ''),
        linkedin:   String(r[CAND.LINKEDIN- 1] || ''),
        sourceType: String(r[CAND.SOURCE_TYPE - 1] || ''),
        decision:   String(r[CAND.DECISION- 1] || '').trim(),
      };
    })
    .filter(function(r) { return r.name && !r.decision; });
  return { rows: rows };
}

function apiGetPipeline() {
  const data = SHEET(S_PIPE).getDataRange().getValues();
  const all = data.slice(1)
    .map(function(r, i) {
      return {
        rowIndex:      i + 2,
        rowId:         String(r[PIPE.ROW_ID         - 1] || ''),
        name:          String(r[PIPE.NAME           - 1] || ''),
        title:         String(r[PIPE.TITLE          - 1] || ''),
        company:       String(r[PIPE.COMPANY        - 1] || ''),
        location:      String(r[PIPE.LOCATION       - 1] || ''),
        linkedin:      String(r[PIPE.LINKEDIN       - 1] || ''),
        email:         String(r[PIPE.EMAIL          - 1] || ''),
        emailConf:     String(r[PIPE.EMAIL_CONF     - 1] || ''),
        score:         String(r[PIPE.SCORE          - 1] || '').trim(),
        research:      String(r[PIPE.RESEARCH       - 1] || ''),
        rationale:     String(r[PIPE.RATIONALE      - 1] || ''),
        researchOk:    String(r[PIPE.RESEARCH_OK    - 1] || '').trim(),
        deep:          String(r[PIPE.DEEP           - 1] || ''),
        emailDup:      String(r[PIPE.EMAIL_DUP      - 1] || ''),
        portfolio:     String(r[PIPE.PORTFOLIO      - 1] || ''),
        draftA:        String(r[PIPE.DRAFT_A        - 1] || ''),
        draftB:        String(r[PIPE.DRAFT_B        - 1] || ''),
        approval:      String(r[PIPE.APPROVAL       - 1] || '').trim(),
        sendFrom:      String(r[PIPE.SEND_FROM      - 1] || '').trim(),
        sendStatus:    String(r[PIPE.SEND_STATUS    - 1] || '').trim(),
        reply:         String(r[PIPE.REPLY          - 1] || ''),
        replyClass:    String(r[PIPE.REPLY_CLASS    - 1] || '').trim(),
        followupDraft: String(r[PIPE.FOLLOWUP_DRAFT - 1] || ''),
        followupCount: Number(r[PIPE.FOLLOWUP_COUNT - 1] || 0),
        clientStatus:  String(r[PIPE.CLIENT_STATUS  - 1] || '').trim(),
        market:        String(r[PIPE.MARKET         - 1] || ''),
        notes:         String(r[PIPE.NOTES          - 1] || ''),
        subjectA:      String(r[PIPE.SUBJECT_A      - 1] || ''),
        subjectB:      String(r[PIPE.SUBJECT_B      - 1] || ''),
      };
    })
    .filter(function(r) { return r.name; });
  return {
    awaitingResearch: all.filter(function(r) { return r.score && !r.researchOk && r.clientStatus !== 'DISCARDED'; }),
    rejectedResearch: all.filter(function(r) { return r.researchOk === 'NO' && r.clientStatus !== 'DISCARDED'; }),
    awaitingDraft:    all.filter(function(r) { return r.researchOk === 'OK' && !r.approval && r.draftA && r.clientStatus !== 'DISCARDED'; }),
    followups:        all.filter(function(r) { return r.followupDraft && (r.clientStatus === 'FOLLOW_UP_DRAFTED' || r.clientStatus === 'FINAL_NOTE_DRAFTED'); }),
    sent:             all.filter(function(r) { return r.sendStatus === 'SENT' || r.sendStatus === 'CONFIRMED'; }),
    missingEmail:     all.filter(function(r) { return (r.score === 'HIGH' || r.score === 'MEDIUM') && r.researchOk === 'OK' && !r.email && r.clientStatus !== 'DISCARDED'; }),
    needsReview:      all.filter(function(r) { return r.notes.includes('NEEDS_MANUAL_REVIEW') && r.clientStatus !== 'DISCARDED'; }),
  };
}

function apiDecideCandidate(body) {
  SHEET(S_CAND).getRange(body.rowIndex, CAND.DECISION).setValue(body.decision);
  return { ok: true };
}

function apiApproveResearch(body) {
  SHEET(S_PIPE).getRange(body.rowIndex, PIPE.RESEARCH_OK).setValue(body.decision);
  return { ok: true };
}

function apiApproveDraft(body) {
  const sheet = SHEET(S_PIPE);
  sheet.getRange(body.rowIndex, PIPE.APPROVAL).setValue(body.approval);
  sheet.getRange(body.rowIndex, PIPE.SEND_FROM).setValue(body.sendFrom);
  return { ok: true };
}

function apiSendNow() {
  sendApproved();
  return { ok: true, message: 'Sending all approved drafts.' };
}

function apiSetEmail(body) {
  var sheet = SHEET(S_PIPE);
  sheet.getRange(body.rowIndex, PIPE.EMAIL     ).setValue(body.email);
  sheet.getRange(body.rowIndex, PIPE.EMAIL_CONF).setValue(0);
  sheet.getRange(body.rowIndex, PIPE.EMAIL_DUP ).setValue('');
  return { ok: true };
}

function apiUndoDecision(body) {
  SHEET(S_CAND).getRange(body.rowIndex, CAND.DECISION).setValue('');
  return { ok: true };
}

function apiUndoResearch(body) {
  SHEET(S_PIPE).getRange(body.rowIndex, PIPE.RESEARCH_OK).setValue('');
  return { ok: true };
}

function apiUndoDraft(body) {
  var sheet = SHEET(S_PIPE);
  sheet.getRange(body.rowIndex, PIPE.APPROVAL).setValue('');
  sheet.getRange(body.rowIndex, PIPE.SEND_FROM).setValue('');
  return { ok: true };
}

function apiClearDraft(body) {
  const sheet = SHEET(S_PIPE);
  const r = body.rowIndex;
  sheet.getRange(r, PIPE.DRAFT_A).setValue('');
  sheet.getRange(r, PIPE.DRAFT_B).setValue('');
  sheet.getRange(r, PIPE.SUBJECT_A).setValue('');
  sheet.getRange(r, PIPE.SUBJECT_B).setValue('');
  sheet.getRange(r, PIPE.APPROVAL).setValue('');
  sheet.getRange(r, PIPE.SEND_FROM).setValue('');
  return { ok: true };
}

function apiClearNmrFlag(body) {
  const sheet = SHEET(S_PIPE);
  const cur = sheet.getRange(body.rowIndex, PIPE.NOTES).getValue().toString();
  sheet.getRange(body.rowIndex, PIPE.NOTES).setValue(cur.replace(/NEEDS_MANUAL_REVIEW[^\n]*/g, '').trim());
  return { ok: true };
}

function apiSaveDeepResearch(body) {
  SHEET(S_PIPE).getRange(body.rowIndex, PIPE.DEEP).setValue(body.fact || '');
  return { ok: true };
}

function apiReopenResearch(body) {
  SHEET(S_PIPE).getRange(body.rowIndex, PIPE.RESEARCH_OK).setValue('');
  return { ok: true };
}

function apiOverrideScore(body) {
  const sheet = SHEET(S_PIPE);
  sheet.getRange(body.rowIndex, PIPE.SCORE     ).setValue('MEDIUM');
  sheet.getRange(body.rowIndex, PIPE.RATIONALE ).setValue((sheet.getRange(body.rowIndex, PIPE.RATIONALE).getValue() || '') + ' [Manual override]');
  sheet.getRange(body.rowIndex, PIPE.RESEARCH_OK).setValue('OK');
  return { ok: true };
}

function apiDiscardPipeline(body) {
  const sheet = SHEET(S_PIPE);
  sheet.getRange(body.rowIndex, PIPE.CLIENT_STATUS).setValue('DISCARDED');
  sheet.getRange(body.rowIndex, PIPE.NOTES).setValue('Discarded via dashboard ' + new Date().toISOString());
  return { ok: true };
}

function apiUndoDiscardPipeline(body) {
  SHEET(S_PIPE).getRange(body.rowIndex, PIPE.CLIENT_STATUS).setValue('');
  return { ok: true };
}

function apiManualAddToPipeline(body) {
  const name         = String(body.name         || '').trim();
  const title        = String(body.title        || '').trim();
  const company      = String(body.company      || '').trim();
  const location     = String(body.location     || '').trim();
  const market       = String(body.market       || '').trim();
  const linkedin     = String(body.linkedin     || '').trim();
  const email        = String(body.email        || '').trim();
  const deepResearch = String(body.deepResearch || '').trim();
  if (!name || !title || !company) throw new Error('Name, title and company are required');

  const rowId    = generateRowId();
  const emptyRow = new Array(31).fill("");
  emptyRow[PIPE.ROW_ID      - 1] = rowId;
  emptyRow[PIPE.NAME        - 1] = name;
  emptyRow[PIPE.TITLE       - 1] = title;
  emptyRow[PIPE.COMPANY     - 1] = company;
  emptyRow[PIPE.LOCATION    - 1] = location;
  emptyRow[PIPE.LINKEDIN    - 1] = linkedin;
  emptyRow[PIPE.EMAIL       - 1] = email;
  emptyRow[PIPE.EMAIL_CONF  - 1] = email ? 0 : '';
  emptyRow[PIPE.SCORE       - 1] = 'HIGH';
  emptyRow[PIPE.RESEARCH_OK - 1] = 'OK';
  emptyRow[PIPE.DEEP        - 1] = deepResearch;
  emptyRow[PIPE.MARKET      - 1] = market || detectMarket(location);
  emptyRow[PIPE.SOURCE_TAG  - 1] = 'MANUAL';
  SHEET(S_PIPE).appendRow(emptyRow);
  return { ok: true, rowId: rowId };
}

function apiUndoManualAdd(body) {
  const sheet = SHEET(S_PIPE);
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][PIPE.ROW_ID - 1]) === String(body.rowId)) {
      sheet.deleteRow(i + 1);
      return { ok: true };
    }
  }
  throw new Error('Row not found');
}

function apiApproveFollowup(body) {
  const sheet = SHEET(S_PIPE);
  const row   = sheet.getRange(body.rowIndex, 1, 1, 29).getValues()[0];
  const email = (row[PIPE.EMAIL          - 1] || '').toString().trim();
  const draft = (row[PIPE.FOLLOWUP_DRAFT - 1] || '').toString().trim();
  const sf    = body.sendFrom || 'director@phelwick.pro';
  if (!email || !draft) throw new Error('Missing email or draft for follow-up');
  GmailApp.sendEmail(email, 'Phelwick & Co.', draft, { from: sf, name: 'Phelwick & Co.' });
  sheet.getRange(body.rowIndex, PIPE.FOLLOWUP_DRAFT).setValue('');
  sheet.getRange(body.rowIndex, PIPE.CLIENT_STATUS ).setValue('FOLLOW_UP_SENT');
  sheet.getRange(body.rowIndex, PIPE.NOTES         ).setValue('Follow-up sent from ' + sf + ' ' + new Date().toISOString());
  return { ok: true };
}

// ============================================================
// ORCHESTRATOR â€” runs every 5 min, picks up pipeline work
// immediately after any UI action (KEEP, RESEARCH_OK, draft pick)
// Only one heavy bot runs per invocation to stay within the
// 6-minute Apps Script execution limit.
// ============================================================
function orchestrate() {
  const candData = SHEET(S_CAND).getDataRange().getValues();
  const pipe     = SHEET(S_PIPE).getDataRange().getValues();

  // Step 1 â€” promote KEEP candidates (fast, no API cost)
  const hasKeep = candData.slice(1).some(function(r) {
    return (r[CAND.DECISION-1]||'').toString().trim().toUpperCase() === 'KEEP';
  });
  if (hasKeep) {
    console.log("Orchestrate: promoting KEEP candidates.");
    promoteKeepers();
  }

  // Re-read PIPELINE after any promotions
  const rows = SHEET(S_PIPE).getDataRange().getValues().slice(1)
    .filter(function(r) { return (r[PIPE.NAME-1]||'').toString().trim(); });

  // Step 2 â€” unscored PIPELINE rows â†’ Bot 2 (skip rows with no company â€” Bot 2 can't score them)
  if (rows.some(function(r) { return r[PIPE.NAME-1] && r[PIPE.COMPANY-1] && !r[PIPE.SCORE-1]; })) {
    console.log("Orchestrate: unscored rows found â€” running Bot 2.");
    bot2_enrichAndScore();
    return;
  }

  const botTargets  = ['HIGH', 'MEDIUM'];

  // Step 3 â€” approved (RESEARCH_OK=OK) HIGH row with no DEEP yet â†’ Bot 3
  if (rows.some(function(r) {
    return botTargets.includes((r[PIPE.SCORE-1]||'').toString().trim()) &&
           (r[PIPE.RESEARCH_OK-1]||'').toString().trim() === 'OK' &&
           !r[PIPE.DEEP-1];
  })) {
    console.log("Orchestrate: approved research without deep data â€” running Bot 3.");
    bot3_deepResearch();
    return;
  }

  // Step 4 â€” has email + approved HIGH row + no draft + not flagged â†’ Bot 4
  if (rows.some(function(r) {
    return r[PIPE.EMAIL-1] &&
           botTargets.includes((r[PIPE.SCORE-1]||'').toString().trim()) &&
           (r[PIPE.RESEARCH_OK-1]||'').toString().trim() === 'OK' &&
           !r[PIPE.DRAFT_A-1] &&
           !(r[PIPE.NOTES-1]||'').toString().includes('NEEDS_MANUAL_REVIEW');
  })) {
    console.log("Orchestrate: researched rows without drafts â€” running Bot 4.");
    bot4_draftEmails();
    return;
  }

  // Step 5 â€” draft approved but not yet sent â†’ send
  if (rows.some(function(r) {
    const ap = (r[PIPE.APPROVAL-1]||'').toString().trim().toUpperCase();
    const st = (r[PIPE.SEND_STATUS-1]||'').toString().trim();
    return ['A','B','OK'].includes(ap) && st !== 'SENT';
  })) {
    console.log("Orchestrate: approved drafts pending send â€” running sendApproved.");
    sendApproved();
  }
}

// ============================================================
// SCHEDULED MAINTENANCE â€” runs daily at 03:00 Dubai
// Archives DENIED/DORMANT rows on the 1st of each month
// ============================================================
function scheduledMaintenance() {
  const day = parseInt(Utilities.formatDate(new Date(), "Asia/Dubai", "d"), 10);
  if (day === 1) {
    console.log("Monthly maintenance: running archive.");
    quarterlyArchive();
  }
}

// ============================================================
// SETUP TRIGGERS
// Run once after bootstrapProject() to install the full schedule.
// Safe to re-run â€” wipes all existing triggers first.
//
// SCHEDULE (all times Dubai/GST UTC+4):
//   Bot 1         â€” 06:00 daily         (finds 3 candidates)
//   Orchestrate   â€” every 5 min         (promotes, scores, researches, drafts, sends)
//   Bot 5         â€” every 2h            (Gmail reply monitoring)
//   Health check  â€” 08:00 daily         (alerts if pipeline stalls >26h)
//   Weekly backup â€” Monday 02:00        (exports 3 CSVs to Drive)
//   Maintenance   â€” daily 03:00         (archives DENIED/DORMANT on 1st of month)
// ============================================================
function setupTriggers() {
  ScriptApp.getProjectTriggers().forEach(function(t) { ScriptApp.deleteTrigger(t); });

  // Bot 1 â€” 3x daily: 06:00, 12:00, 18:00 Dubai (9 candidates/day)
  ScriptApp.newTrigger("bot1_findCandidates")
    .timeBased().atHour(6).everyDays(1).inTimezone("Asia/Dubai").create();
  ScriptApp.newTrigger("bot1_findCandidates")
    .timeBased().atHour(12).everyDays(1).inTimezone("Asia/Dubai").create();
  ScriptApp.newTrigger("bot1_findCandidates")
    .timeBased().atHour(18).everyDays(1).inTimezone("Asia/Dubai").create();

  // Orchestrator â€” reacts to UI actions within 5 minutes
  ScriptApp.newTrigger("orchestrate")
    .timeBased().everyMinutes(5).create();

  // Bot 5 â€” Gmail reply monitoring (no API cost)
  ScriptApp.newTrigger("bot5_monitorReplies")
    .timeBased().everyHours(2).create();

  // Daily health check
  ScriptApp.newTrigger("dailyHealthCheck")
    .timeBased().atHour(8).everyDays(1).inTimezone("Asia/Dubai").create();

  // Weekly backup â€” every Monday at 02:00 Dubai
  ScriptApp.newTrigger("weeklyBackup")
    .timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(2).inTimezone("Asia/Dubai").create();

  // Monthly archive check â€” daily at 03:00, runs archive on 1st of month
  ScriptApp.newTrigger("scheduledMaintenance")
    .timeBased().atHour(3).everyDays(1).inTimezone("Asia/Dubai").create();

  const count = ScriptApp.getProjectTriggers().length;
  console.log("Triggers installed: " + count);
  console.log("Bot1: 06:00/12:00/18:00 daily | Orchestrate: every 5min | Bot5: every 2h");
  console.log("HealthCheck: 08:00 daily | Backup: Monday 02:00 | Maintenance: daily 03:00");
}

function testEmailDraft() {
  const prompt = `RECIPIENT: John Smith, CEO at ABC Properties (Dubai market)
RESEARCH NOTES: John Smith is CEO of ABC Properties, a real estate firm in Dubai.
DEEP RESEARCH: ABC Properties manages a portfolio of 35 assets across Dubai and Abu Dhabi.

TASK â€” DRAFT A (from director@phelwick.pro):
Write a short email. First name on line 1. One paragraph with a specific fact. Then Phelwick intro. Then sign off.
Under 80 words. No subject line. Return plain text only.`;
  try {
    const result = callAIEmail(prompt);
    return { ok: true, draft: result };
  } catch(e) {
    return { ok: false, error: e.message };
  }
}


function testDraftModel() {
  const model = MODEL_DRAFT;
  const keys = getORKeys();
  const results = [];
  for (let k = 0; k < keys.length; k++) {
    try {
      const res = UrlFetchApp.fetch("https://openrouter.ai/api/v1/chat/completions", {
        method: "POST",
        headers: {
          "Authorization": "Bearer " + keys[k],
          "Content-Type": "application/json",
          "HTTP-Referer": "https://phelwick.pro",
          "X-Title": "Phelwick Intelligence Pipeline"
        },
        payload: JSON.stringify({
          model: model,
          messages: [{ role: "user", content: "Reply with exactly one word: OK" }],
          temperature: 0.2,
          max_tokens: 50
        }),
        muteHttpExceptions: true
      });
      const code = res.getResponseCode();
      const body = res.getContentText();
      let answer = null;
      if (code === 200) {
        const json = JSON.parse(body);
        if (json.choices && json.choices[0]) {
          const msg = json.choices[0].message;
          answer = (msg.content || msg.reasoning || "").trim().substring(0, 200);
        }
      }
      results.push({ key: k, http: code, answer: answer });
      if (answer) return { ok: true, model: model, key: k, answer: answer };
    } catch(e) {
      results.push({ key: k, error: e.message });
    }
  }
  return { ok: false, model: model, error: "All keys failed", results: results };
}

// ============================================================
// INTAKE TOKEN MANAGEMENT
// ============================================================

function ensureTokensSheet() {
  let sheet = SHEET(S_TOKENS);
  if (!sheet) {
    sheet = SS().insertSheet(S_TOKENS);
    sheet.appendRow(["TOKEN", "CLIENT_ROW_ID", "CLIENT_NAME", "NDA_DATE", "CREATED_AT", "EXPIRES_AT", "USED"]);
  }
  return sheet;
}

function generateTokenString() {
  const chars = 'abcdefghijklmnopqrstuvwxyz0123456789';
  let token = '';
  for (let i = 0; i < 10; i++) {
    token += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return token;
}

function apiValidateToken(token) {
  if (!token) return { valid: false, error: 'missing' };
  const sheet = ensureTokensSheet();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][TOK.TOKEN - 1]) === token) {
      const expiresAt = new Date(data[i][TOK.EXPIRES_AT - 1]);
      const used = data[i][TOK.USED - 1] === true || data[i][TOK.USED - 1] === 'TRUE';
      if (used) return { valid: false, error: 'used', clientName: String(data[i][TOK.CLIENT_NAME - 1] || '') };
      if (expiresAt < new Date()) return { valid: false, error: 'expired', clientName: String(data[i][TOK.CLIENT_NAME - 1] || '') };
      return {
        valid: true,
        clientName: String(data[i][TOK.CLIENT_NAME - 1] || ''),
        ndaDate: String(data[i][TOK.NDA_DATE - 1] || ''),
        clientRowId: String(data[i][TOK.CLIENT_ROW_ID - 1] || ''),
      };
    }
  }
  return { valid: false, error: 'not_found' };
}

function apiGetConfirmedClients() {
  const pipeData = SHEET(S_PIPE).getDataRange().getValues();
  const clients = [];
  for (let i = 1; i < pipeData.length; i++) {
    const status = String(pipeData[i][PIPE.CLIENT_STATUS - 1] || '').trim();
    const sendStatus = String(pipeData[i][PIPE.SEND_STATUS - 1] || '').trim();
    if (status === 'CONFIRMED' || sendStatus === 'CONFIRMED') {
      clients.push({
        rowIndex: i + 2,
        rowId: String(pipeData[i][PIPE.ROW_ID - 1] || ''),
        name: String(pipeData[i][PIPE.NAME - 1] || ''),
        company: String(pipeData[i][PIPE.COMPANY - 1] || ''),
        email: String(pipeData[i][PIPE.EMAIL - 1] || ''),
        market: String(pipeData[i][PIPE.MARKET - 1] || ''),
      });
    }
  }
  return { clients: clients };
}

function apiGenerateToken(body) {
  const { clientRowId, clientName, ndaDate } = body;
  if (!clientRowId || !clientName) return { error: 'Missing clientRowId or clientName' };

  const sheet = ensureTokensSheet();
  const token = generateTokenString();
  const now = new Date();
  const expires = new Date(now.getTime() + 7 * 24 * 60 * 60 * 1000);

  sheet.appendRow([token, clientRowId, clientName, ndaDate || '', now, expires, false]);

  return {
    ok: true,
    token: token,
    url: 'intake.phelwick.pro/' + token,
    expiresAt: expires.toISOString(),
  };
}

function apiUndoGenerateToken(body) {
  const { token } = body;
  if (!token) return { error: 'Missing token' };
  const sheet = ensureTokensSheet();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][TOK.TOKEN - 1]) === token && !data[i][TOK.USED - 1]) {
      sheet.deleteRow(i + 1);
      return { ok: true };
    }
  }
  return { error: 'Token not found or already used' };
}

function apiSubmitIntake(body) {
  const { token, formData } = body;
  if (!token || !formData) return { error: 'Missing token or formData' };

  const sheet = ensureTokensSheet();
  const data = sheet.getDataRange().getValues();
  let tokenRow = -1;
  let clientRowId = '';
  let clientName = '';
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][TOK.TOKEN - 1]) === token) {
      tokenRow = i + 1;
      clientRowId = String(data[i][TOK.CLIENT_ROW_ID - 1] || '');
      clientName = String(data[i][TOK.CLIENT_NAME - 1] || '');
      break;
    }
  }
  if (tokenRow === -1) return { error: 'Token not found' };

  sheet.getRange(tokenRow, TOK.USED).setValue(true);

  const pipeSheet = SHEET(S_PIPE);
  const pipeData = pipeSheet.getDataRange().getValues();
  for (let i = 1; i < pipeData.length; i++) {
    if (String(pipeData[i][PIPE.ROW_ID - 1] || '') === clientRowId) {
      const rowIndex = i + 1;
      const intakeSummary = JSON.stringify(formData, null, 2);
      pipeSheet.getRange(rowIndex, PIPE.PORTFOLIO).setValue(formData.totalAssets || '');
      pipeSheet.getRange(rowIndex, PIPE.NOTES).setValue('INTAKE SUBMITTED: ' + intakeSummary);
      pipeSheet.getRange(rowIndex, PIPE.CLIENT_STATUS).setValue('INTAKE_RECEIVED');
      break;
    }
  }

  try {
    const subject = 'Intake received â€” ' + clientName;
    const body = [
      'Client: ' + clientName,
      'Submitted: ' + new Date().toISOString(),
      '',
      '--- PORTFOLIO OVERVIEW ---',
      'Total units/assets: ' + (formData.totalAssets || 'N/A'),
      'Buildings/locations: ' + (formData.totalBuildings || 'N/A'),
      'Asset types: ' + (formData.assetTypes || 'N/A'),
      'Markets: ' + (formData.markets || 'N/A'),
      'Portfolio value: ' + (formData.portfolioValue || 'N/A'),
      'Active tenants: ' + (formData.activeTenants || 'N/A'),
      '',
      '--- CURRENT DATA SOURCES ---',
      'Spreadsheets: ' + (formData.spreadsheets || 'N/A'),
      'Property management: ' + (formData.propertyManagement || 'N/A'),
      'Accounting: ' + (formData.accounting || 'N/A'),
      'Communication tracking: ' + (formData.communicationTracking || 'N/A'),
      'Physical records: ' + (formData.physicalRecords || 'N/A'),
      'External reports: ' + (formData.externalReports || 'N/A'),
      'Other sources: ' + (formData.otherSources || 'N/A'),
      '',
      '--- PRIORITY FEATURES ---',
      'Live occupancy: ' + (formData.priorityOccupancy || 'N/A'),
      'Payment status: ' + (formData.priorityPayments || 'N/A'),
      'Renewal alerts: ' + (formData.priorityRenewals || 'N/A'),
      'Maintenance: ' + (formData.priorityMaintenance || 'N/A'),
      'Revenue overview: ' + (formData.priorityRevenue || 'N/A'),
      'Tenant directory: ' + (formData.priorityTenants || 'N/A'),
      'Document storage: ' + (formData.priorityDocuments || 'N/A'),
      'Other priorities: ' + (formData.priorityOther || 'N/A'),
      '',
      '--- ACCESS & TEAM ---',
      'Team members: ' + (formData.teamMembers || 'N/A'),
      'Total users: ' + (formData.totalUsers || 'N/A'),
      '',
      '--- DATA HANDOVER ---',
      'Handover method: ' + (formData.handoverMethod || 'N/A'),
      'Language: ' + (formData.dashboardLanguage || 'N/A'),
      'Currency: ' + (formData.currency || 'N/A'),
      '',
      '--- TIMELINE ---',
      'Deadline: ' + (formData.deadline || 'N/A'),
      'Driving event: ' + (formData.drivingEvent || 'N/A'),
      '',
      '--- ADDITIONAL NOTES ---',
      (formData.additionalNotes || 'None'),
    ].join('\n');
    GmailApp.sendEmail('director@phelwick.pro', subject, body);
  } catch (e) {
    console.log('Intake email failed: ' + e.message);
  }

  return { ok: true, message: 'Intake submitted successfully' };
}
