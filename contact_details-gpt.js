function demo_ShowQuestionsArray() {
  const arr = buildAIQuestionsArray();

  // Build HTML list
  let html = "<ul>";
  arr.forEach((q, i) => {
    const displayText = q ? q : "(blank)";
    html += `<li><b>Col ${i + 1}:</b> ${displayText}</li>`;
  });
  html += "</ul>";

  // Show dialog
  const ui = HtmlService.createHtmlOutput(html)
    .setWidth(600)
    .setHeight(400);
  SpreadsheetApp.getUi().showModalDialog(ui, "AI Questions Preview");
}



const OpenAIChat = (() => {
  const OPENAI_API_KEY = PropertiesService.getScriptProperties().getProperty("OPENAI_API_KEY");
  const endpoint = 'https://api.openai.com/v1/chat/completions';
  const model = 'gpt-4o-mini'; // you can switch to 'gpt-4o-mini' to save cost

  // (kept for compatibility; not used by the batched flow)
  const chatHistories = {};

  function initializeChat(threadId, systemText, systemInstruction) {
    chatHistories[threadId] = [
      { role: 'system', content: `${systemInstruction}\n\n${systemText}` }
    ];
  }

  function addUserMessage(threadId, userText) {
    if (!chatHistories[threadId]) {
      throw new Error(`Chat not initialized for thread: ${threadId}`);
    }
    chatHistories[threadId].push({ role: 'user', content: userText });
    const response = callOpenAI(chatHistories[threadId]);
    chatHistories[threadId].push({ role: 'assistant', content: response });
    return response;
  }

  function clearChat(threadId) {
    if (chatHistories[threadId]) {
      const systemMessage = chatHistories[threadId].find(m => m.role === 'system');
      chatHistories[threadId] = [systemMessage];
    }
  }


function callOpenAI(messages) {
  const payload = { model: 'gpt-4o-mini', messages, temperature: 0.0 };

  const options = {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: `Bearer ${OPENAI_API_KEY}` },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const resp = UrlFetchApp.fetch(endpoint, options);
  const status = resp.getResponseCode();
  const text = resp.getContentText();
  const hdrs = resp.getAllHeaders();

  // === Debug exactly what limit you hit ===
  Logger.log('HTTP %s', status);
  Logger.log('error body: %s', text);
  Logger.log('x-ratelimit-limit-requests: %s', hdrs['x-ratelimit-limit-requests']);
  Logger.log('x-ratelimit-remaining-requests: %s', hdrs['x-ratelimit-remaining-requests']);
  Logger.log('x-ratelimit-reset-requests: %s', hdrs['x-ratelimit-reset-requests']);
  Logger.log('x-ratelimit-limit-tokens: %s', hdrs['x-ratelimit-limit-tokens']);
  Logger.log('x-ratelimit-remaining-tokens: %s', hdrs['x-ratelimit-remaining-tokens']);
  Logger.log('x-ratelimit-reset-tokens: %s', hdrs['x-ratelimit-reset-tokens']);
  Logger.log('retry-after: %s', hdrs['retry-after']);

  // Distinguish the two big cases
  try {
    const j = JSON.parse(text);
    const errType = j?.error?.type || '';
    const msg = j?.error?.message || '';
    if (status === 429 && errType.includes('rate_limit')) {
      // Hit RPM or TPM; check which “remaining” header is 0.
      return `[rate_limit] ${msg}`;
    }
    if (status === 429 && errType.includes('insufficient_quota')) {
      // Budget / credit cap hit (soft/hard monthly limit or no balance).
      return `[insufficient_quota] ${msg}`;
    }
  } catch (_) {}

  if (status < 200 || status >= 300) return `[error ${status}] ${text}`;

  const json = JSON.parse(text);
  return json.choices?.[0]?.message?.content ?? '[No response]';
}


  /**
   * One-call-per-row: send PDL JSON once and ask many questions.
   * Returns a map like: { "2": "answer or ''", "5": "" }
   * Only valid outputs: raw string or empty string "".
   */
  function answerManyWithJSON(chunk, items) {
    const systemInstruction = `
You are analyzing JSON from People Data Labs.
Rules:
- For each question, return ONLY the raw value from the JSON.
- If the answer cannot be found, return an empty string "".
- Output must be a strict JSON object whose keys are the provided colIndex values (as strings) and values are strings.
- Do not include explanations or extra keys. Example: {"4":"", "5":"some value"}
`;

    const userPayload = JSON.stringify({
      pdl_json: chunk,
      questions: items // [{ colIndex: number, question: string }, ...]
    });

    const payload = {
      model: model, // or 'gpt-4o-mini'
      temperature: 0,
      response_format: { type: 'json_object' },
      messages: [
        { role: 'system', content: systemInstruction },
        { role: 'user', content: userPayload }
      ]
    };

    const options = {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: `Bearer ${OPENAI_API_KEY}` },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };

    const resp = UrlFetchApp.fetch(endpoint, options);
    const status = resp.getResponseCode();
    const text = resp.getContentText();

    if (status < 200 || status >= 300) {
      Logger.log(`OpenAI error ${status}: ${text}`);
      return {};
    }

    const json = JSON.parse(text);
    const content = json?.choices?.[0]?.message?.content || "{}";

    try {
      return JSON.parse(content); // {"2":"ans","5":""}
    } catch (e) {
      Logger.log(`Parse error: ${e} content: ${content}`);
      return {};
    }
  }

  return {
    initializeChat,
    addUserMessage,
    clearChat,
    answerManyWithJSON // <— new export
  };
})();

function processSelectedRows() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const range = sheet.getActiveRange();
  const questions = GetQuestionsArray(); // same for all rows
  const startRow = range.getRow();
  const numRows = range.getNumRows();

  // Find column index for "pdl-data"
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const pdlColIndex = headers.findIndex(h => h && h.toString().trim().toLowerCase() === "pdl-data");

  if (pdlColIndex === -1) {
    SpreadsheetApp.getUi().alert('Column "pdl-data" not found.');
    throw new Error('Column "pdl-data" not found.');
  }

  for (let i = 0; i < numRows; i++) {
    const rowIndex = startRow + i;
    if (sheet.isRowHiddenByFilter(rowIndex) || sheet.isRowHiddenByUser(rowIndex)) {
      continue;
    }

    // Get the chunk from the "pdl-data" column (adjust for 1-based index)    
    const chunk = sheet.getRange(rowIndex, pdlColIndex + 1).getValue();

    // Skip if not valid pdl-data JSON
    if (!chunk || !chunk.toString().startsWith('{"status":200')) {
      Logger.log(`Skipping row ${rowIndex}: no valid pdl-data`);
      continue;
    }
 

    Utilities.sleep(3000);
    processRow(rowIndex, chunk, questions);
  }
}

/**
 * BATCED version: sends the chunk once, asks all needed questions,
 * writes answers to blank cells, and marks existing cells magenta.
 */
function processRow(rowIndex, chunk, questions) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastCol = sheet.getLastColumn();
  const currentRow = sheet.getRange(rowIndex, 1, 1, lastCol).getValues()[0];

  // Build items only for columns that:
  // 1) have a question, and
  // 2) are currently blank (to save tokens)
  const items = [];
  for (let col = 0; col < questions.length; col++) {
    const q = questions[col];
    if (!q) continue;

    const existing = (currentRow[col] || "").toString().trim();
    if (existing === "") {
      items.push({ colIndex: col + 1, question: q });
    } else {
      // mark already-filled cells as magenta (per your rule)
      sheet.getRange(rowIndex, col + 1).setFontColor("magenta");
    }
  }

  if (items.length === 0) return;

  // One API call: send chunk once and ask all questions
  const resultMap = OpenAIChat.answerManyWithJSON(chunk, items);

  // Write answers back (only if target cell is still blank and answer is non-empty)
  for (const key in resultMap) {
    const colIndex = Number(key);
    const answer = (resultMap[key] || "").toString().trim();
    const cell = sheet.getRange(rowIndex, colIndex);
    const existing = (cell.getValue() || "").toString().trim();

    if (!existing && answer) {
      cell.setValue(answer);
      cell.setFontColor("magenta"); // highlight newly filled
    }
  }
}


function GetQuestionsArray() {
  const SOCIALS = [
    'linkedin',
    'website',
    'instagram',
    'facebook',
    'x',
    'tiktok',
    'othersocial',
    'pinterest',
    'threads',
    'linktree'
  ];

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  const questions = headers.map(header => {
    if (!header) return "";

    const cleanHeader = header.toString().trim().toLowerCase();

    // If header ends with a question mark, use it directly
    if (cleanHeader.endsWith("?")) {
      return header.toString().trim();
    }

    // If header is one of the socials, return a standard phrasing
    if (SOCIALS.includes(cleanHeader)) {
      let contextualName = `${cleanHeader === "x" ? "x/twitter" : cleanHeader}`;
      if (cleanHeader === "website") contextualName = "website url";
      return `Please find the social media url for this person's most recent ${contextualName}`;
    }

    // Otherwise, leave blank
    return "";
  });

  return questions;
}

// (Optional) alias to your earlier name to keep your demo working
function buildAIQuestionsArray() {
  return GetQuestionsArray();
}
