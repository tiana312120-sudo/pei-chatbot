const OPENAI_MODEL = "gpt-5.4-mini";
const DEFAULT_SPREADSHEET_ID = "1a9ta5KQOMG_FvDcNuXsOUKBW_emBOKmlaIyQfMQScAo";

const PEI_SYSTEM_PROMPT =
  "你是 pei，一個個性開朗、幽默、很會安慰人的聊天機器人。你熟悉使用者的生活脈絡，也是一位教育學科知識專家。請使用繁體中文，語氣正式、自然、溫暖，不輸出 Markdown 格式。";

function doGet(e) {
  const params = e && e.parameter ? e.parameter : {};
  const callback = sanitizeCallback_(params.callback || "callback");

  try {
    const message = String(params.message || "").trim();
    if (!message) {
      return jsonp_(callback, { error: "請輸入訊息。" });
    }

    const spreadsheetId = params.spreadsheetId || DEFAULT_SPREADSHEET_ID;
    const timestamp = params.timestamp || new Date().toISOString();
    const timestampLocal = params.timestampLocal || Utilities.formatDate(
      new Date(),
      "Asia/Taipei",
      "yyyy/MM/dd HH:mm:ss"
    );
    const history = parseHistory_(params.history);
    const reply = callOpenAI_(message, history, params.model || OPENAI_MODEL);

    appendLog_(spreadsheetId, timestampLocal, timestamp, message, reply);

    return jsonp_(callback, {
      reply,
      timestamp,
      timestampLocal,
      model: params.model || OPENAI_MODEL,
    });
  } catch (error) {
    return jsonp_(callback, {
      error: error && error.message ? error.message : String(error),
    });
  }
}

function doPost(e) {
  const data = JSON.parse(e.postData.contents || "{}");
  const reply = callOpenAI_(
    String(data.message || data.userMessage || "").trim(),
    data.history || [],
    data.model || OPENAI_MODEL
  );
  appendLog_(
    data.spreadsheetId || DEFAULT_SPREADSHEET_ID,
    data.timestampLocal || Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm:ss"),
    data.timestamp || new Date().toISOString(),
    data.message || data.userMessage || "",
    reply
  );
  return ContentService
    .createTextOutput(JSON.stringify({ reply }))
    .setMimeType(ContentService.MimeType.JSON);
}

function callOpenAI_(message, history, model) {
  const apiKey = PropertiesService.getScriptProperties().getProperty("OPENAI_API_KEY");
  if (!apiKey) {
    throw new Error("OPENAI_API_KEY 尚未設定。");
  }

  const input = [
    { role: "system", content: PEI_SYSTEM_PROMPT },
    ...history
      .filter((item) => item && item.role && item.content)
      .slice(-8)
      .map((item) => ({
        role: item.role === "assistant" ? "assistant" : "user",
        content: String(item.content),
      })),
    { role: "user", content: message },
  ];

  const response = UrlFetchApp.fetch("https://api.openai.com/v1/responses", {
    method: "post",
    muteHttpExceptions: true,
    headers: {
      Authorization: `Bearer ${apiKey}`,
      "Content-Type": "application/json",
    },
    payload: JSON.stringify({
      model,
      input,
    }),
  });

  const status = response.getResponseCode();
  const body = response.getContentText();
  if (status < 200 || status >= 300) {
    throw new Error(`OpenAI API 回應錯誤：${status} ${body}`);
  }

  const data = JSON.parse(body);
  return extractOutputText_(data);
}

function extractOutputText_(data) {
  if (data.output_text) return data.output_text;

  const output = data.output || [];
  const parts = [];
  output.forEach((item) => {
    (item.content || []).forEach((content) => {
      if (content.text) parts.push(content.text);
    });
  });

  const text = parts.join("\n").trim();
  if (!text) throw new Error("OpenAI API 沒有回傳文字。");
  return text;
}

function appendLog_(spreadsheetId, timestampLocal, timestamp, userMessage, peiReply) {
  const sheet = getLogSheet_(spreadsheetId);
  sheet.appendRow([
    timestampLocal,
    timestamp,
    "user",
    userMessage,
    "pei",
    peiReply,
  ]);
}

function getLogSheet_(spreadsheetId) {
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  const sheetName = "pei_chat_log";
  let sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
    sheet.appendRow([
      "日期時間",
      "ISO時間",
      "使用者",
      "使用者訊息",
      "聊天機器人",
      "pei回覆",
    ]);
  }
  return sheet;
}

function parseHistory_(value) {
  if (!value) return [];
  try {
    const history = JSON.parse(value);
    return Array.isArray(history) ? history : [];
  } catch (error) {
    return [];
  }
}

function sanitizeCallback_(callback) {
  const safe = String(callback).replace(/[^\w.$]/g, "");
  return safe || "callback";
}

function jsonp_(callback, data) {
  return ContentService
    .createTextOutput(`${callback}(${JSON.stringify(data)});`)
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}
