/**
 * ============================================================================
 * SHEET-STATE-AI ENGINE (Google Apps Script JSON API)
 * ============================================================================
 * Структура Google Таблицы:
 * 1. Лист "_keys"      : Колонка A — разрешенные Gemini API ключи.
 * 2. Лист "_templates" : Колонка A — имя шаблона, Колонка B — текст с {{var}}.
 * 3. Листы курсов      : Любые имена (кроме "_"). Ячейка = узел графа.
 * ============================================================================
 */
/**
 * ============================================================================
 * SHEET-STATE-AI ENGINE (Google Apps Script JSON API)
 * ============================================================================
 */

const CONFIG = {
  KEYS_SHEET: '_keys',
  TEMPLATES_SHEET: '_templates',
  MODEL: 'gemini-3.5-flash-lite',
  TEMPERATURE: 0.4,
  WINDOW_SIZE: 8
};

function doGet() {
  return jsonResponse({
    status: 'ok',
    service: 'Sheet State AI API',
    spreadsheet: SpreadsheetApp.getActiveSpreadsheet().getName()
  });
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Пустой запрос.');
    }

    const req = JSON.parse(e.postData.contents);
    const { action, apiKey } = req;

    verifyApiKey(apiKey);

    if (action === 'getStepData') {
      return jsonResponse(getStepData(req.address || ''));
    }

    if (action === 'askGemini') {
      const reply = askGemini(apiKey, req.systemPrompt, req.history, req.userMessage);
      return jsonResponse({ reply });
    }

    throw new Error(`Неизвестное действие: ${action}`);
  } catch (err) {
    return jsonResponse({ error: err.message });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Проверка ключа: пропускает любого пользователя с валидным ключом,
 * если в колонке A листа "_keys" присутствует символ "*".
 */
function verifyApiKey(apiKey) {
  if (!apiKey || !apiKey.trim()) throw new Error('API-ключ не указан.');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.KEYS_SHEET);
  if (!sheet) throw new Error(`Системный лист "${CONFIG.KEYS_SHEET}" не найден.`);

  const values = sheet.getDataRange().getValues();
  const cleanKey = apiKey.trim();

  for (let i = 0; i < values.length; i++) {
    const cellVal = values[i][0] ? values[i][0].toString().trim() : '';
    if (cellVal === '*' || cellVal === cleanKey) {
      return true;
    }
  }
  throw new Error('Доступ запрещен: ключ не найден в белом списке.');
}

function getAvailableSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheets()
    .map(s => s.getName())
    .filter(name => !name.startsWith('_'));
}

function getTemplatesMap() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.TEMPLATES_SHEET);
  const map = {};
  if (!sheet) return map;

  const data = sheet.getDataRange().getValues();
  for (let i = 0; i < data.length; i++) {
    if (data[i][0]) {
      map[data[i][0].toString().trim()] = data[i][1] ? data[i][1].toString() : '';
    }
  }
  return map;
}

/**
 * Парсер ячейки: поддерживает шаблоны @name и универсальные переходы GOTO: Адрес (условие)
 */
function parseCellNode(rawText, templatesMap) {
  const sections = rawText.split(/\n-{3,}\n/);
  const bodyRaw = (sections[0] || '').trim();
  const routingRaw = (sections[1] || '').trim();

  const lines = bodyRaw.split('\n');
  let templateName = null;
  const params = {};
  let freeTextLines = [];

  if (lines[0] && lines[0].trim().startsWith('@')) {
    templateName = lines[0].trim().substring(1).trim();
    for (let i = 1; i < lines.length; i++) {
      const colonIdx = lines[i].indexOf(':');
      if (colonIdx !== -1) {
        const k = lines[i].substring(0, colonIdx).trim();
        const v = lines[i].substring(colonIdx + 1).trim();
        params[k] = v;
      }
    }
  } else {
    freeTextLines = lines;
  }

  let compiledPrompt = '';
  if (templateName && templatesMap[templateName]) {
    compiledPrompt = templatesMap[templateName];
    for (const key in params) {
      compiledPrompt = compiledPrompt.replace(new RegExp(`{{\\s*${key}\\s*}}`, 'g'), params[key]);
    }
  } else {
    compiledPrompt = freeTextLines.join('\n');
  }

  const transitions = [];
  if (routingRaw) {
    const routeLines = routingRaw.split('\n');
    for (const line of routeLines) {
      const match = line.match(/^GOTO\s*:\s*([^\s(]+)(?:\s*\(([^)]+)\))?/i);
      if (match) {
        transitions.push({
          target: match[1].trim(),
          condition: match[2] ? match[2].trim() : ''
        });
      }
    }
  }

  return { templateName, params, compiledPrompt, transitions };
}

function getStepData(nodeAddress) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const appTitle = ss.getName();
  const sheets = getAvailableSheets();
  if (sheets.length === 0) throw new Error('В таблице нет ни одного рабочего листа.');

  const rootSheet = sheets[0];
  let sheetName = rootSheet;
  let cellRef = 'A1';

  if (nodeAddress) {
    if (nodeAddress.includes('!')) {
      const parts = nodeAddress.split('!');
      sheetName = parts[0].trim();
      cellRef = parts[1].trim();
    } else {
      cellRef = nodeAddress.trim();
    }
  }

  if (sheetName.startsWith('_')) {
    throw new Error(`Доступ к системному листу "${sheetName}" заблокирован.`);
  }

  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error(`Лист "${sheetName}" не найден.`);

  let rawCell = '';
  try {
    rawCell = sheet.getRange(cellRef).getValue().toString().trim();
  } catch (e) {
    throw new Error(`Неверный адрес ячейки "${cellRef}" на листе "${sheetName}". Проверьте правило GOTO.`);
  }
  if (!rawCell) {
    return { finished: true, appTitle, rootSheet, address: `${sheetName}!${cellRef}` };
  }

  const templatesMap = getTemplatesMap();
  const parsed = parseCellNode(rawCell, templatesMap);

  let routingRules = '\n\n[СИСТЕМНЫЕ ПРАВИЛА ДВИЖКА]:\n';
  routingRules += '- Отвечай кратко, по делу и в роли. Всегда пиши законченные предложения. Для выделения используй **жирный текст**.\n';
  routingRules += '- Если нужно показать картинку или видео по прямой ссылке, вставь с новой строки [IMG:https://...] или [VIDEO:https://...].\n';
  routingRules += '- HTML-виджеты (внутри блока ```html ... ```) генерируй ТОЛЬКО если в инструкции ячейки явно сказано добавить кнопки, выбор или виджет. Делай HTML максимально компактным (без фиксированной высоты и больших отступов). Внутри HTML доступна функция window.sendUserMessage("текст").\n';

  if (parsed.transitions.length > 0) {
    routingRules += '- Правила переходов по графу:\n';
    routingRules += '  * Сначала проведи взаимодействие с пользователем; НЕ добавляй тег [GOTO:...] в первом сообщении шага.\n';
    routingRules += '  * Когда условие перехода выполнено: ВСЕГДА сначала полностью закончи предложение и поставь точку или восклицательный знак, и только на новой строке в самом конце ответа напиши [GOTO:...]. Никогда не обрывай фразу перед тегом перехода.\n';
    parsed.transitions.forEach(tr => {
      const condText = tr.condition ? ` (Условие: ${tr.condition})` : '';
      routingRules += `  * Условие -> [GOTO:${tr.target}]${condText}\n`;
    });
  }
  routingRules += `- МЕХАНИКА ПЕРЕХОДА [GOTO:...]: Если выполнено условие из блока GOTO, ты ОБЯЗАН в конце ответа вывести тег строго в формате [GOTO:Адрес] (например, [GOTO:Ep1_Arrival!A1] или [GOTO:A2]). Без этого тега плеер не сможет открыть следующую ячейку! Никогда не начинай сюжет следующего шага самостоятельно до вывода тега.`;
  routingRules += `- КРИТИЧЕСКОЕ ПРАВИЛО ПЕРЕХОДА: Если в этом ответе ты ставишь тег [GOTO:...], это финальная реплика текущей сцены. В таком сообщении КАТЕГОРИЧЕСКИ ЗАПРЕЩЕНО задавать вопросы пользователю и вставлять HTML-виджеты/кнопки. Напиши только короткое повествовательное завершение сцены (1–2 предложения) и сразу поставь тег [GOTO:...].`;
  routingRules += `- Доступные разделы (листы) для перехода по прямой просьбе пользователя: ${sheets.join(', ')}. Для перехода в начало раздела используй [GOTO:ИмяЛиста!A1].`;

  return {
    finished: false,
    appTitle,
    rootSheet,
    address: `${sheetName}!${cellRef}`,
    sheet: sheetName,
    cell: cellRef,
    templateName: parsed.templateName,
    params: parsed.params,
    systemPrompt: parsed.compiledPrompt + routingRules
  };
}

function askGemini(apiKey, systemPrompt, history, userMessage) {
  const slicedHistory = (history || []).slice(-CONFIG.WINDOW_SIZE);
  const contents = slicedHistory.map(m => ({
    role: m.role,
    parts: [{ text: m.text }]
  }));

  if (userMessage) {
    contents.push({ role: 'user', parts: [{ text: userMessage }] });
  }

  const url = `https://generativelanguage.googleapis.com/v1beta/models/${CONFIG.MODEL}:generateContent?key=${encodeURIComponent(apiKey.trim())}`;
  const payload = {
    system_instruction: { parts: [{ text: systemPrompt }] },
    contents: contents,
    generationConfig: {
      temperature: CONFIG.TEMPERATURE,
      maxOutputTokens: 4096,
    }
  };

  let lastError = null;
  for (let attempt = 1; attempt <= 3; attempt++) {
    const response = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const json = JSON.parse(response.getContentText());
    if (!json.error && json.candidates && json.candidates[0] && json.candidates[0].content) {
      return json.candidates[0].content.parts[0].text;
    }

    lastError = json.error ? json.error.message : 'Пустой ответ от модели';
    if (attempt < 3 && /high demand|overloaded|503|429/i.test(lastError)) {
      Utilities.sleep(1500);
      continue;
    }
    break;
  }

  throw new Error(`Gemini API: ${lastError}`);
}
