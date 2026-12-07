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
const CONFIG = {
  KEYS_SHEET: '_keys',
  TEMPLATES_SHEET: '_templates',
  MODELS: [
    'gemini-3.5-flash-lite',
    'gemini-3.8-flash',
  ],
  TEMPERATURE: 0.4,
  WINDOW_SIZE: 40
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
      const line = lines[i].trim();
      if (/^\[IMG:/i.test(line)) {
        const m = line.match(/^\[IMG:(https?:\/\/[^\]]+)\]/i);
        if (m) params.image = m[1].trim();
        continue;
      }
      const colonIdx = line.indexOf(':');
      if (colonIdx !== -1) {
        const k = line.substring(0, colonIdx).trim();
        const v = line.substring(colonIdx + 1).trim();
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

  // Автоматически выносим [IMG:...] и [VIDEO:...] в карточку шага, чтобы модель не теряла ссылки
  const imgMatch = compiledPrompt.match(/\[IMG:(https?:\/\/[^\]]+)\]/i);
  if (imgMatch) {
    params.image = imgMatch[1].trim();
    compiledPrompt = compiledPrompt.replace(imgMatch[0], '').trim();
  }

  const vidMatch = compiledPrompt.match(/\[VIDEO:(https?:\/\/[^\]]+)\]/i);
  if (vidMatch) {
    params.video = vidMatch[1].trim();
    compiledPrompt = compiledPrompt.replace(vidMatch[0], '').trim();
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

  // Белый список разрешенных переходов из этой ячейки
  const allowedTargets = parsed.transitions.map(tr =>
    tr.target.includes('!') ? tr.target : `${sheetName}!${tr.target}`
  );
  sheets.forEach(s => allowedTargets.push(`${s}!A1`));

  let routingRules = '\n\n[СИСТЕМНЫЕ ПРАВИЛА ДВИЖКА]:\n';
  routingRules += '- Отвечай кратко, по делу и в роли. Всегда пиши законченные предложения. Для выделения используй **жирный текст**.\n';
  routingRules += '- HTML-виджеты (внутри блока ```html ... ```) генерируй ТОЛЬКО если в инструкции ячейки явно сказано добавить кнопки или виджет. Внутри HTML доступна функция window.sendUserMessage("текст").\n';

  if (parsed.transitions.length > 0) {
    routingRules += '- Правила переходов по графу:\n';
    routingRules += '  * В первом сообщении шага НИКОГДА не ставь тег [GOTO:...].\n';
    routingRules += '  * Когда условие перехода выполнено: напиши короткое завершение (1–2 предложения, БЕЗ вопросов и БЕЗ HTML-виджетов) и в самом конце на новой строке выведи тег перехода.\n';
    parsed.transitions.forEach(tr => {
      const condText = tr.condition ? ` (Условие: ${tr.condition})` : '';
      routingRules += `  * Для перехода выведи ТОЧНО этот тег без изменений: [GOTO:${tr.target}]${condText}\n`;
    });
  } else {
    routingRules += `- Разделы курса для перехода по прямой просьбе пользователя: ${sheets.join(', ')} (формат [GOTO:ИмяЛиста!A1]).`;
  }

  routingRules += `- Разделы курса для перехода по прямой просьбе пользователя: ${sheets.join(', ')} (формат [GOTO:ИмяЛиста!A1]).`;

  return {
    finished: false,
    appTitle,
    rootSheet,
    address: `${sheetName}!${cellRef}`,
    sheet: sheetName,
    cell: cellRef,
    templateName: parsed.templateName,
    params: parsed.params,
    allowedTargets: allowedTargets,
    systemPrompt: parsed.compiledPrompt + routingRules
  };
}

function askGemini(apiKey, systemPrompt, history, userMessage) {
  const slicedHistory = (history || []).slice(-CONFIG.WINDOW_SIZE);
  const rawContents = slicedHistory.map(m => ({
    role: m.role === 'model' ? 'model' : 'user',
    parts: [{ text: String(m.text || '') }]
  }));

  if (userMessage) {
    rawContents.push({ role: 'user', parts: [{ text: String(userMessage) }] });
  }

  // Гарантируем, что массив начинается с user, заканчивается на user и роли строго чередуются
  const contents = [];
  for (const item of rawContents) {
    if (!item.parts[0].text.trim()) continue;
    if (contents.length === 0 && item.role === 'model') continue;
    if (contents.length > 0 && contents[contents.length - 1].role === item.role) {
      contents[contents.length - 1].parts[0].text += '\n' + item.parts[0].text;
    } else {
      contents.push(item);
    }
  }

  if (contents.length === 0 || contents[contents.length - 1].role !== 'user') {
    contents.push({ role: 'user', parts: [{ text: 'Начни этот шаг.' }] });
  }

  const payload = {
    system_instruction: { parts: [{ text: systemPrompt }] },
    contents: contents,
    generationConfig: {
      temperature: CONFIG.TEMPERATURE,
      maxOutputTokens: 4096
    }
  };

  const delays = [1500, 3000, 4500];
  let lastError = null;

  for (let round = 0; round < 3; round++) {
    for (let m = 0; m < CONFIG.MODELS.length; m++) {
      const modelName = CONFIG.MODELS[m];
      const url = `https://generativelanguage.googleapis.com/v1beta/models/${modelName}:generateContent?key=${encodeURIComponent(apiKey.trim())}`;

      const response = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });

      const json = JSON.parse(response.getContentText());
      if (!json.error && json.candidates && json.candidates[0] && json.candidates[0].content) {
        return json.candidates[0].content.parts.map(p => p.text || '').join('');
      }

      lastError = `[${modelName}] ` + (json.error ? json.error.message : 'Пустой ответ от модели');

      // Если ошибка не связана с перегрузкой/лимитом — не ждём, пробуем следующую модель
      if (!/high demand|overloaded|unavailable|503|429/i.test(lastError)) {
        continue;
      }
    }

    if (round < 2) {
      Utilities.sleep(delays[round]);
    }
  }

  throw new Error(`Gemini API: ${lastError}`);
  }

  throw new Error(`Gemini API: ${lastError}`);
}
