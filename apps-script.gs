// 語音客服測試 v2：存結果 ＋ 統一語音（Gemini TTS，存到 Drive 快取）＋ AI 追問（Gemini）
// 需要在「專案設定 → 指令碼屬性」新增 GEMINI_API_KEY，可再加 GEMINI_API_KEY_2、GEMINI_API_KEY_3 當備用
// （一組額度用完或出錯，會自動換下一組；key 只放在這裡，不要貼到網頁或聊天裡）
// 可選屬性：TEXT_MODEL（預設 gemini-3.5-flash-lite）、TTS_MODEL（預設 gemini-3.8-flash-lite-tts）、VOICE（預設 Kore）

var PROPS = PropertiesService.getScriptProperties();
function prop_(k, d) { return PROPS.getProperty(k) || d; }
function keys_() {
  return ['GEMINI_API_KEY', 'GEMINI_API_KEY_2', 'GEMINI_API_KEY_3', 'GEMINI_API_KEY_4', 'GEMINI_API_KEY_5']
    .map(function (k) { return (PROPS.getProperty(k) || '').trim(); }).filter(String);
}
// 依序用每一組 key 呼叫；遇到額度用完（429）、權限（403）或伺服器錯誤（5xx）就換下一組
function gemini_(model, body) {
  var ks = keys_();
  if (!ks.length) throw new Error('GEMINI_API_KEY not set');
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent';
  var last = null;
  for (var i = 0; i < ks.length; i++) {
    last = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': ks[i] },
                                    payload: JSON.stringify(body), muteHttpExceptions: true });
    var code = last.getResponseCode();
    if (code === 200) return last;
    console.log(model + ' key#' + (i + 1) + ' ' + code + ' ' + last.getContentText().slice(0, 200));
    if (!(code === 429 || code === 403 || code >= 500)) return last;
  }
  return last;
}

function doPost(e) {
  var p = e.parameter || {};
  var action = p.action || 'save';
  try {
    if (action === 'save') return saveResult_(p.data);
    if (action === 'tts') return json_(tts_(p.text, p.lang));
    if (action === 'chat') return json_(chat_(JSON.parse(p.payload)));
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}
function doGet() { return json_({ ok: true, service: 'voice-agent-study' }); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- 存結果 ---------- */
function saveResult_(raw) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var d = JSON.parse(raw);
    var now = new Date();
    var ver = d.ver || (d.calls && d.calls.length > 6 ? 'v1-9calls' : '');
    var rk = d.rank || {};
    // 依「第一列的欄位名稱」寫入，不依欄位位置：表頭被移動、刪掉或少了某欄，資料也不會錯位。缺的欄位自動加在最右邊
    appendByHeader_(ss, '原始資料', [{
      '收到時間': now, 'pid': d.pid, 'lang': d.lang, 'moodle': d.moodle, 'start': d.start, 'end': d.end, 'restarts': d.restarts,
      'q1': d.q1, 'q2': d.q2, 'json': raw, 'q3 建議': d.q3 || '', '版本': ver,
      '排名-只請再說一次': rk.repeat || '', '排名-唸出聽到的字': rk.heard || '', '排名-說出接下來要做的事': rk.understood || '', '排名理由': d.rankWhy || '', '偏好的確認方式與理由': d.pref || ''
    }]);
    appendByHeader_(ss, '逐通資料', (d.calls || []).map(function (c) {
      return {
        '收到時間': now, 'pid': d.pid, 'rot': d.rot, 'rot2': d.rot2 == null ? '' : d.rot2, 'lang': d.lang, 'input': d.input, 'moodle': d.moodle,
        '第幾通': c.i, 'task': c.task, '錯誤類型': c.type, 'AI回應條件': c.cond,
        '第一句': c.first, '出錯後回應': c.reject, '有否認錯誤': c.rejected, '所有說的話': (c.said || []).join(' | '), '修正次數': c.repairs,
        '是否解決': c.resolved, '轉真人': c.gaveUp, '中途掛斷': c.early, '重聽次數': c.replays, '沒收到聲音次數': c.nospeech, '通話毫秒': c.ms,
        '判斷': c.judge, '信任': c.trust, '能力': c.comp, '費力SMEQ': c.effort,
        '追問內容': (c.follow || []).map(function (f) { return 'Q: ' + f[0] + ' / A: ' + f[1]; }).join(' || '),
        '版本': ver, '寬鬆通過': c.soft ? 'Y' : '', '提醒看任務卡（第一句）': c.reprompt || '',
        '否認時已說出正確答案': c.r1ok == null ? '' : c.r1ok, '修正後說對': c.fixed == null ? '' : c.fixed
      };
    }));
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 語音：先找 Drive 快取，沒有才呼叫 Gemini TTS ---------- */
function folder_() {
  var id = PROPS.getProperty('AUDIO_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder('voice-agent-study 語音快取');
  PROPS.setProperty('AUDIO_FOLDER_ID', f.getId());
  return f;
}
function clipName_(text) {
  var key = prop_('VOICE', 'Kore') + '|' + prop_('TTS_MODEL', 'gemini-3.8-flash-lite-tts') + '|' + text;
  var dig = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, key, Utilities.Charset.UTF_8);
  return dig.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('') + '.wav';
}
function tts_(text, lang) {
  text = String(text || '').trim();
  if (!text) return { ok: false, error: 'empty' };
  var name = clipName_(text);
  var f = folder_();
  var it = f.getFilesByName(name);
  if (it.hasNext()) return { ok: true, cached: true, audio: Utilities.base64Encode(it.next().getBlob().getBytes()) };
  var b64 = callTts_(text, lang);
  if (!b64) return { ok: false, error: 'tts failed' };
  var bytes = Utilities.base64Decode(b64);
  if (!(bytes[0] === 82 && bytes[1] === 73 && bytes[2] === 70 && bytes[3] === 70)) bytes = wav_(bytes, 24000);
  f.createFile(Utilities.newBlob(bytes, 'audio/wav', name));
  return { ok: true, cached: false, audio: Utilities.base64Encode(bytes) };
}
function callTts_(text, lang) {
  var model = prop_('TTS_MODEL', 'gemini-3.8-flash-lite-tts');
  var voice = prop_('VOICE', 'Kore');
  var style = lang === 'en' ? 'friendly, natural phone customer-service agent, moderate pace' : '親切自然的台灣電話客服人員，語速適中，用台灣華語';
  var bodies = [
    { contents: [{ role: 'user', parts: [{ text: text, speech_metadata: { style: style } }] }],
      generationConfig: { responseModalities: ['AUDIO'], speechConfig: { voiceConfig: { voice: voice } } } },
    { contents: [{ role: 'user', parts: [{ text: text }] }],
      generationConfig: { responseModalities: ['AUDIO'], speechConfig: { voiceConfig: { prebuiltVoiceConfig: { voiceName: voice } } } } }
  ];
  for (var i = 0; i < bodies.length; i++) {
    var res = gemini_(model, bodies[i]);
    if (res.getResponseCode() === 200) {
      var j = JSON.parse(res.getContentText());
      var part = j.candidates && j.candidates[0] && j.candidates[0].content && j.candidates[0].content.parts && j.candidates[0].content.parts[0];
      if (part && part.inlineData && part.inlineData.data) return part.inlineData.data;
    }
    console.log('TTS ' + res.getResponseCode() + ' ' + res.getContentText().slice(0, 300));
    if (res.getResponseCode() === 429) return null;
  }
  return null;
}
function wav_(pcm, rate) {
  var n = pcm.length, h = [];
  function s(str) { for (var i = 0; i < str.length; i++) h.push(str.charCodeAt(i)); }
  function u32(v) { h.push(v & 255, (v >> 8) & 255, (v >> 16) & 255, (v >> 24) & 255); }
  function u16(v) { h.push(v & 255, (v >> 8) & 255); }
  s('RIFF'); u32(36 + n); s('WAVE'); s('fmt '); u32(16); u16(1); u16(1); u32(rate); u32(rate * 2); u16(2); u16(16); s('data'); u32(n);
  return h.map(function (b) { return b > 127 ? b - 256 : b; }).concat(pcm);
}

/* ---------- AI 追問：只在問題處理完、客服問「還有其他問題嗎」之後才會呼叫 ---------- */
function chat_(p) {
  if (!keys_().length) return { ok: false, error: 'GEMINI_API_KEY not set' };
  var zh = p.lang !== 'en';
  var sys = zh ?
    '你是線上教學平台（類似 Moodle）的電話語音客服，正在和一位老師通話。\n' +
    '這通電話的問題：' + p.card + '\n客服已經給的解決方式：' + p.answer + '\n' +
    '規則：\n1. 只回答和這個教學平台的操作、以及這通電話問題有關的追問。\n' +
    '2. 用口語回答，1 到 2 句，不超過 50 個字；不要條列、不要用網址、符號或表情。\n' +
    '3. 如果問題和平台無關（例如聊天、天氣、其他公司產品、個人資料、成績爭議），或你不確定，就說：「不好意思，這部分我無法協助，建議您洽詢學校的教學平台管理員。」\n' +
    '4. 不要提到你是 AI、模型、腳本或實驗，也不要說你剛剛聽錯或理解錯。\n' +
    '5. 不要編造電話號碼、網址、人名或價格。\n6. 最後一定加上「還有其他問題嗎？」。\n用繁體中文（台灣用語）回答。'
    :
    'You are a phone voice agent for an online learning platform (similar to Moodle), talking with a teacher.\n' +
    'The issue on this call: ' + p.card + '\nThe solution the agent already gave: ' + p.answer + '\n' +
    'Rules:\n1. Only answer follow-up questions about using this learning platform and this call\'s issue.\n' +
    '2. Speak naturally in 1-2 short sentences, under 35 words. No lists, links, symbols or emoji.\n' +
    '3. If the question is unrelated to the platform (small talk, weather, other companies\' products, personal data, grade disputes) or you are unsure, say: "Sorry, I can\'t help with that. Please contact your school\'s learning platform administrator."\n' +
    '4. Never mention being an AI, a model, a script or an experiment, and never say you misheard or misunderstood earlier.\n' +
    '5. Do not invent phone numbers, links, names or prices.\n6. Always end with "Anything else I can help with?"';
  var contents = (p.history || []).map(function (h) { return { role: h[0] === 'U' ? 'user' : 'model', parts: [{ text: String(h[1]) }] }; });
  while (contents.length && contents[0].role !== 'user') contents.shift();
  if (!contents.length || contents[contents.length - 1].role !== 'user') contents.push({ role: 'user', parts: [{ text: String(p.question) }] });
  var res = gemini_(prop_('TEXT_MODEL', 'gemini-3.5-flash-lite'),
    { systemInstruction: { parts: [{ text: sys }] }, contents: contents, generationConfig: { temperature: 0.3, maxOutputTokens: 800 } });
  if (res.getResponseCode() !== 200) { console.log('CHAT ' + res.getResponseCode() + ' ' + res.getContentText().slice(0, 300)); return { ok: false, error: 'chat ' + res.getResponseCode() }; }
  var j = JSON.parse(res.getContentText());
  var parts = (j.candidates && j.candidates[0] && j.candidates[0].content && j.candidates[0].content.parts) || [];
  var text = parts.filter(function (x) { return x.text && !x.thought; }).map(function (x) { return x.text; }).join('')
                  .replace(/[*#`_>\[\]]/g, '').replace(/\s+/g, ' ').trim();
  if (!text) return { ok: false, error: 'empty' };
  if (text.length > (zh ? 90 : 260)) text = text.slice(0, zh ? 90 : 260);
  return { ok: true, text: text };
}

// 把每筆資料（欄位名稱→值）照該分頁第一列的表頭順序寫入；表頭沒有的欄位會加在最右邊
function appendByHeader_(ss, name, objs) {
  if (!objs.length) return;
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  var keys = Object.keys(objs[0]);
  if (sh.getLastRow() === 0) sh.appendRow(keys);
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var head = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim(); });
  while (head.length && head[head.length - 1] === '') head.pop();
  keys.forEach(function (k) { if (head.indexOf(k) < 0) { head.push(k); sh.getRange(1, head.length).setValue(k); } });
  var rows = objs.map(function (o) { return head.map(function (h) { return Object.prototype.hasOwnProperty.call(o, h) && o[h] != null ? o[h] : ''; }); });
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, head.length).setValues(rows);
}

/* ---------- 測試用：在編輯器上方選「testSetup」按「執行」，看 key 和模型是否正常 ---------- */
function testSetup() {
  console.log('找到 ' + keys_().length + ' 組 key');
  console.log(JSON.stringify(chat_({ lang: 'zh', card: '你想修改密碼', answer: '到偏好設定修改密碼', question: '修改後要重新登入嗎？', history: [] })));
  var t = tts_('您好，這裡是教學平台客服。', 'zh');
  console.log('TTS ok=' + t.ok + ' cached=' + t.cached + ' base64長度=' + (t.audio ? t.audio.length : 0) + (t.error ? ' ' + t.error : ''));
}
