/**
 * 鹿角蕨成長紀錄 — Google Apps Script 後端
 *
 * 第一次部署：
 *  1. 專案設定 → 指令碼屬性，新增：
 *       GEMINI_API_KEY = Gemini 金鑰（可再加 GEMINI_API_KEY_2 ～ _6，額度滿會自動換下一把）
 *       PASSCODE       = 自訂通關密碼（每支手機第一次開網頁要輸入一樣的）
 *     （可選）GEMINI_MODELS = gemini-2.5-flash,gemini-flash-lite-latest
 *  2. 在編輯器選 setup 執行並授權：建立 Sheet、Drive 資料夾、每小時重試排程。
 *  3. 部署 → 新增部署作業 → 網頁應用程式：執行身分「我」、存取權「所有人」→ /exec 網址填進 app.js 的 DEFAULT_API_URL。
 */

const SH_PLANT = '植物', SH_PHOTO = '照片', SH_LOG = '照顧', SH_SUG = '建議';
const PLANT_COLS = ['id', 'name', 'cultivar', 'startDate', 'location', 'lat', 'lon', 'placeName',
  'fertType', 'fertName', 'fertInterval', 'fertStopTemp', 'coldWarn', 'waterRemind', 'waterAuto', 'createdAt', 'futureImg'];
const PHOTO_COLS = ['id', 'plantId', 'takenAt', 'kind', 'imageId', 'imageHash', 'by', 'status', 'analysis', 'error', 'createdAt', 'aligned'];
const LOG_COLS = ['id', 'plantId', 'date', 'type', 'note', 'by', 'createdAt'];
const SUG_COLS = ['id', 'plantId', 'photoId', 'createdAt', 'field', 'from', 'to', 'reason', 'status'];
const DEFAULT_MODELS = 'gemini-2.5-flash,gemini-flash-lite-latest';
const SUG_FIELDS = { waterRemind: '澆水提醒（天）', fertInterval: '施肥間隔（天）' };
const SUG_RANGE = { waterRemind: [1, 14], fertInterval: [7, 60] };
const sugOk_ = (f, v) => !!SUG_RANGE[f] && v >= SUG_RANGE[f][0] && v <= SUG_RANGE[f][1];

const props = () => PropertiesService.getScriptProperties();

/* ───────── 初始化 ───────── */
function setup() {
  const p = props();
  let ss;
  if (p.getProperty('SHEET_ID')) ss = SpreadsheetApp.openById(p.getProperty('SHEET_ID'));
  else { ss = SpreadsheetApp.create('鹿角蕨成長紀錄'); p.setProperty('SHEET_ID', ss.getId()); }
  ensureSheet_(ss, SH_PLANT, PLANT_COLS);
  ensureSheet_(ss, SH_PHOTO, PHOTO_COLS);
  ensureSheet_(ss, SH_LOG, LOG_COLS);
  ensureSheet_(ss, SH_SUG, SUG_COLS);
  const def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  if (!p.getProperty('FOLDER_ID')) p.setProperty('FOLDER_ID', DriveApp.createFolder('鹿角蕨照片').getId());
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'processQueue')) {
    ScriptApp.newTrigger('processQueue').timeBased().everyHours(1).create();
  }
  Logger.log('Sheet：' + ss.getUrl());
  Logger.log('Drive 資料夾：' + DriveApp.getFolderById(p.getProperty('FOLDER_ID')).getUrl());
  if (!p.getProperty('GEMINI_API_KEY')) Logger.log('⚠ 還沒設定 GEMINI_API_KEY');
  if (!p.getProperty('PASSCODE')) Logger.log('⚠ 還沒設定 PASSCODE');
}
function ensureSheet_(ss, name, cols) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) { sh.appendRow(cols); sh.setFrozenRows(1); }
  else {  // 之後新增欄位時補表頭
    const head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
    cols.forEach((c, i) => { if (head[i] !== c) sh.getRange(1, i + 1).setValue(c); });
  }
  return sh;
}
const ss_ = () => SpreadsheetApp.openById(props().getProperty('SHEET_ID'));
const sheet_ = name => ss_().getSheetByName(name);

/* ───────── HTTP 入口 ───────── */
function doGet() { return json_({ ok: true, msg: 'Staghorn growth log API' }); }
function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const pass = props().getProperty('PASSCODE');
    if (!pass || req.pass !== pass) throw new Error('通關密碼錯誤');
    const fn = ACTIONS[req.action];
    if (!fn) throw new Error('未知的動作：' + req.action);
    return json_(Object.assign({ ok: true }, fn(req)));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}
const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

const ACTIONS = {
  list() {
    return {
      plants: readAll_(SH_PLANT, PLANT_COLS),
      photos: readAll_(SH_PHOTO, PHOTO_COLS),
      logs: readAll_(SH_LOG, LOG_COLS),
      suggestions: readAll_(SH_SUG, SUG_COLS),
    };
  },
  savePlant(req) {
    const p = req.plant;
    if (!p || !p.id) throw new Error('缺少植物資料');
    withLock_(() => {
      ensureSheet_(ss_(), SH_PLANT, PLANT_COLS);
      // 舊版前端沒有 futureImg 欄位，存植物時不要把成株模擬圖清掉
      if (p.futureImg == null) { const o = readAll_(SH_PLANT, PLANT_COLS).find(x => x.id === p.id); if (o) p.futureImg = o.futureImg; }
      upsert_(SH_PLANT, PLANT_COLS, p);
    });
    return { plant: p };
  },
  // 成株模擬圖：存到 Drive，換圖時舊檔丟垃圾桶；data 空字串＝移除
  setFutureImg(req) {
    return withLock_(() => {
      ensureSheet_(ss_(), SH_PLANT, PLANT_COLS);
      const p = readAll_(SH_PLANT, PLANT_COLS).find(x => x.id === req.plantId);
      if (!p) throw new Error('找不到植物');
      const old = p.futureImg;
      p.futureImg = req.data ? saveImage_(req.data, req.mime, 'future') : '';
      upsert_(SH_PLANT, PLANT_COLS, p);
      if (old) { try { DriveApp.getFileById(old).setTrashed(true); } catch (e) { /* 已不存在 */ } }
      return { plant: p };
    });
  },
  saveLog(req) {
    const l = req.log;
    if (!l || !l.id) throw new Error('缺少紀錄');
    withLock_(() => upsert_(SH_LOG, LOG_COLS, l));
    return { log: l };
  },
  deleteLog(req) { withLock_(() => deleteRow_(SH_LOG, req.id)); return {}; },

  // 上傳照片＋分析（50 秒內沒分析完或額度滿 → 排隊，每小時自動重試）
  addPhoto(req) {
    const ph = req.photo;
    if (!ph || !ph.id || !req.data) throw new Error('缺少照片');
    const dup = readAll_(SH_PHOTO, PHOTO_COLS).find(x => x.imageHash && x.imageHash === ph.imageHash && x.plantId === ph.plantId);
    if (dup) return { status: 'duplicate', photo: dup };
    ph.imageId = saveImage_(req.data, req.mime, ph.imageHash);
    ph.status = 'new'; ph.analysis = ''; ph.error = ''; ph.createdAt = new Date().toISOString();
    withLock_(() => appendRow_(SH_PHOTO, PHOTO_COLS, ph));
    return analyzePhoto_(ph.id, Date.now() + 50000);
  },
  analyze(req) { return analyzePhoto_(req.id, Date.now() + 50000); },
  updatePhoto(req) {
    const ph = readAll_(SH_PHOTO, PHOTO_COLS).find(x => x.id === req.id);
    if (!ph) throw new Error('找不到照片');
    // 改日期或改種類（整株／芽點），兩個都可以只帶一個
    if (req.takenAt != null) {
      if (!/^\d{4}-\d\d-\d\dT\d\d:\d\d/.test(req.takenAt)) throw new Error('日期格式不對');
      ph.takenAt = req.takenAt;
    }
    if (req.kind != null) {
      if (!['整株', '芽點'].includes(req.kind)) throw new Error('種類不對');
      ph.kind = req.kind;
    }
    // 照片存錯株：搬到另一株，對位紀錄清掉（之後會重新分析）
    if (req.plantId != null) {
      if (!readAll_(SH_PLANT, PLANT_COLS).some(p => p.id === req.plantId)) throw new Error('找不到植物');
      ph.plantId = req.plantId; ph.aligned = '';
    }
    // 手動修正片數：存在分析結果的 manual，AI 之後以它為基準
    if (req.counts != null) {
      const ok = n => Number.isInteger(n) && n >= 0 && n <= 30;
      if (!ok(req.counts.antlerCount) || !ok(req.counts.shieldCount)) throw new Error('片數不對');
      const a = ph.analysis ? JSON.parse(ph.analysis) : {};
      a.manual = { antlerCount: req.counts.antlerCount, shieldCount: req.counts.shieldCount, by: String(req.counts.by || '').slice(0, 20), at: new Date().toISOString() };
      ph.analysis = JSON.stringify(a);
    }
    withLock_(() => upsert_(SH_PHOTO, PHOTO_COLS, ph));
    return { photo: ph };
  },
  // 舊照片重新對位：換成對好的圖，分析結果保留；舊檔改名留在資料夾不刪
  replaceImage(req) {
    const ph = readAll_(SH_PHOTO, PHOTO_COLS).find(x => x.id === req.id);
    if (!ph || !req.data) throw new Error('找不到照片');
    const old = ph.imageId;
    ph.imageId = saveImage_(req.data, req.mime, req.imageHash || '');
    ph.imageHash = String(req.imageHash || '');
    ph.aligned = 'done';
    withLock_(() => { ensureSheet_(ss_(), SH_PHOTO, PHOTO_COLS); upsert_(SH_PHOTO, PHOTO_COLS, ph); });
    if (old) { try { const f = DriveApp.getFileById(old); f.setName('對位前_' + f.getName()); } catch (e) { /* 已不存在 */ } }
    return { photo: ph };
  },
  // 舊照片對位：跳過的也記下來（aligned：done＝對好、skip＝跳過），所有手機共用
  markAligned(req) {
    const ph = readAll_(SH_PHOTO, PHOTO_COLS).find(x => x.id === req.id);
    if (!ph) throw new Error('找不到照片');
    if (!['done', 'skip', ''].includes(req.aligned)) throw new Error('狀態不對');
    ph.aligned = req.aligned;
    withLock_(() => { ensureSheet_(ss_(), SH_PHOTO, PHOTO_COLS); upsert_(SH_PHOTO, PHOTO_COLS, ph); });
    return { photo: ph };
  },
  deletePhoto(req) {
    const ph = readAll_(SH_PHOTO, PHOTO_COLS).find(x => x.id === req.id);
    withLock_(() => deleteRow_(SH_PHOTO, req.id));
    if (ph && ph.imageId) { try { DriveApp.getFileById(ph.imageId).setTrashed(true); } catch (e) { /* 已不存在 */ } }
    return {};
  },
  resolveSuggestion(req) {
    const s = readAll_(SH_SUG, SUG_COLS).find(x => x.id === req.id);
    if (!s) throw new Error('找不到這則建議');
    let plant = null;
    withLock_(() => {
      s.status = req.accept ? 'accepted' : 'dismissed';
      upsert_(SH_SUG, SUG_COLS, s);
      if (req.accept && SUG_FIELDS[s.field]) {
        plant = readAll_(SH_PLANT, PLANT_COLS).find(x => x.id === s.plantId);
        if (plant) { plant[s.field] = s.to; if (s.field === 'waterRemind') plant.waterAuto = '0'; upsert_(SH_PLANT, PLANT_COLS, plant); }
      }
    });
    return { suggestion: s, plant };
  },
  // 新增植物時，請 AI 依品種給一份建議設定（使用者確認後才存）
  suggestProfile(req) {
    const prompt = `請根據這盆植物的名稱與品種，給台灣居家（陽台或室內）照顧的建議設定，只回傳 JSON。
名稱：${req.name || ''}
品種：${req.cultivar || ''}
欄位：
- fertType：「液肥」或「緩效肥」
- fertName：台灣買得到的常見肥料與稀釋倍數，例如「花寶 2 號・8000 倍」
- fertInterval：生長期施肥間隔天數（整數）
- fertStopTemp：最低溫低於幾度暫停施肥（整數 °C）
- coldWarn：最低溫低於幾度要防寒（整數 °C）
- waterRemind：建議隔幾天提醒檢查介質乾濕（整數）
- note：一句話說明這個品種照顧上最重要的事（繁體中文，30 字內）`;
    const schema = { type: 'OBJECT', properties: {
      fertType: { type: 'STRING' }, fertName: { type: 'STRING' }, fertInterval: { type: 'INTEGER' },
      fertStopTemp: { type: 'INTEGER' }, coldWarn: { type: 'INTEGER' }, waterRemind: { type: 'INTEGER' }, note: { type: 'STRING' } },
      required: ['fertType', 'fertName', 'fertInterval', 'fertStopTemp', 'coldWarn', 'waterRemind', 'note'] };
    return { profile: gemini_([{ text: prompt }], schema, Date.now() + 40000) };
  },
  processQueue() { return processQueue(); },
};

/* ───────── 分析 ───────── */
function analyzePhoto_(id, deadline, opt) {   // opt.noSug：批次重跑時不產生設定建議
  const photos = readAll_(SH_PHOTO, PHOTO_COLS);
  const ph = photos.find(x => x.id === id);
  if (!ph) throw new Error('找不到照片');
  const plant = readAll_(SH_PLANT, PLANT_COLS).find(x => x.id === ph.plantId) || {};
  const np_ = x => { try { return !!JSON.parse(x.analysis).notPlant; } catch (e) { return false; } };   // 被判定不是鹿角蕨的照片不拿來比
  const prev = photos.filter(x => x.plantId === ph.plantId && x.kind === ph.kind && x.id !== ph.id && !np_(x) &&
      (x.takenAt < ph.takenAt || (x.takenAt === ph.takenAt && x.createdAt < ph.createdAt)))
    .sort((a, b) => a.takenAt < b.takenAt ? 1 : -1)[0];
  const logs = readAll_(SH_LOG, LOG_COLS).filter(l => l.plantId === ph.plantId).sort((a, b) => a.date < b.date ? 1 : -1).slice(0, 15);
  const wx = weather_(plant);
  const days = plant.startDate ? Math.floor((new Date(ph.takenAt) - new Date(plant.startDate)) / 864e5) : '';
  const eff = x => { try { const a = JSON.parse(x.analysis); return a.manual ? Object.assign({}, a, a.manual) : a; } catch (e) { return null; } };
  const prevA = prev && prev.analysis ? eff(prev) : null;
  const oldManual = (() => { try { return ph.analysis ? JSON.parse(ph.analysis).manual : null; } catch (e) { return null; } })();
  // 葉片數前後脈絡：這張之前的照片（整株＋近照都算），新到舊最多 6 筆；手動修正過的標出來
  const before = photos.filter(x => x.plantId === ph.plantId && x.id !== ph.id && x.status === 'ok' && x.analysis && !np_(x) &&
      (x.takenAt < ph.takenAt || (x.takenAt === ph.takenAt && x.createdAt < ph.createdAt)))
    .sort((a, b) => a.takenAt < b.takenAt ? 1 : -1).slice(0, 6)
    .map(x => { const a = eff(x); if (!a) return ''; const n = (v, t) => v >= 0 ? `${t} ${v} 片` : `${t}數不清`;
      return `- ${x.takenAt.slice(0, 10)} ${x.kind === '芽點' ? '芽點近照' : '整株照'}：${n(a.antlerCount, '鹿角葉')}${a.manual ? '（主人親自數過，這筆是正確的）' : ''}`; })
    .filter(Boolean);

  const makePrompt = sh => `你是鹿角蕨（Platycerium）的照護助理。請看照片判斷這盆植物的狀況，只回傳 JSON。

植物：${plant.name || '鹿角蕨'}${plant.cultivar ? '（' + plant.cultivar + '）' : ''}${days !== '' ? `，入住第 ${days} 天` : ''}，放在${plant.location || '陽台'}。
這次照片：${ph.takenAt.slice(0, 10)}，${ph.kind === '芽點' ? '芽點近照' : '整株照'}（第 1 張圖）。
${prev ? `上一張同類照片：${prev.takenAt.slice(0, 10)}（第 2 張圖）。請比較兩張的變化。${prevA ? `上次的判斷：鹿角葉 ${prevA.antlerCount} 片；${prevA.summary}` : ''}` : '這是第一張同類照片，沒有可以比較的。'}

這張照片的營養葉已經另外數好：${sh.count >= 0 ? sh.count + ' 片' : '看不到'}${sh.list.length ? '（' + sh.list.map(x => `${x.size}：${x.where}`).join('；') + '）' : ''}。文字提到營養葉數量時一律用這個數字；上次的文字若寫得不一樣，以這次為準。

最近幾次的鹿角葉片數（新到舊）：
${before.join('\n') || '（沒有）'}

近期照顧紀錄（新到舊）：
${logs.map(l => `- ${l.date} ${l.type}${l.note ? '：' + l.note : ''}`).join('\n') || '（沒有）'}
天氣：${wx || '（不明）'}
目前設定：${plant.fertType || '液肥'}「${plant.fertName || ''}」每 ${plant.fertInterval || 30} 天，最低溫低於 ${plant.fertStopTemp || 15}°C 停肥；澆水提醒每 ${plant.waterRemind || 3} 天。

判斷規則：
- 第一步先確認第 1 張圖裡真的有鹿角蕨（整株照要看得到植物；芽點近照拍到水苔、芽點或營養葉也算）。如果不是（拍到別的東西、全黑、完全看不出植物），isPlant 填 false，其他欄位隨便填，不要依照前面的紀錄編答案。是鹿角蕨就填 true。
- 營養葉（盾葉）是貼著板子或水苔、圓形或扇形的葉子；鹿角葉（孢子葉）是往外伸的長條形葉子，長大後才會分岔。舊營養葉變褐色乾燥是正常的，濕爛發黑才是問題。
- 照片太暗、太糊、角度看不到的項目，tag 一律寫「看不清楚」，不要猜。病蟲害只有在照片清楚看到時才判定有問題。
- antlerCount：數照片裡看得到幾條各自伸出去的長條形綠葉，每一條算 1 片。幼株的鹿角葉常常好幾片一起從芽點長出來、根部擠在一起，看起來像同一片分開，其實是各自獨立的葉子，要分開數；只有同一條葉子在中段或末端分成兩三個尖（像鹿角）時，那條才算 1 片。數完再對照一次：照片裡看到幾個長條葉片的末端，數字通常就差不多是幾片。數不清填 -1。
- 鹿角葉之間常互相疊住、擋住，照片看不到不代表沒了。「最近幾次的鹿角葉片數」裡標「主人親自數過」的是正確答案，以最近那一筆為基準：只有清楚看到芽點冒出一片新的鹿角葉才加，清楚看到有一片枯掉或掉了才減，否則 antlerCount 就填那個數字。
- 照片若是在拍營養葉，「新葉」那一項要寫出營養葉的狀況（例如「新營養葉約 2 公分，綠色」）。
- items 固定五項，k 依序是：新葉、鹿角葉、葉色、芽點、病蟲害。v 是 15 字內的白話描述；tag 只能是：正常、成長、注意、看不清楚、無、補拍近照。
- health：健康、注意、警告 三選一。
- summary：40 字內，跟上一張比較的重點。
- advice：60 字內的照顧建議，要參考天氣與照顧紀錄（例如低溫時不要建議施肥）。
- suggestion：只有在照片或紀錄有明確依據、需要調整「澆水提醒天數」或「施肥間隔天數」時才填；field 為 waterRemind 或 fertInterval，to 為新的天數，reason 為 30 字內原因。沒有就 field 給空字串、to 給 0。澆水提醒只能 1～14 天、施肥間隔只能 7～60 天。天冷停肥已經由「停肥溫度」自動處理，不要為了停肥或暫停而改施肥間隔。
- 全部用繁體中文。`;

  const img = imageB64_(ph.imageId), parts = [{ text: '' }, { inline_data: { mime_type: 'image/jpeg', data: img } }];
  if (prev && prev.imageId) { try { parts.push({ inline_data: { mime_type: 'image/jpeg', data: imageB64_(prev.imageId) } }); } catch (e) { /* 舊照片不見了就不比 */ } }
  const schema = { type: 'OBJECT', properties: {
    isPlant: { type: 'BOOLEAN' }, health: { type: 'STRING' }, summary: { type: 'STRING' }, advice: { type: 'STRING' },
    antlerCount: { type: 'INTEGER' },
    items: { type: 'ARRAY', items: { type: 'OBJECT', properties: { k: { type: 'STRING' }, v: { type: 'STRING' }, tag: { type: 'STRING' } }, required: ['k', 'v', 'tag'] } },
    suggestion: { type: 'OBJECT', properties: { field: { type: 'STRING' }, to: { type: 'INTEGER' }, reason: { type: 'STRING' } } },
  }, required: ['isPlant', 'health', 'summary', 'advice', 'antlerCount', 'items'] };

  try {
    const list = countShields_(img, deadline), count = shieldFinal_(list.length, shieldPrior_(photos, ph));
    parts[0].text = makePrompt({ list, count });
    let out = gemini_(parts, schema, deadline);
    out.shieldCount = count; out.shieldSeen = list.length;   // shieldSeen＝這張單獨看到幾片
    if (out.isPlant === false) out = { notPlant: true, summary: '這張照片裡沒有鹿角蕨' };   // 不列入比較、片數、疊影
    delete out.isPlant;
    out.prevId = prev && !out.notPlant ? prev.id : '';
    if (oldManual) out.manual = oldManual;   // 重新分析不蓋掉手動修正
    const sug = (!out.notPlant && out.suggestion) || {};
    delete out.suggestion;
    ph.status = 'ok'; ph.analysis = JSON.stringify(out); ph.error = '';
    let newSug = null;
    withLock_(() => {
      upsert_(SH_PHOTO, PHOTO_COLS, ph);
      if (!(opt && opt.noSug) && sugOk_(sug.field, sug.to) && String(sug.to) !== String(plant[sug.field] || '')) {
        newSug = { id: Utilities.getUuid(), plantId: ph.plantId, photoId: ph.id, createdAt: new Date().toISOString(),
          field: sug.field, from: plant[sug.field] || '', to: String(sug.to), reason: sug.reason || '', status: 'pending' };
        appendRow_(SH_SUG, SUG_COLS, newSug);
      }
    });
    return { status: 'ok', photo: ph, suggestion: newSug };
  } catch (err) {
    ph.status = err.quota ? 'queued' : 'error';
    ph.error = String(err.message || err).slice(0, 300);
    withLock_(() => upsert_(SH_PHOTO, PHOTO_COLS, ph));
    return { status: ph.status, photo: ph };
  }
}

// 只數營養葉：另外問一次，不給以前的數字（給了 AI 會照抄），要它逐片列出位置
function countShields_(imageB64, deadline) {
  const prompt = `這是一盆鹿角蕨（Platycerium）的照片。你只做一件事：把照片裡「綠色、還活著的營養葉」一片一片列出來。

- 營養葉（盾葉）：貼著水苔或板子長的圓形、腎形葉片，邊緣是圓弧，沒有長柄。
- 往外伸或下垂的長條形葉子是鹿角葉，不要列。
- 新的營養葉會從芽點（所有葉子長出來的中心）冒出來，常常直接疊在舊的大片營養葉上面：小很多、顏色較淺、帶白色絨毛，有自己完整的圓弧邊緣。請特別看芽點旁邊，有沒有第二個圓弧邊緣疊在大片上面。看到就分開列，不要跟大片算成同一片。
- 不要列：芽點本身還沒展開的小突起、鹿角葉的葉柄、褐色乾掉的舊營養葉、水苔、青苔、黑色塑膠網籃、板子、標籤。
- 同一片葉子被鹿角葉遮成兩塊，只算一片。葉面的皺紋、光影、顏色深淺不同不算另一片。
- 只列真的看得到的，不確定就不要列。

每一片填 where（在照片裡的位置，15 字內）和 size（大、中、小）。只回傳 JSON，用繁體中文。`;
  const schema = { type: 'OBJECT', properties: { shields: { type: 'ARRAY', items: { type: 'OBJECT', properties: { where: { type: 'STRING' }, size: { type: 'STRING' } }, required: ['where', 'size'] } } }, required: ['shields'] };
  return gemini_([{ inline_data: { mime_type: 'image/jpeg', data: imageB64 } }, { text: prompt }], schema, deadline).shields || [];
}
// 這張之前的照片（同一株，新到舊）各自看到幾片、主人有沒有改過
function shieldPrior_(photos, ph) {
  return photos.filter(x => x.plantId === ph.plantId && x.id !== ph.id && x.analysis && (x.takenAt < ph.takenAt || (x.takenAt === ph.takenAt && x.createdAt < ph.createdAt)))
    .sort((a, b) => a.takenAt < b.takenAt ? 1 : a.takenAt > b.takenAt ? -1 : a.createdAt < b.createdAt ? 1 : -1)
    .map(x => { try { const a = JSON.parse(x.analysis); return a.notPlant ? null : { seen: a.shieldSeen, final: a.shieldCount, manual: a.manual && a.manual.shieldCount }; } catch (e) { return null; } }).filter(Boolean);
}
// 最近 5 張（含這張）至少 2 張看到才往上加；要連續 5 張都比較少才往下降；主人改過的數字優先
function shieldFinal_(n, prior) {
  const m = prior.findIndex(x => x.manual >= 0), last = (m >= 0 ? prior.slice(0, m) : prior).find(x => x.final >= 0);
  const base = last ? last.final : m >= 0 ? prior[m].manual : -1;   // 目前的片數
  const seen = [n].concat((m >= 0 ? prior.slice(0, m) : prior).filter(x => x.seen >= 0).map(x => x.seen)).slice(0, 5);
  let v = seen.length > 1 ? seen.slice().sort((a, b) => b - a)[1] : base >= 0 ? base : n;
  if (v < base && (seen.length < 5 || seen.some(x => x >= base))) v = base;
  return v || (base === 0 ? 0 : -1);
}
// 手動：在編輯器執行，把 12/7 以後的舊照片重新數營養葉（其他分析不動；數過的不再問 AI，只重算；中斷再執行會接著做）
function recountShields() {
  const end = Date.now() + 300000;
  const list = readAll_(SH_PHOTO, PHOTO_COLS).filter(x => x.takenAt >= '2026-12-07' && x.status === 'ok' && x.analysis)
    .sort((a, b) => a.takenAt < b.takenAt ? -1 : a.takenAt > b.takenAt ? 1 : a.createdAt < b.createdAt ? -1 : 1);
  for (const x of list) {
    const a0 = JSON.parse(x.analysis);
    if (a0.notPlant) continue;
    if (a0.shieldSeen >= 0 && a0.shieldCount === shieldFinal_(a0.shieldSeen, shieldPrior_(readAll_(SH_PHOTO, PHOTO_COLS), x))) continue;
    if (Date.now() > end) { Logger.log('時間到，請再執行一次'); return; }
    const n = a0.shieldSeen >= 0 ? a0.shieldSeen : countShields_(imageB64_(x.imageId), end + 30000).length;
    withLock_(() => {   // 重新讀一次再寫，避免蓋掉同時間的修改
      const now = readAll_(SH_PHOTO, PHOTO_COLS), ph = now.find(y => y.id === x.id);
      if (!ph || !ph.analysis) return;
      const a = JSON.parse(ph.analysis), old = a.shieldCount;
      a.shieldSeen = n; a.shieldCount = shieldFinal_(n, shieldPrior_(now, ph));
      if (a.shieldCount > 0) a.summary = String(a.summary || '').replace(/營養葉( ?)\d+( ?)片/g, `營養葉$1${a.shieldCount}$2片`);
      ph.analysis = JSON.stringify(a);
      upsert_(SH_PHOTO, PHOTO_COLS, ph);
      Logger.log(`${ph.takenAt} ${ph.plantId} ${ph.kind}：看到 ${n}，${old} → ${a.shieldCount}`);
    });
  }
  Logger.log('全部數完');
}

// 手動：在編輯器執行，依拍攝日期由舊到新把所有照片重新分析（改了提示詞或日期之後用；每張耗 1 次額度）
function reanalyzeAll() {
  const list = readAll_(SH_PHOTO, PHOTO_COLS).sort((a, b) => a.takenAt < b.takenAt ? -1 : 1);
  for (const ph of list) {
    const r = analyzePhoto_(ph.id, Date.now() + 50000, { noSug: true });
    const a = r.photo && r.photo.analysis ? JSON.parse(r.photo.analysis) : {};
    Logger.log(`${ph.takenAt} ${ph.kind} → ${r.status}｜鹿角葉 ${a.antlerCount}、營養葉 ${a.shieldCount}｜${a.summary || r.photo.error}`);
    if (r.status === 'queued') { Logger.log('額度用完，先停'); break; }
  }
}

// 每小時：把排隊中的照片重新分析
function processQueue() {
  const q = readAll_(SH_PHOTO, PHOTO_COLS).filter(x => x.status === 'queued' || x.status === 'new');
  const end = Date.now() + 240000;
  let done = 0;
  for (const ph of q) {
    if (Date.now() > end) break;
    const r = analyzePhoto_(ph.id, end);
    if (r.status === 'ok') done++;
    else if (r.status === 'queued') break;   // 額度還是滿的，下個小時再試
  }
  return { done, left: q.length - done };
}

// 天氣（Open-Meteo，免金鑰）：今天與未來 7 天最高／最低溫
function weather_(plant) {
  const lat = Number(plant.lat) || 25.03, lon = Number(plant.lon) || 121.56;
  try {
    const r = UrlFetchApp.fetch(`https://api.open-meteo.com/v1/forecast?latitude=${lat.toFixed(2)}&longitude=${lon.toFixed(2)}&current=temperature_2m,relative_humidity_2m&daily=temperature_2m_max,temperature_2m_min&timezone=Asia%2FTaipei&forecast_days=7`, { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return '';
    const j = JSON.parse(r.getContentText());
    const d = j.daily;
    return `現在 ${j.current.temperature_2m}°C、濕度 ${j.current.relative_humidity_2m}%；未來 7 天 ` +
      d.time.map((t, i) => `${t.slice(5)} ${Math.round(d.temperature_2m_min[i])}–${Math.round(d.temperature_2m_max[i])}°C`).join('、');
  } catch (e) { return ''; }
}

/* ───────── Gemini（多金鑰輪替，沿用 GT7 戰績簿的做法） ───────── */
function gemini_(parts, schema, deadline) {
  if (!geminiKeys_().length) throw new Error('後端還沒設定 GEMINI_API_KEY');
  const body = { contents: [{ parts }], generationConfig: { temperature: 0.2, responseMimeType: 'application/json', responseSchema: schema } };
  const models = (props().getProperty('GEMINI_MODELS') || DEFAULT_MODELS).split(',').map(s => s.trim()).filter(Boolean);
  const keys = geminiKeys_();
  const cache = CacheService.getScriptCache();
  let lastMsg = '';
  for (const m of models) {
    for (const k of keys) {
      const tag = `gx:${k.no}:${m}`;
      if (cache.get(tag)) { lastMsg = `金鑰${k.no}/${m} 先前已滿`; continue; }
      if (deadline && Date.now() > deadline) { const e = new Error(`分析逾時（最後：${lastMsg || '無'}）`); e.quota = true; throw e; }
      const lowThink = !cache.get('nothink:' + m);
      const send = withThink => {
        const b = JSON.parse(JSON.stringify(body));
        if (withThink) b.generationConfig.thinkingConfig = { thinkingLevel: 'low' };
        const t = Date.now();
        const r = UrlFetchApp.fetch(`https://generativelanguage.googleapis.com/v1beta/models/${m}:generateContent`, {
          method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': k.key },
          payload: JSON.stringify(b), muteHttpExceptions: true,
        });
        console.log(`[Gemini] 金鑰${k.no}/${m}${withThink ? '（低思考）' : ''} → HTTP ${r.getResponseCode()}，${Date.now() - t}ms`);
        return r;
      };
      let res = send(lowThink);
      if (lowThink && res.getResponseCode() === 400 && /thinking/i.test(res.getContentText())) { cache.put('nothink:' + m, '1', 21600); res = send(false); }
      const code = res.getResponseCode(), text = res.getContentText();
      if (code === 200) {
        const j = JSON.parse(text);
        const out = JSON.parse(j.candidates[0].content.parts.map(p => p.text || '').join(''));
        out.model = m; out.keyNo = k.no;
        return out;
      }
      lastMsg = `金鑰${k.no}/${m} → ${code}`;
      if (code === 429) { cache.put(tag, '1', 1800); continue; }
      if (code === 503 || code === 500) continue;
      if (code === 404 || code === 403 || (code === 400 && /API key|API_KEY/i.test(text))) { cache.put(tag, '1', 21600); continue; }
      throw new Error(`Gemini ${code}: ${text.slice(0, 300)}`);
    }
  }
  const err = new Error(`Gemini 額度用完或暫時無法使用（最後：${lastMsg}）`);
  err.quota = true;
  throw err;
}
function geminiKeys_() {
  const p = props(), out = [];
  ['GEMINI_API_KEY', 'GEMINI_API_KEY_2', 'GEMINI_API_KEY_3', 'GEMINI_API_KEY_4', 'GEMINI_API_KEY_5', 'GEMINI_API_KEY_6'].forEach((n, i) => {
    const v = String(p.getProperty(n) || '').trim();
    if (v) out.push({ name: n, no: i + 1, key: v });
  });
  return out;
}
// 診斷：在編輯器執行，檢查每把金鑰是否有效（不消耗額度）
function testKeys() {
  const models = (props().getProperty('GEMINI_MODELS') || DEFAULT_MODELS).split(',').map(s => s.trim());
  for (const k of geminiKeys_()) {
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', { headers: { 'x-goog-api-key': k.key }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) { Logger.log(`❌ ${k.name} 無效：HTTP ${res.getResponseCode()}`); continue; }
    const names = (JSON.parse(res.getContentText()).models || []).map(x => x.name.replace('models/', ''));
    Logger.log(`✅ ${k.name} 有效；模型：` + models.map(m => `${m}${names.includes(m) ? '✓' : '✗'}`).join('、'));
  }
  CacheService.getScriptCache().removeAll(geminiKeys_().flatMap(k => models.map(m => `gx:${k.no}:${m}`)));
}

/* ───────── Drive ───────── */
function saveImage_(b64, mime, hash) {
  const folder = DriveApp.getFolderById(props().getProperty('FOLDER_ID'));
  const name = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd-HHmmss') + '-' + String(hash || '').slice(0, 8) + '.jpg';
  const file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(b64), mime || 'image/jpeg', name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); // 前端要能直接顯示
  return file.getId();
}
const imageB64_ = id => Utilities.base64Encode(DriveApp.getFileById(id).getBlob().getBytes());

/* ───────── Sheet 工具 ───────── */
function readAll_(name, cols) {
  const sh = sheet_(name), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, cols.length).getDisplayValues()
    .map(row => Object.fromEntries(cols.map((c, i) => [c, row[i]])))
    .filter(o => o.id);
}
function writeRow_(sh, r, cols, obj) {
  sh.getRange(r, 1, 1, cols.length).setNumberFormat('@').setValues([cols.map(c => obj[c] == null ? '' : String(obj[c]))]);
}
function appendRow_(name, cols, obj) { const sh = sheet_(name); writeRow_(sh, sh.getLastRow() + 1, cols, obj); }
function findRow_(name, id) {
  const sh = sheet_(name), n = sh.getLastRow();
  if (n < 2) return -1;
  const i = sh.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0])).indexOf(String(id));
  return i < 0 ? -1 : i + 2;
}
function upsert_(name, cols, obj) {
  const r = findRow_(name, obj.id);
  if (r < 0) appendRow_(name, cols, obj); else writeRow_(sheet_(name), r, cols, obj);
}
function deleteRow_(name, id) { const r = findRow_(name, id); if (r > 0) sheet_(name).deleteRow(r); }
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ───────── 還原對位前的原始照片（在編輯器手動執行；先跑 checkRestore 看對應，再跑 restoreOriginals） ─────────
   原始檔名＝上傳時間 yyyyMMdd-HHmmss（台北時間），跟照片的 createdAt 差幾秒；被換掉時檔名前面加了「對位前_」 */
function restorePlan_() {
  const folder = DriveApp.getFolderById(props().getProperty('FOLDER_ID'));
  const olds = [], it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next(), m = f.getName().match(/^(?:對位前_)+(\d{8})-(\d{6})-/);
    if (!m) continue;
    const ts = Utilities.parseDate(m[1] + m[2], 'Asia/Taipei', 'yyyyMMddHHmmss').getTime();
    olds.push({ f, ts });
  }
  return readAll_(SH_PHOTO, PHOTO_COLS).map(ph => {
    const c = new Date(ph.createdAt).getTime();
    const hit = olds.filter(o => o.ts <= c + 2000 && o.ts >= c - 20000).sort((a, b) => b.ts - a.ts)[0];
    return { ph, f: hit ? hit.f : null };
  });
}
function checkRestore() {
  restorePlan_().forEach(({ ph, f }) => Logger.log(`${ph.takenAt} ${ph.kind} ${f ? '→ ' + f.getName() : '（沒換過）'}`));
}
function restoreOriginals() {
  let n = 0;
  restorePlan_().forEach(({ ph, f }) => {
    if (!f) { if (ph.aligned) { ph.aligned = ''; withLock_(() => upsert_(SH_PHOTO, PHOTO_COLS, ph)); } return; }
    ph.imageId = f.getId(); ph.aligned = '';
    withLock_(() => upsert_(SH_PHOTO, PHOTO_COLS, ph));
    f.setName(f.getName().replace(/^(?:對位前_)+/, ''));
    n++;
  });
  Logger.log('還原 ' + n + ' 張');
}
