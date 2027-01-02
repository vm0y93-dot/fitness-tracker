/**
 * 個人健身追蹤 App — Google Sheets 雲端同步後端（選填）
 * 使用方式：
 * 1. 建立一個新的 Google 試算表（例如「我的健身紀錄表」）
 * 2. 點選「擴充功能」>「Apps Script」，將本檔內容貼上並儲存
 * 3. 點選「部署」>「新增部署作業」> 類型選「網頁應用程式」
 *    - 執行身分：我
 *    - 誰可以存取：所有人（含匿名）
 * 4. 複製部署後的 Web App URL，貼到 fitness-app/index.html 的「設定 > Google Sheets 雲端同步」欄位即可。
 */

const SHEET_RECORDS = '訓練明細';
const SHEET_RAW = '_APP_RAW';

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'load';
  if (action === 'load') {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rawSheet = ss.getSheetByName(SHEET_RAW);
    if (!rawSheet) {
      return jsonOut({ ok: true, workouts: [], templates: null });
    }
    const val = rawSheet.getRange('A1').getValue();
    if (!val) return jsonOut({ ok: true, workouts: [], templates: null });
    try {
      const parsed = JSON.parse(val);
      return jsonOut({ ok: true, workouts: parsed.workouts || [], templates: parsed.templates || null });
    } catch (err) {
      return jsonOut({ ok: false, error: String(err) });
    }
  }
  return jsonOut({ ok: true, message: 'Fitness Tracker GAS API running' });
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (body.action !== 'sync') {
      return jsonOut({ ok: false, error: 'Unknown action' });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const workouts = Array.isArray(body.workouts) ? body.workouts : [];
    const templates = body.templates || null;

    // 1. 儲存完整 JSON（方便其他裝置還原）
    let rawSheet = ss.getSheetByName(SHEET_RAW);
    if (!rawSheet) rawSheet = ss.insertSheet(SHEET_RAW);
    rawSheet.getRange('A1').setValue(JSON.stringify({ workouts, templates, updatedAt: new Date().toISOString() }));

    // 2. 攤平寫入人類與 AI 易讀的「訓練明細」分頁
    let recSheet = ss.getSheetByName(SHEET_RECORDS);
    if (!recSheet) recSheet = ss.insertSheet(SHEET_RECORDS);
    recSheet.clearContents();

    const rows = [[
      '日期', '類型', '課表 / 項目', '動作名稱', '肌群', '組序',
      '重量 (lb)', '次數', 'RPE', '訓練量 (lb)',
      '有氧分鐘', '距離 (km)', '均心率 (bpm)', '消耗熱量 (kcal)', '備註', '椅背角度'
    ]];

    workouts
      .slice()
      .sort((a, b) => (a.date || '').localeCompare(b.date || ''))
      .forEach(w => {
        if (w.kind === 'cardio') {
          rows.push([
            w.date, '有氧', w.cardioType || '', '', '', '',
            '', '', w.rpe || '', '',
            w.durationMin || '', w.distanceKm || '', w.avgHr || '', w.calories || '', w.note || '', ''
          ]);
        } else if (w.kind === 'pilates') {
          (w.items || []).forEach((it, idx) => {
            rows.push([
              w.date, '皮拉提斯', w.equipment || '', it.name || '', w.focus || '', idx + 1,
              it.spring || '', it.repsSets || '', w.symmetry || '', '',
              w.durationMin || '', '', '', '', w.note || '', ''
            ]);
          });
        } else {
          (w.exercises || []).forEach(ex => {
            (ex.sets || []).filter(s => s.done).forEach((s, idx) => {
              const wt = Number(s.weightLb) || 0;
              const reps = Number(s.reps) || 0;
              rows.push([
                w.date, '重訓', w.title || '', ex.name || '', ex.muscle || '', idx + 1,
                wt, reps, s.rpe || '', wt * reps,
                '', '', '', '', w.note || '', ex.benchAngle || ''
              ]);
            });
          });
        }
      });

    recSheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    recSheet.getRange(1, 1, 1, rows[0].length).setFontWeight('bold').setBackground('#eff6ff');
    recSheet.setFrozenRows(1);

    return jsonOut({ ok: true, count: workouts.length, rows: rows.length - 1 });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
