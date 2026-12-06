/**
 * FIELD TRAINING — 遊玩紀錄接收程式（Google Apps Script）
 * 同時接收「CLS 戰場救護」與「無線電通信訓練（RADIO MISSION）」的紀錄
 * © 2026 華華 版權所有
 *
 * 使用方式：
 * 1. 建立 Google 試算表 → 擴充功能 → Apps Script
 * 2. 把這整段貼上（取代原本的內容）→ 儲存
 * 3. 部署 → 新增部署作業 → 類型「網頁應用程式」
 *    執行身分：我　／　誰可以存取：所有人
 * 4. 複製「網頁應用程式網址」給遊戲使用
 *
 * 每一輪遊戲結束上傳一次；同一輪再次上傳時會覆蓋舊資料（不會重複）。
 * 無線電訓練：每完成一個關卡或功能上傳一筆，寫入「無線電紀錄」工作表。
 *
 * 更新這段程式後：部署 → 管理部署作業 → 編輯（鉛筆）→ 版本選「新版本」→ 部署，
 * 網址不會改變，遊戲不用重新設定。
 */

const SHEET_ANSWERS  = "作答紀錄";
const SHEET_RUNS     = "遊玩紀錄";
const SHEET_FEEDBACK = "意見回饋";
const SHEET_STATS    = "統計";
const SHEET_RADIO    = "無線電紀錄";

const HEAD_ANSWERS  = ["上傳時間", "遊玩編號", "角色名稱", "模式", "任務", "情境", "傷情", "選擇", "結果", "答錯", "作答時間"];
const HEAD_RUNS     = ["上傳時間", "遊玩編號", "角色名稱", "模式", "是否完成", "開始時間", "結束時間",
                       "花費秒數", "花費時間", "作答次數", "答對", "答錯", "正確率(%)", "時間評語"];
const HEAD_FEEDBACK = ["上傳時間", "遊玩編號", "角色名稱", "模式", "回饋內容"];

const HEAD_RADIO    = ["上傳時間", "紀錄編號", "角色名稱", "單位", "身分", "裝備", "模式", "關卡", "項目", "類型",
                       "是否完成", "使用提示", "誤按/錯誤", "花費秒數", "分數", "累積功勳", "備註", "遊玩時間"];

const RESULT_NAMES = { correct: "答對", wrong: "答錯", fail: "失敗" };

function doGet() {
  return ContentService.createTextOutput("FIELD TRAINING logger OK");
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const now = new Date();
    const runId = clean(data.runId, 60);
    if (!runId) return out("missing runId");

    if (data.type === "run") {
      const name = clean(data.name, 40);
      const mode = clean(data.mode, 20);

      // 遊玩紀錄（每輪一列）
      const runs = getSheet(ss, SHEET_RUNS, HEAD_RUNS);
      deleteRunRows(runs, runId);
      runs.appendRow([
        now, runId, name, mode,
        data.completed ? "是" : "否",
        toDate(data.startedAt), toDate(data.finishedAt),
        Math.round(Number(data.elapsedMs || 0) / 1000),
        clean(data.elapsed, 12),
        num(data.total), num(data.right), num(data.wrong), num(data.rate),
        clean(data.verdict, 80)
      ]);

      // 作答紀錄（每次作答一列）
      const answers = getSheet(ss, SHEET_ANSWERS, HEAD_ANSWERS);
      deleteRunRows(answers, runId);
      const entries = Array.isArray(data.entries) ? data.entries.slice(0, 800) : [];
      if (entries.length) {
        const rows = entries.map(x => [
          now, runId, name, mode,
          clean(x.mission, 6),
          clean(x.scenario, 80),
          clean(x.caseText, 80),
          clean(x.choice, 160),
          RESULT_NAMES[x.result] || clean(x.result, 10),
          x.result === "correct" ? 0 : 1,
          toDate(x.at)
        ]);
        answers.getRange(answers.getLastRow() + 1, 1, rows.length, HEAD_ANSWERS.length).setValues(rows);
      }
    }

    if (data.type === "radio") {
      const sh = getSheet(ss, SHEET_RADIO, HEAD_RADIO);
      sh.appendRow([
        now, runId, clean(data.name, 40), clean(data.unit, 40), clean(data.rank, 20), clean(data.equip, 20),
        clean(data.mode, 20), clean(data.stage, 20), clean(data.item, 40), clean(data.kind, 20),
        data.completed ? "是" : "否", num(data.hints), num(data.errors),
        data.ms == null || data.ms === "" ? "" : Math.round(Number(data.ms) / 1000),
        num(data.score), num(data.merit), clean(data.note, 200), toDate(data.at)
      ]);
      return out("ok");
    }

    if (data.type === "feedback") {
      const fb = getSheet(ss, SHEET_FEEDBACK, HEAD_FEEDBACK);
      deleteRunRows(fb, runId);
      fb.appendRow([now, runId, clean(data.name, 40), clean(data.mode, 20), clean(data.text, 1000)]);
    }

    ensureStats(ss);
    return out("ok");
  } catch (err) {
    return out("error: " + err);
  } finally {
    lock.releaseLock();
  }
}

function out(text) {
  return ContentService.createTextOutput(text);
}

function getSheet(ss, name, header) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(header);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, header.length).setFontWeight("bold").setBackground("#e8f0e0");
  }
  return sh;
}

// 刪除同一輪（同遊玩編號）的舊資料；同一輪的資料是連續寫入的
function deleteRunRows(sh, runId) {
  const last = sh.getLastRow();
  if (last < 2) return;
  const ids = sh.getRange(2, 2, last - 1, 1).getValues();
  let first = -1, count = 0;
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === runId) {
      if (first < 0) first = i;
      count++;
    } else if (first >= 0) {
      break;
    }
  }
  if (first >= 0) sh.deleteRows(first + 2, count);
}

// 防止試算表公式注入、限制長度
function clean(v, max) {
  let s = v == null ? "" : String(v);
  s = s.slice(0, max || 200);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function num(v) {
  const n = Number(v);
  return isFinite(n) ? n : "";
}

function toDate(v) {
  const d = new Date(v);
  return isNaN(d) ? "" : d;
}

// 統計工作表：只建立一次，之後公式會自動更新
function ensureStats(ss) {
  if (ss.getSheetByName(SHEET_STATS)) return;
  const st = ss.insertSheet(SHEET_STATS);
  getSheet(ss, SHEET_ANSWERS, HEAD_ANSWERS);
  getSheet(ss, SHEET_RUNS, HEAD_RUNS);

  st.getRange("A1").setValue("📊 各情境答錯統計（答錯次數由多到少）").setFontWeight("bold");
  st.getRange("A2").setFormula(
    "=IFERROR(QUERY('" + SHEET_ANSWERS + "'!A:K," +
    "\"select F, count(F), sum(J) where F is not null group by F order by sum(J) desc " +
    "label F '情境', count(F) '作答次數', sum(J) '答錯次數'\",1),\"尚無資料\")");

  st.getRange("F1").setValue("❌ 最常選錯的選項").setFontWeight("bold");
  st.getRange("F2").setFormula(
    "=IFERROR(QUERY('" + SHEET_ANSWERS + "'!A:K," +
    "\"select F, G, H, count(H) where J = 1 group by F, G, H order by count(H) desc " +
    "label F '情境', G '傷情', H '選錯的選項', count(H) '次數'\",1),\"尚無資料\")");

  st.getRange("L1").setValue("⏱ 全流程完成概況").setFontWeight("bold");
  st.getRange("L2:L6").setValues([["完成人次"], ["平均花費秒數"], ["最快秒數"], ["平均正確率(%)"], ["正確率未達75%人次"]]);
  const R = "'" + SHEET_RUNS + "'!";
  st.getRange("M2").setFormula("=COUNTIFS(" + R + "D:D,\"全流程挑戰\"," + R + "E:E,\"是\")");
  st.getRange("M3").setFormula("=IFERROR(ROUND(AVERAGEIFS(" + R + "H:H," + R + "D:D,\"全流程挑戰\"," + R + "E:E,\"是\")),\"\")");
  st.getRange("M4").setFormula("=IFERROR(MINIFS(" + R + "H:H," + R + "D:D,\"全流程挑戰\"," + R + "E:E,\"是\"),\"\")");
  st.getRange("M5").setFormula("=IFERROR(ROUND(AVERAGEIFS(" + R + "M:M," + R + "D:D,\"全流程挑戰\"," + R + "E:E,\"是\"),1),\"\")");
  st.getRange("M6").setFormula("=COUNTIFS(" + R + "D:D,\"全流程挑戰\"," + R + "E:E,\"是\"," + R + "M:M,\"<75\")");
}
