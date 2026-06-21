// ====== 状態 ======
let allCards = [];
let deck = [];
let idx = 0;
let showBack = false;

let gradeFilter = null;          // null=未適用 / Set(A,B,C)=適用
let gradeFilterMode = false;     // 「評価で出題」ボタンで適用中か（タグ適用だけのときfalse）

let csvHeaders = [];
let csvRows = []; // 読み込んだ表データ（CSV/XLSX共通）

// 端末内に最終評価を保存（任意）
const GRADES_KEY = "wordcards_grades_v1";
let grades = loadGrades();

// 進捗保存（今回追加）
const STATE_KEY = "wordcards_state_v2";
let lastDatasetSig = "";           // 現在読み込んでいるデータのシグネチャ
let pendingRestore = null;         // 復元候補（ファイル読込後に適用）

let saveTimer = null;
const SAVE_DEBOUNCE_MS = 250;

// ====== UI ======
const el = (id) => document.getElementById(id);

const fileInput = el("csvFile");
const btnShuffle = el("btnShuffle");
const btnResetStats = el("btnResetStats");

const tagFilterInput = el("tagFilter");
const tagOptions = el("tagOptions");
const btnApplyFilter = el("btnApplyFilter");

const fA = el("fA");
const fB = el("fB");
const fC = el("fC");
const btnApplyGrade = el("btnApplyGrade");

const counter = el("counter");
const tagLabel = el("tagLabel");
const gradeLabel = el("gradeLabel");

const face = el("face");
const back = el("back");

const btnFlip = el("btnFlip");
const btnPrev = el("btnPrev");
const btnNext = el("btnNext");

const btnA = el("btnA");
const btnB = el("btnB");
const btnC = el("btnC");

const btnExport = el("btnExport");
const statsBox = el("stats");

// ====== 起動時：保存されている進捗を読み込んで「復元待ち」にしておく ======
window.addEventListener("load", () => {
  const s = loadState();
  if (s) pendingRestore = s;

  // タブが破棄される前に保存
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "hidden") saveStateNow();
  });
  window.addEventListener("pagehide", saveStateNow);
});

// ====== ファイル読み込み（CSV/XLSX分岐） ======
fileInput.addEventListener("change", async (e) => {
  const file = e.target.files?.[0];
  if (!file) return;

  const name = (file.name || "").toLowerCase();

  try {
    if (name.endsWith(".xlsx")) {
      const { headers, rows } = await parseXlsxWithHeaders(file);
      applyLoadedRows(headers, rows);
    } else {
      // CSV（改行対応パーサ）
      const text = await file.text();
      const { headers, rows } = parseCsvWithHeaders(text);
      applyLoadedRows(headers, rows);
    }
  } catch (err) {
    console.error(err);
    alert("ファイルの読み込みに失敗しました。形式（列名やシート）をご確認ください。");
  }
});

// ====== XLSXパース（1枚目シート／1行目ヘッダ） ======
async function parseXlsxWithHeaders(file) {
  if (typeof XLSX === "undefined") {
    throw new Error("XLSX library not loaded.");
  }

  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });

  const sheetName = wb.SheetNames?.[0];
  if (!sheetName) return { headers: [], rows: [] };

  const ws = wb.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(ws, { defval: "" }); // 空セルは ""

  const headers = rows.length ? Object.keys(rows[0]) : [];
  return { headers, rows };
}

// ====== CSV/XLSX 共通の取り込み処理 ======
function applyLoadedRows(headers, rows) {
  csvHeaders = headers;
  csvRows = rows;

  // データの簡易シグネチャ（復元一致判定用）
  lastDatasetSig = computeDatasetSignature(csvHeaders, csvRows);

  // 仕様：読み込み直後は（存在すれば）grade列をその値として採用
  allCards = csvRows.map((r, i) => {
    const id = normId(r.id, i);
    const g = normGrade(r.grade ?? "");
    return {
      id,
      front: String(r.front ?? "").trim(),
      back: String(r.back ?? "").trim(),
      tag: String(r.tag ?? "").trim(),
      grade: g,
      _rowIndex: i
    };
  }).filter(c => c.front && c.back);

  rebuildTagOptions();

  // まず通常初期化
  gradeFilter = null;
  gradeFilterMode = false;
  idx = 0;
  showBack = false;

  // ★ ファイル読込直後：保存状態があり、同一データなら復元
  if (pendingRestore && pendingRestore.datasetSig === lastDatasetSig) {
    restoreFromState(pendingRestore);
    pendingRestore = null;
    // restoreFromState 内で render まで行う
    scheduleSave(); // 復元直後に保存して整合させる
    return;
  }

  // 復元なし：通常開始
  applyFilterAndStart();
  scheduleSave();
}

// ====== タグ候補生成（datalist更新） ======
function rebuildTagOptions() {
  tagOptions.innerHTML = "";

  const tags = new Set();
  for (const c of allCards) {
    const t = (c.tag ?? "").trim();
    if (t) tags.add(t);
  }

  const sorted = [...tags].sort((a, b) => a.localeCompare(b, "ja"));
  for (const t of sorted) {
    const opt = document.createElement("option");
    opt.value = t;
    tagOptions.appendChild(opt);
  }
}

// ====== フィルタ ======
btnApplyFilter.addEventListener("click", () => {
  gradeFilter = null;
  gradeFilterMode = false;
  applyFilterAndStart();
  scheduleSave();
});

btnApplyGrade.addEventListener("click", () => {
  gradeFilter = readGradeFilter();
  gradeFilterMode = true;
  applyFilterAndStart();
  scheduleSave();
});

function readGradeFilter() {
  const set = new Set();
  if (fA.checked) set.add("A");
  if (fB.checked) set.add("B");
  if (fC.checked) set.add("C");
  return set;
}

function applyFilterAndStart() {
  const t = (tagFilterInput.value || "").trim();

  let base = t ? allCards.filter(c => c.tag === t) : [...allCards];

  // 最終評価（= c.grade）で絞る
  if (gradeFilter && gradeFilter.size > 0) {
    base = base.filter(c => gradeFilter.has(c.grade));
  }

  deck = base;
  idx = 0;

  deck.length === 0 ? renderEmpty(t) : render();
}

// ====== カード操作 ======
btnFlip.addEventListener("click", () => {
  showBack = !showBack;
  render();
  scheduleSave();
});

btnPrev.addEventListener("click", () => {
  if (!deck.length) return;
  idx = (idx - 1 + deck.length) % deck.length;
  showBack = false;
  render();
  scheduleSave();
});

btnNext.addEventListener("click", () => {
  if (!deck.length) return;
  idx = (idx + 1) % deck.length;
  showBack = false;
  render();
  scheduleSave();
});

btnShuffle.addEventListener("click", () => {
  if (!deck.length) return;
  shuffle(deck);
  idx = 0;
  showBack = false;
  render();
  scheduleSave();
});

// ====== 評価(A/B/C)更新：更新だけ（裏表示・自動遷移はしない） ======
btnA.addEventListener("click", () => updateGradeOnly("A"));
btnB.addEventListener("click", () => updateGradeOnly("B"));
btnC.addEventListener("click", () => updateGradeOnly("C"));

function updateGradeOnly(g) {
  if (!deck.length) return;

  const c = deck[idx];

  // grade更新（最終更新が評価値）
  c.grade = g;

  // 書き出し用に、元の行データにもgradeを更新
  const r = csvRows[c._rowIndex];
  r.grade = g;

  // 端末内保存（任意）
  grades[c.id] = g;
  saveGrades(grades);

  // A/B/Cを押したら、カードの裏面を表示する
  // すでに表示されている場合は、そのまま
  showBack = true;

  // 表示更新
  // ※カード位置 idx は変えない
  // ※自動で次へ進まない
  render();

  // 途中経過を保存
  scheduleSave();
}


// ====== 端末内評価リセット（表データのgradeは変更しない） ======
btnResetStats.addEventListener("click", () => {
  if (!confirm("端末内に保存した評価（A/B/C）を削除します。よいですか？\n※読み込んだデータのgrade列は変更されません")) return;
  grades = {};
  saveGrades(grades);
  renderStats();
  scheduleSave();
});

// ====== Excel書き出し（grade列を更新して .xlsx で出力） ======
btnExport.addEventListener("click", () => {
  if (!csvRows.length) {
    alert("先にCSV/XLSXを読み込んでください。");
    return;
  }

  if (typeof XLSX === "undefined") {
    alert("Excel書き出し用ライブラリ（SheetJS）が読み込まれていません。");
    return;
  }

  // 入力にgrade列が無ければ追加
  const headers = [...csvHeaders];
  if (!headers.includes("grade")) headers.push("grade");

  // Excel出力用の2次元配列を作成
  const outRows = [headers];

  for (const r of csvRows) {
    outRows.push(headers.map(h => (r[h] ?? "")));
  }

  // 2次元配列 → ワークシート
  const ws = XLSX.utils.aoa_to_sheet(outRows);

  // 列幅を少し見やすくする（任意）
  ws["!cols"] = headers.map(h => {
    if (h === "front" || h === "back") return { wch: 40 };
    if (h === "tag") return { wch: 18 };
    if (h === "grade") return { wch: 10 };
    return { wch: 14 };
  });

  // ワークブック作成
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "cards");

  // Excelファイルとしてダウンロード
  XLSX.writeFile(wb, "cards_updated.xlsx");
});





// ====== 描画 ======
function render() {
  const c = deck[idx];

  counter.textContent = `${idx + 1} / ${deck.length}`;
  tagLabel.textContent = c.tag ? `#${c.tag}` : "";

  // 右上に grade 表示（tagの右側）
  gradeLabel.textContent = c.grade ? `Grade:${c.grade}` : "Grade:-";

  face.textContent = c.front;
  back.textContent = c.back;

  // invisible のみで表示制御（位置はズレない）
  back.classList.toggle("invisible", !showBack);

  btnFlip.textContent = showBack ? "表に戻す" : "裏を見る";

  renderStats();
}

function renderEmpty(tag) {
  counter.textContent = "0 / 0";
  tagLabel.textContent = tag ? `#${tag}` : "";
  gradeLabel.textContent = "";

  face.textContent = "該当するカードがありません";
  back.textContent = "";
  back.classList.add("invisible");

  renderStats();
}

function renderStats() {
  if (!allCards.length) {
    statsBox.textContent = "CSV/XLSX未読込";
    return;
  }

  let A = 0, B = 0, C = 0, U = 0;
  for (const c of allCards) {
    if (c.grade === "A") A++;
    else if (c.grade === "B") B++;
    else if (c.grade === "C") C++;
    else U++;
  }

  const gf = (gradeFilter && gradeFilter.size > 0) ? ` / 出題:${[...gradeFilter].join(",")}` : "";
  statsBox.textContent = `現在評価：A ${A} / B ${B} / C ${C} / 未設定 ${U}${gf}`;
}

// ====== 進捗保存・復元（今回追加） ======
function scheduleSave() {
  if (!lastDatasetSig) return; // まだデータ未読込
  if (saveTimer) clearTimeout(saveTimer);
  saveTimer = setTimeout(() => {
    saveTimer = null;
    saveStateNow();
  }, SAVE_DEBOUNCE_MS);
}

function saveStateNow() {
  if (!lastDatasetSig) return; // まだデータ未読込
  const state = {
    v: 2,
    savedAt: Date.now(),
    datasetSig: lastDatasetSig,

    // フィルタ
    tagFilter: (tagFilterInput.value || "").trim(),
    gradeChecks: { A: !!fA.checked, B: !!fB.checked, C: !!fC.checked },
    gradeFilterMode: !!gradeFilterMode, // 「評価で出題」を押して適用中か

    // デッキ順・現在位置
    deckIds: Array.isArray(deck) ? deck.map(c => c.id) : [],
    idx: Number.isFinite(idx) ? idx : 0
  };

  try {
    localStorage.setItem(STATE_KEY, JSON.stringify(state));
  } catch (e) {
    // 容量不足などで保存できない場合がある
    console.warn("Failed to save state:", e);
  }
}

function loadState() {
  try {
    const raw = localStorage.getItem(STATE_KEY);
    if (!raw) return null;
    const s = JSON.parse(raw);
    if (!s || !s.datasetSig) return null;
    return s;
  } catch {
    return null;
  }
}

function restoreFromState(s) {
  // フィルタUIの復元
  tagFilterInput.value = s.tagFilter || "";
  const checks = s.gradeChecks || {};
  fA.checked = checks.A !== false; // 未設定ならtrue寄り（以前のデフォルト）
  fB.checked = checks.B !== false;
  fC.checked = checks.C !== false;

  // フィルタモードの復元
  gradeFilterMode = !!s.gradeFilterMode;
  if (gradeFilterMode) {
    gradeFilter = readGradeFilter();
  } else {
    gradeFilter = null;
  }

  // フィルタ適用して deck を作る
  const t = (tagFilterInput.value || "").trim();
  let base = t ? allCards.filter(c => c.tag === t) : [...allCards];
  if (gradeFilter && gradeFilter.size > 0) {
    base = base.filter(c => gradeFilter.has(c.grade));
  }
  deck = base;

  // デッキ順の復元（保存されたdeckIds順に並び替え）
  const deckIds = Array.isArray(s.deckIds) ? s.deckIds : [];
  if (deckIds.length && deck.length) {
    const map = new Map(deck.map(c => [c.id, c]));
    const ordered = [];
    for (const id of deckIds) {
      const c = map.get(id);
      if (c) ordered.push(c);
    }
    // 新規/漏れがあれば後ろに付ける
    for (const c of deck) {
      if (!deckIds.includes(c.id)) ordered.push(c);
    }
    deck = ordered;
  }

  // idx復元
  const savedIdx = Number.isFinite(s.idx) ? s.idx : 0;
  idx = deck.length ? Math.max(0, Math.min(savedIdx, deck.length - 1)) : 0;

  showBack = false;
  deck.length === 0 ? renderEmpty(t) : render();
}

// ====== データ一致判定用の簡易シグネチャ ======
function computeDatasetSignature(headers, rows) {
  // 安価に「同じファイル内容か」を判定するためのシグネチャ
  // 先頭・末尾のid/front/back/tag/gradeと件数・ヘッダで作る
  const h = Array.isArray(headers) ? headers.join("|") : "";
  const n = Array.isArray(rows) ? rows.length : 0;

  const pick = (r) => {
    if (!r) return "";
    const id = String(r.id ?? "").trim();
    const front = String(r.front ?? "").trim();
    const back = String(r.back ?? "").trim();
    const tag = String(r.tag ?? "").trim();
    const grade = String(r.grade ?? "").trim();
    return `${id}#${front}#${back}#${tag}#${grade}`;
  };

  const first = n ? pick(rows[0]) : "";
  const mid = n ? pick(rows[Math.floor(n / 2)]) : "";
  const last = n ? pick(rows[n - 1]) : "";

  // 文字列を軽くハッシュ化
  const raw = `${h}||${n}||${first}||${mid}||${last}`;
  return simpleHash(raw);
}

function simpleHash(str) {
  // 軽量なハッシュ（FNV-1a風）
  let h = 2166136261;
  for (let i = 0; i < str.length; i++) {
    h ^= str.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return (h >>> 0).toString(16);
}

// ====== CSVパース（改行対応・ヘッダ保持） ======
function parseCsvWithHeaders(text) {
  const rows = [];
  let row = [];
  let cell = "";
  let inQuotes = false;

  text = text.replace(/\r\n/g, "\n").replace(/\r/g, "\n");

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    const next = text[i + 1];

    if (ch === '"') {
      if (inQuotes && next === '"') { cell += '"'; i++; }
      else inQuotes = !inQuotes;
    } else if (ch === "," && !inQuotes) {
      row.push(cell); cell = "";
    } else if (ch === "\n" && !inQuotes) {
      row.push(cell); rows.push(row);
      row = []; cell = "";
    } else {
      cell += ch;
    }
  }
  row.push(cell); rows.push(row);

  if (rows.length === 0) return { headers: [], rows: [] };

  const headers = rows[0].map(h => String(h ?? "").trim());
  const out = [];

  for (let i = 1; i < rows.length; i++) {
    if (rows[i].length === 1 && rows[i][0] === "") continue;
    const obj = {};
    for (let j = 0; j < headers.length; j++) obj[headers[j]] = rows[i][j] ?? "";
    out.push(obj);
  }
  return { headers, rows: out };
}

// ====== 正規化 ======
function normId(rawId, i) {
  const s = String(rawId ?? "").trim();
  return s || String(i + 1);
}
function normGrade(g) {
  const s = String(g ?? "").trim().toUpperCase();
  return (s === "A" || s === "B" || s === "C") ? s : "";
}

// ====== ユーティリティ ======
function shuffle(a) {
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
}
function rowsToCsv(rows) {
  const esc = (v) => {
    const s = String(v ?? "");
    return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  return rows.map(r => r.map(esc).join(",")).join("\n");
}
function downloadCsv(csvText, filename) {
  const blob = new Blob([csvText], { type: "text/csv;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

// ====== localStorage（任意） ======
function loadGrades() {
  try { return JSON.parse(localStorage.getItem(GRADES_KEY) || "{}"); }
  catch { return {}; }
}
function saveGrades(obj) {
  localStorage.setItem(GRADES_KEY, JSON.stringify(obj));
}

// ====== PWA登録（サービスワーカー） ======
if ("serviceWorker" in navigator) {
  window.addEventListener("load", () => {
    navigator.serviceWorker.register("./sw.js").catch(() => {});
  });
}
