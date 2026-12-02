/**
 * 総監キーワード4択学習アプリ(ES6)
 *
 * 構成
 *   1. 定数
 *   2. LocalStorage
 *   3. データ読込(Excel → JSON 変換)
 *   4. DOM ヘルパー
 *   5. 画面切替
 *   6. 開始画面(範囲・問題数・模試)
 *   7. 出題・解答
 *   8. 結果・レビュー
 *   9. 履歴 / 成績分析 / 苦手ランキング
 *  10. 起動処理
 */
'use strict';

/* =========================================================
   1. 定数
   ========================================================= */
const EXCEL_URL = './assets/keywords.xlsx';
// Excel を差し替えたら数字を上げる(次回起動時に JSON を作り直す)
const DATA_VERSION = 1;
const REQUIRED_COLUMNS = ['QuestionID', 'MajorCategory', 'MinorCategory', 'Keyword', 'Definition', 'Description'];

const KEY = {
  data: 'soukan.data',         // Excel から変換した JSON
  review: 'soukan.review',     // 要復習の QuestionID 配列
  history: 'soukan.history',   // 学習履歴
  category: 'soukan.category', // 大分類別の累計 { 大分類: {asked, correct} }
  wrong: 'soukan.wrong',       // 誤答回数 { QuestionID: 回数 }
  settings: 'soukan.settings', // 開始画面の選択状態
};

const QUESTION_COUNTS = [10, 20, 30, 50, 100];
const MOCK_COUNT = 50;
const MOCK_MINUTES = 60;
const HISTORY_LIMIT = 500;
const CORRECT_DELAY_MS = 1000;
const NUMBERS = ['①', '②', '③', '④'];

/* =========================================================
   2. LocalStorage
   保存できない環境(容量超過・制限モード等)でも
   アプリが止まらないよう、メモリにも保持する
   ========================================================= */
const memory = new Map();
let storageWarned = false;

const store = {
  get(key, fallback) {
    if (memory.has(key)) return memory.get(key);
    try {
      const raw = localStorage.getItem(key);
      if (raw === null) return fallback;
      const value = JSON.parse(raw);
      // 壊れたデータ(型違い)は初期値に置き換える
      const sameType = value !== null
        && typeof value === typeof fallback
        && Array.isArray(value) === Array.isArray(fallback);
      return fallback === null || sameType ? value : fallback;
    } catch (err) {
      console.warn('読み込みに失敗:', key, err);
      return fallback;
    }
  },
  set(key, value) {
    try {
      localStorage.setItem(key, JSON.stringify(value));
      memory.delete(key);
    } catch (err) {
      console.warn('保存に失敗:', key, err);
      memory.set(key, value);
      if (!storageWarned) {
        storageWarned = true;
        toast('端末に保存できません。このままでも学習できますが、閉じると記録が消えます。');
      }
    }
  },
};

/* =========================================================
   3. データ読込(Excel → JSON 変換)
   ========================================================= */
let questions = [];          // 全問題
let byId = new Map();        // QuestionID → 問題

/** セル値を前後の空白を除いた文字列にする */
const cellText = (v) => (v === undefined || v === null ? '' : String(v).trim());

/** Excel(ArrayBuffer)を問題の配列に変換する */
function parseExcel(buffer) {
  if (!window.XLSX) throw new Error('Excel読込ライブラリ(assets/xlsx.mini.min.js)を読み込めません。');
  const book = XLSX.read(buffer, { type: 'array' });
  const result = [];
  const seen = new Set();
  let skipped = 0;
  let foundSheet = false;

  // 必要な列を持つシートをすべて読み込む
  book.SheetNames.forEach((name) => {
    const rows = XLSX.utils.sheet_to_json(book.Sheets[name], { header: 1, defval: '' });
    if (!rows.length) return;
    const header = rows[0].map(cellText);
    if (!REQUIRED_COLUMNS.every((c) => header.includes(c))) return;
    foundSheet = true;
    const col = Object.fromEntries(REQUIRED_COLUMNS.map((c) => [c, header.indexOf(c)]));

    rows.slice(1).forEach((row) => {
      if (row.every((v) => cellText(v) === '')) return; // 空行
      const q = {
        id: cellText(row[col.QuestionID]),
        major: cellText(row[col.MajorCategory]),
        minor: cellText(row[col.MinorCategory]),
        keyword: cellText(row[col.Keyword]),
        definition: cellText(row[col.Definition]),
        description: cellText(row[col.Description]),
      };
      // 出題に必須の項目が欠けた行、ID が重複した行は除外
      if (!q.id || !q.major || !q.minor || !q.keyword || !q.definition || seen.has(q.id)) {
        skipped += 1;
        return;
      }
      seen.add(q.id);
      result.push(q);
    });
  });

  if (!foundSheet) throw new Error(`必要な列がありません:${REQUIRED_COLUMNS.join(', ')}`);
  if (!result.length) throw new Error('Excelに出題できるデータがありません。');
  if (skipped) toast(`不備のある ${skipped} 行を除外して読み込みました。`);
  return result;
}

/** 保存済み JSON があれば使い、なければ Excel を取得して変換する */
async function loadQuestions() {
  const cached = store.get(KEY.data, null);
  if (cached && cached.version === DATA_VERSION && Array.isArray(cached.questions) && cached.questions.length
      && cached.questions.every((q) => q && q.id && q.major && q.minor && q.keyword && q.definition)) {
    return cached.questions;
  }
  let response;
  try {
    response = await fetch(EXCEL_URL);
  } catch (err) {
    throw new Error('Excelファイルを取得できません。通信状態を確認してください。');
  }
  if (!response.ok) throw new Error(`Excelファイルを取得できません(HTTP ${response.status})。`);
  const list = parseExcel(await response.arrayBuffer());
  store.set(KEY.data, { version: DATA_VERSION, questions: list });
  return list;
}

/** 読込失敗画面(再読込と、Excel ファイルの手動選択) */
function showLoadError(err) {
  console.error(err);
  const input = el('input', { type: 'file', accept: '.xlsx', id: 'file', hidden: true });
  input.addEventListener('change', async () => {
    const file = input.files[0];
    if (!file) return;
    try {
      const list = parseExcel(await file.arrayBuffer());
      store.set(KEY.data, { version: DATA_VERSION, questions: list });
      start(list);
    } catch (e) {
      showLoadError(e);
    }
  });
  render([
    el('div', { class: 'card mine' },
      el('h2', { text: 'データを読み込めませんでした' }),
      el('p', { text: err.message || String(err) }),
      el('p', { class: 'sub', text: 'index.html を直接開いた場合は、下のボタンで assets/keywords.xlsx を選んでください。' })),
    el('div', { class: 'stack' },
      button('再読み込み', () => location.reload(), 'primary'),
      button('Excelファイルを選ぶ', () => input.click()),
      input),
  ]);
}

/* =========================================================
   4. DOM ヘルパー
   文字列は textContent で入れる(HTML として解釈させない)
   ========================================================= */
const $ = (selector) => document.querySelector(selector);

function el(tag, attrs = {}, ...children) {
  const node = document.createElement(tag);
  Object.entries(attrs).forEach(([name, value]) => {
    if (name === 'text') node.textContent = value;
    else if (name === 'class') node.className = value;
    else if (name.startsWith('on')) node.addEventListener(name.slice(2), value);
    else if (value === true) node.setAttribute(name, '');
    else if (value !== false && value !== undefined) node.setAttribute(name, value);
  });
  children.flat().forEach((c) => { if (c !== null && c !== undefined && c !== false) node.append(c); });
  return node;
}

const button = (label, onClick, className = '', attrs = {}) =>
  el('button', { type: 'button', class: className, text: label, onclick: onClick, ...attrs });

let toastTimer = 0;
function toast(message) {
  const box = $('#toast');
  box.textContent = message;
  box.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { box.hidden = true; }, 4500);
}

/** Fisher–Yates シャッフル(元の配列は変更しない) */
function shuffle(array) {
  const a = array.slice();
  for (let i = a.length - 1; i > 0; i -= 1) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

const percent = (correct, total) => (total ? Math.round((correct / total) * 1000) / 10 : 0);

/* ---- 要復習 ---- */
// 現在のデータに存在する ID のみ有効にする
const reviewIds = () => store.get(KEY.review, []).filter((id) => byId.has(id));

/** ★要復習ボタン(押すたびに登録/解除)。onChange は切替後に呼ばれる */
function starButton(id, onChange) {
  const btn = button('', () => {
    const set = new Set(store.get(KEY.review, []));
    if (set.has(id)) set.delete(id); else set.add(id);
    store.set(KEY.review, [...set]);
    // 同じ問題のボタンが複数あっても表示をそろえる
    document.querySelectorAll('button.star').forEach((b) => { if (b.dataset.id === id) paint(b); });
    if (onChange) onChange();
  }, 'star', { 'data-id': id });
  function paint(b) {
    const on = store.get(KEY.review, []).includes(id);
    b.textContent = on ? '★ 要復習(登録中)' : '☆ 要復習に追加';
    b.setAttribute('aria-pressed', String(on));
  }
  paint(btn);
  return btn;
}

/* =========================================================
   5. 画面切替
   ========================================================= */
let chart = null;
let currentScreen = '';

/** 本文と下部ボタンを描き替える */
function render(content, { actions = [], tab = '', title = '総監キーワード', screen = tab, keepScroll = false } = {}) {
  if (chart) { chart.destroy(); chart = null; }
  currentScreen = screen;
  const y = window.scrollY;
  $('#title').textContent = title;
  $('#view').replaceChildren(...content.flat().filter(Boolean));

  const bar = $('#actionbar');
  bar.replaceChildren(...actions);
  bar.hidden = !actions.length;

  const tabs = $('#tabs');
  tabs.hidden = !tab;
  document.body.classList.toggle('has-tabs', Boolean(tab));
  tabs.querySelectorAll('button').forEach((b) => {
    if (b.dataset.tab === tab) b.setAttribute('aria-current', 'page');
    else b.removeAttribute('aria-current');
  });

  // 固定エリアの高さだけ本文の下に余白を作る
  const height = (bar.hidden ? 0 : bar.offsetHeight) + (tabs.hidden ? 0 : tabs.offsetHeight);
  document.documentElement.style.setProperty('--bottom', `${height}px`);
  window.scrollTo(0, keepScroll ? y : 0);
}

/* =========================================================
   6. 開始画面
   ========================================================= */
/** 大分類 → 小分類 → 問題数 の一覧(Excel の内容から動的に作る) */
function categoryTree() {
  const tree = new Map();
  questions.forEach((q) => {
    if (!tree.has(q.major)) tree.set(q.major, new Map());
    const minors = tree.get(q.major);
    minors.set(q.minor, (minors.get(q.minor) || 0) + 1);
  });
  const compare = (a, b) => a.localeCompare(b, 'ja', { numeric: true });
  return [...tree.entries()]
    .sort(([a], [b]) => compare(a, b))
    .map(([major, minors]) => [major, [...minors.entries()].sort(([a], [b]) => compare(a, b))]);
}

const minorKey = (major, minor) => `${major}\u0001${minor}`;

function loadSettings() {
  const s = store.get(KEY.settings, {});
  return {
    offMajors: new Set(Array.isArray(s.offMajors) ? s.offMajors : []), // 外した大分類
    offMinors: new Set(Array.isArray(s.offMinors) ? s.offMinors : []), // 外した小分類
    count: QUESTION_COUNTS.includes(s.count) ? s.count : 20,
    mock: s.mock === true,
  };
}

function saveSettings(s) {
  store.set(KEY.settings, {
    offMajors: [...s.offMajors], offMinors: [...s.offMinors], count: s.count, mock: s.mock,
  });
}

/** 選択中の範囲に含まれる問題 */
const selectedPool = (s) => questions.filter(
  (q) => !s.offMajors.has(q.major) && !s.offMinors.has(minorKey(q.major, q.minor)),
);

function checkRow(label, checked, onChange, count, type = 'checkbox', name = undefined) {
  const input = el('input', { type, name, onchange: (e) => onChange(e.target.checked) });
  input.checked = checked;
  return el('label', { class: 'check' }, input, el('span', { text: label }),
    count === undefined ? null : el('span', { class: 'count', text: `${count}問` }));
}

function showHome(keepScroll = false) {
  const s = loadSettings();
  const tree = categoryTree();
  const update = () => { saveSettings(s); showHome(true); };
  const toggle = (set, key, on) => { if (on) set.delete(key); else set.add(key); update(); };

  // --- 大分類 ---
  const majors = tree.map(([major, minors]) => checkRow(
    major, !s.offMajors.has(major), (on) => toggle(s.offMajors, major, on),
    minors.reduce((sum, [, n]) => sum + n, 0),
  ));

  // --- 小分類(選んだ大分類の分だけ表示) ---
  const minorBlocks = tree.filter(([major]) => !s.offMajors.has(major)).map(([major, minors]) => {
    const keys = minors.map(([minor]) => minorKey(major, minor));
    const onCount = keys.filter((k) => !s.offMinors.has(k)).length;
    const details = el('details', { 'data-major': major },
      el('summary', {}, el('span', { text: `${major}(${onCount}/${keys.length})` })),
      el('div', { class: 'body' },
        el('div', { class: 'row' },
          button('すべて選択', () => { keys.forEach((k) => s.offMinors.delete(k)); update(); }),
          button('すべて解除', () => { keys.forEach((k) => s.offMinors.add(k)); update(); })),
        minors.map(([minor, n]) => checkRow(
          minor, !s.offMinors.has(minorKey(major, minor)),
          (on) => toggle(s.offMinors, minorKey(major, minor), on), n,
        ))));
    details.open = openMinors.has(major);
    details.addEventListener('toggle', () => {
      if (details.open) openMinors.add(major); else openMinors.delete(major);
    });
    return details;
  });

  // --- 問題数・模試 ---
  const pool = selectedPool(s);
  const countRows = QUESTION_COUNTS.map((n) => {
    const row = checkRow(`${n}問`, !s.mock && s.count === n, () => { s.count = n; update(); }, undefined, 'radio', 'count');
    row.querySelector('input').disabled = s.mock;
    return row;
  });
  const mockRow = checkRow(`模試モード(${MOCK_COUNT}問・${MOCK_MINUTES}分)`, s.mock, (on) => { s.mock = on; update(); });

  // --- 開始ボタン ---
  const wanted = s.mock ? MOCK_COUNT : s.count;
  const actual = Math.min(wanted, pool.length);
  let note = `対象 ${pool.length}問`;
  let disabled = false;
  if (!pool.length) {
    note = '出題範囲を選択してください';
    disabled = true;
  } else if (s.mock && pool.length < MOCK_COUNT) {
    note = `模試には${MOCK_COUNT}問以上必要です(現在 ${pool.length}問)`;
    disabled = true;
  } else if (pool.length < wanted) {
    note = `対象が少ないため ${actual}問を出題します`;
  }
  const startBtn = button(
    s.mock ? '模試を開始' : `${disabled ? '' : `${actual}問で`}開始`,
    () => startQuiz(shuffle(selectedPool(s)).slice(0, actual), { mode: s.mock ? '模試' : '通常' }),
    'primary', { id: 'start', disabled },
  );

  const reviews = reviewIds().length;
  const installHint = !('serviceWorker' in navigator) && location.protocol.startsWith('http')
    ? el('p', { class: 'sub', text: 'オフラインで使うには、共有メニューから「ホーム画面に追加」して、そのアイコンから一度起動してください。' })
    : null;

  render([
    el('h2', { text: '大分類選択' }), ...majors,
    el('h2', { text: '小分類選択' }),
    minorBlocks.length ? minorBlocks : el('p', { class: 'sub', text: '大分類を選ぶと表示されます。' }),
    el('h2', { text: '問題数選択' }), el('div', { class: 'counts' }, countRows),
    el('h2', { text: '模試モード' }), mockRow,
    el('h2', { text: '要復習' }),
    button(`★ 要復習だけ出題(${reviews}問)`, startReview, '', { disabled: !reviews }),
    el('p', { class: 'sub', text: `全${questions.length}問を収録しています。` }),
    installHint,
  ], { tab: 'home', keepScroll, actions: [el('p', { class: 'sub', text: note, style: 'margin:0 auto' }), startBtn] });
}
const openMinors = new Set(); // 開いている小分類アコーディオン

/* =========================================================
   7. 出題・解答
   ========================================================= */
let quiz = null;       // 実施中の試験
let timerId = 0;       // 模試タイマー
let advanceId = 0;     // 正解後の自動送り

/**
 * 4択を作る:正解 + 同じ大分類の誤答3件
 * 同じキーワードや同じ文章の定義は「正解が2つ」になるため除外する
 */
function makeChoices(q) {
  const normalize = (t) => t.normalize('NFKC').replace(/[\s。、.,]/g, '');
  const usedText = new Set([normalize(q.definition)]);
  const keyword = normalize(q.keyword);
  const wrong = [];
  const candidates = shuffle(questions.filter((x) => x.major === q.major && x.id !== q.id));
  for (const c of candidates) {
    const text = normalize(c.definition);
    if (normalize(c.keyword) === keyword || usedText.has(text)) continue;
    usedText.add(text);
    wrong.push(c.definition);
    if (wrong.length === 3) break;
  }
  return shuffle([q.definition, ...wrong]);
}

function startQuiz(list, { mode }) {
  if (!list.length) { toast('出題できる問題がありません。'); return; }
  stopTimers();
  quiz = {
    mode,
    items: shuffle(list).map((q) => ({ q, choices: makeChoices(q), answer: null })),
    index: 0,
    finished: false,
    timedOut: false,
    deadline: mode === '模試' ? Date.now() + MOCK_MINUTES * 60 * 1000 : null,
  };
  if (quiz.deadline) {
    $('#timer').hidden = false;
    tick();
    timerId = setInterval(tick, 500);
  }
  showQuestion();
}

const startReview = () => startQuiz(reviewIds().map((id) => byId.get(id)), { mode: '要復習' });

/** 残り時間の更新。終了時刻との差で計算するので、画面を離れてもずれない */
function tick() {
  if (!quiz || quiz.finished || !quiz.deadline) return;
  const rest = Math.max(0, Math.ceil((quiz.deadline - Date.now()) / 1000));
  const timer = $('#timer');
  timer.textContent = `残り ${String(Math.floor(rest / 60)).padStart(2, '0')}:${String(rest % 60).padStart(2, '0')}`;
  timer.classList.toggle('warn', rest <= 300);
  if (rest === 0) {
    quiz.timedOut = true;
    finishQuiz();
  }
}

function stopTimers() {
  clearInterval(timerId);
  clearTimeout(advanceId);
  $('#timer').hidden = true;
  $('#correct').hidden = true;
}

function showQuestion() {
  const { items, index } = quiz;
  const item = items[index];
  const choices = item.choices.map((text, i) => el('button', {
    type: 'button', class: 'choice', onclick: () => answer(i),
  }, el('b', { text: NUMBERS[i] }), el('span', { text })));

  render([
    el('div', { class: 'progress' },
      el('span', { text: `第${index + 1}問 / ${items.length}問` }),
      el('span', { text: quiz.mode })),
    el('progress', { max: items.length, value: index, 'aria-label': '進み具合' }),
    el('div', { class: 'card' }, el('p', { class: 'keyword', text: item.q.keyword })),
    el('div', { class: 'stack' }, choices),
    button('中断してホームへ', abortQuiz),
  ], { title: '問題', screen: 'question', actions: [starButton(item.q.id)] });
}

function abortQuiz() {
  if (!window.confirm('試験を中断しますか?\n今回の成績は記録されません。')) return;
  // 確認中に時間切れになった場合は結果画面を優先する
  if (!quiz || quiz.finished) return;
  stopTimers();
  quiz = null;
  showHome();
}

function answer(choiceIndex) {
  if (!quiz || quiz.finished) return;
  if (quiz.deadline && Date.now() >= quiz.deadline) { tick(); return; }
  const item = quiz.items[quiz.index];
  if (item.answer !== null) return; // 連打対策
  item.answer = item.choices[choiceIndex];

  if (item.answer === item.q.definition) {
    $('#correct').hidden = false;
    advanceId = setTimeout(next, CORRECT_DELAY_MS);
  } else {
    showWrong(item);
  }
}

function showWrong(item) {
  const openedAt = Date.now();
  const last = quiz.index === quiz.items.length - 1;
  const block = (heading, text, className = '') =>
    el('div', { class: `card ${className}` }, el('h3', { text: heading }), el('p', { text }));

  render([
    el('p', { class: 'verdict ng', text: '× 不正解' }),
    el('p', { class: 'keyword', text: item.q.keyword }),
    block('あなたの回答', `${NUMBERS[item.choices.indexOf(item.answer)]} ${item.answer}`, 'mine'),
    block('正解(Definition)', `${NUMBERS[item.choices.indexOf(item.q.definition)]} ${item.q.definition}`, 'right'),
    block('解説(Description)', item.q.description || '(解説はありません)'),
  ], {
    title: '解答',
    screen: 'wrong',
    actions: [
      starButton(item.q.id),
      // 選択肢のタップがそのまま「次へ」に伝わらないよう少し待つ
      button(last ? '次へ(結果を見る)' : '次へ', () => { if (Date.now() - openedAt > 350) next(); }, 'primary'),
    ],
  });
}

function next() {
  clearTimeout(advanceId);
  $('#correct').hidden = true;
  if (!quiz || quiz.finished) return;
  quiz.index += 1;
  if (quiz.index >= quiz.items.length) finishQuiz();
  else showQuestion();
}

/* =========================================================
   8. 結果・レビュー
   ========================================================= */
const isCorrect = (item) => item.answer === item.q.definition;

function finishQuiz() {
  if (!quiz || quiz.finished) return;
  quiz.finished = true;
  stopTimers();
  record(quiz);
  showResult();
}

/** 履歴・大分類別成績・誤答回数を保存する(1試験につき1回) */
function record({ items, mode }) {
  const total = items.length;
  const correct = items.filter(isCorrect).length;

  const history = store.get(KEY.history, []);
  history.unshift({ date: new Date().toISOString(), mode, total, correct, rate: percent(correct, total) });
  store.set(KEY.history, history.slice(0, HISTORY_LIMIT));

  // 分析と苦手は「実際に回答した問題」だけを数える(時間切れの未回答は除く)
  const category = store.get(KEY.category, {});
  const wrong = store.get(KEY.wrong, {});
  items.filter((i) => i.answer !== null).forEach((item) => {
    const c = category[item.q.major] || { asked: 0, correct: 0 };
    c.asked += 1;
    if (isCorrect(item)) c.correct += 1;
    else wrong[item.q.id] = (wrong[item.q.id] || 0) + 1;
    category[item.q.major] = c;
  });
  store.set(KEY.category, category);
  store.set(KEY.wrong, wrong);
}

function showResult() {
  const { items, timedOut } = quiz;
  const correct = items.filter(isCorrect).length;
  const missed = items.filter((i) => !isCorrect(i));
  const unanswered = items.filter((i) => i.answer === null).length;

  const retry = button(
    `間違えた問題だけ再挑戦(${missed.length}問)`,
    () => startQuiz(missed.map((i) => i.q), { mode: '再挑戦' }),
    'primary', { disabled: !missed.length },
  );
  const reviewBtn = button('', startReview);
  const paintReview = () => {
    const n = reviewIds().length;
    reviewBtn.textContent = `★ 要復習だけ出題(${n}問)`;
    reviewBtn.disabled = !n;
  };
  paintReview();

  // 全問題レビュー(アコーディオン)
  const review = items.map((item, i) => {
    const ok = isCorrect(item);
    const status = ok ? '○' : item.answer === null ? '未' : '×';
    return el('details', {},
      el('summary', {},
        el('span', { class: `mark ${ok ? 'ok' : 'ng'}`, text: status }),
        el('span', { text: `${i + 1}. ${item.q.keyword}` })),
      el('div', { class: 'body' },
        el('h3', { text: 'Keyword' }), el('p', { text: item.q.keyword }),
        el('h3', { text: '正解Definition' }), el('p', { text: item.q.definition }),
        !ok && item.answer !== null ? [el('h3', { text: 'あなたの回答' }), el('p', { class: 'ng', text: item.answer })] : null,
        el('h3', { text: 'Description' }), el('p', { text: item.q.description || '(解説はありません)' }),
        starButton(item.q.id, paintReview)));
  });

  render([
    timedOut ? el('p', { class: 'verdict ng', text: '時間切れで終了しました' }) : null,
    el('div', { class: 'card score' },
      el('h2', { text: '結果' }),
      el('strong', { text: `${items.length}問中${correct}問正解` }),
      el('strong', { text: `正答率 ${percent(correct, items.length)}%` }),
      unanswered ? el('p', { class: 'sub', text: `未回答 ${unanswered}問(再挑戦に含みます)` }) : null),
    el('div', { class: 'stack actions-2' }, retry, reviewBtn),
    el('h2', { text: '全問題レビュー' }),
    review,
  ], { title: '結果', screen: 'result', actions: [button('ホームへ戻る', () => { quiz = null; showHome(); })] });
}

/* =========================================================
   9. 履歴 / 成績分析 / 苦手ランキング
   ========================================================= */
/** 確認してから記録を削除するボタン */
const resetButton = (label, key, empty, redraw) => button(label, () => {
  if (!window.confirm(`${label}します。元に戻せません。よろしいですか?`)) return;
  store.set(key, empty);
  redraw();
}, 'danger');

function showHistory() {
  const history = store.get(KEY.history, []).filter((h) => h && h.date);
  const rows = history.map((h) => el('div', { class: 'card' },
    el('h3', { text: `${new Date(h.date).toLocaleString('ja-JP', { dateStyle: 'medium', timeStyle: 'short' })}・${h.mode || '通常'}` }),
    el('p', { text: `問題数 ${h.total}問/正答数 ${h.correct}問/正答率 ${h.rate}%` })));

  render([
    el('h2', { text: '学習履歴' }),
    history.length ? rows : el('p', { class: 'sub', text: 'まだ履歴がありません。試験を最後まで終えると記録されます。' }),
    history.length ? resetButton('履歴をすべて削除', KEY.history, [], showHistory) : null,
  ], { tab: 'history', title: '履歴' });
}

function showAnalysis() {
  const category = store.get(KEY.category, {});
  const data = categoryTree().map(([major]) => {
    const c = category[major] || { asked: 0, correct: 0 };
    return { major, asked: c.asked, correct: c.correct, rate: percent(c.correct, c.asked) };
  });
  const hasData = data.some((d) => d.asked);
  const canvas = el('canvas', { role: 'img', 'aria-label': '大分類別の正答率グラフ。数値は下の表を参照' });

  const table = el('table', {},
    el('thead', {}, el('tr', {}, ['大分類', '出題数', '正答数', '正答率'].map((t) => el('th', { text: t })))),
    el('tbody', {}, data.map((d) => el('tr', {},
      el('td', { text: d.major }),
      el('td', { text: String(d.asked) }),
      el('td', { text: String(d.correct) }),
      el('td', { text: d.asked ? `${d.rate}%` : '—' })))));

  render([
    el('h2', { text: '成績分析(大分類別の正答率)' }),
    hasData ? el('div', { class: 'card chartbox' }, canvas)
      : el('p', { class: 'sub', text: 'まだデータがありません。試験を終えると集計されます。' }),
    table,
    el('p', { class: 'sub', text: '回答した問題の累計です。' }),
    hasData ? resetButton('分析データを削除', KEY.category, {}, showAnalysis) : null,
  ], { tab: 'analysis', title: '分析' });

  if (hasData) drawChart(canvas, data);
}

function drawChart(canvas, data) {
  if (!window.Chart) {
    canvas.parentElement.replaceChildren(el('p', { text: 'グラフを表示できません。下の表を確認してください。' }));
    return;
  }
  try {
    const css = getComputedStyle(document.documentElement);
    const color = (name) => css.getPropertyValue(name).trim();
    const font = { size: 18 };
    chart = new Chart(canvas, {
      type: 'bar',
      data: {
        // 番号を省き、長い分類名は2行にしてスマホでも読めるようにする
        labels: data.map((d) => {
          const m = d.major.match(/^\d+[.．]\s*(.+)$/);
          const name = m ? m[1] : d.major;
          return name.length > 4 ? [name.slice(0, -2), name.slice(-2)] : name;
        }),
        datasets: [{ label: '正答率(%)', data: data.map((d) => d.rate), backgroundColor: color('--primary'), borderRadius: 6 }],
      },
      options: {
        indexAxis: 'y',
        maintainAspectRatio: false,
        animation: false,
        plugins: {
          legend: { labels: { color: color('--text'), font } },
          tooltip: {
            titleFont: font,
            bodyFont: font,
            callbacks: { label: (ctx) => { const d = data[ctx.dataIndex]; return `${d.rate}%(${d.correct}/${d.asked})`; } },
          },
        },
        scales: {
          x: { min: 0, max: 100, ticks: { color: color('--text'), font, stepSize: 25 }, grid: { color: color('--line') } },
          y: { ticks: { color: color('--text'), font }, grid: { display: false } },
        },
      },
    });
  } catch (err) {
    console.error(err);
    toast('グラフの描画に失敗しました。');
  }
}

function showRanking(keepScroll = false) {
  const wrong = store.get(KEY.wrong, {});
  const top = Object.entries(wrong)
    .filter(([id, n]) => byId.has(id) && n > 0)
    .sort((a, b) => b[1] - a[1] || Number(a[0]) - Number(b[0]))
    .slice(0, 20);

  const list = el('ol', { class: 'rank' }, top.map(([id, n], i) => {
    const q = byId.get(id);
    return el('li', { class: 'card' },
      el('span', { class: 'no', text: `${i + 1}` }),
      el('span', {}, q.keyword, el('small', { text: q.minor })),
      el('span', { class: 'times', text: `${n}回` }));
  }));

  render([
    el('h2', { text: '苦手ランキング(上位20件)' }),
    top.length ? list : el('p', { class: 'sub', text: '誤答の記録はまだありません。' }),
    top.length ? el('div', { class: 'stack' },
      button('ランキングの問題を出題', () => startQuiz(top.map(([id]) => byId.get(id)), { mode: '苦手' }), 'primary'),
      resetButton('誤答記録を削除', KEY.wrong, {}, showRanking)) : null,
  ], { tab: 'ranking', title: '苦手', keepScroll });
}

/* =========================================================
   10. 起動処理
   ========================================================= */
const SCREENS = {
  home: () => showHome(),
  history: showHistory,
  analysis: showAnalysis,
  ranking: () => showRanking(),
};

function start(list) {
  questions = list;
  byId = new Map(list.map((q) => [q.id, q]));
  showHome();
}

async function init() {
  $('#tabs').addEventListener('click', (e) => {
    const target = e.target.closest('button[data-tab]');
    if (target) SCREENS[target.dataset.tab]();
  });

  // アプリに戻ったときはすぐ残り時間を反映する
  document.addEventListener('visibilitychange', () => { if (!document.hidden) tick(); });
  // 試験中の再読込・タブを閉じる操作は確認する(対応ブラウザのみ)
  window.addEventListener('beforeunload', (e) => {
    if (quiz && !quiz.finished) { e.preventDefault(); e.returnValue = ''; }
  });
  // ダークモード切替時はグラフの色を描き直す
  window.matchMedia('(prefers-color-scheme: dark)').addEventListener?.('change', () => {
    if (currentScreen === 'analysis') showAnalysis();
  });
  // 想定外のエラーは画面に知らせる
  window.addEventListener('error', () => toast('エラーが発生しました。画面を再読み込みしてください。'));
  window.addEventListener('unhandledrejection', () => toast('エラーが発生しました。画面を再読み込みしてください。'));

  // Service Worker 登録(https または localhost でのみ動作)
  if ('serviceWorker' in navigator && location.protocol.startsWith('http')) {
    navigator.serviceWorker.register('./service-worker.js').catch((err) => {
      console.warn('Service Worker の登録に失敗:', err);
    });
  }

  try {
    start(await loadQuestions());
  } catch (err) {
    showLoadError(err);
  }
}

init();
