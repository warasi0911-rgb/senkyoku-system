// ==========================================
// 轟音楽団 選曲投稿システム 完全版バックエンド (Sheets + GAS)
// ==========================================

const SHEETS = {
  SETTINGS: 'Settings',
  SUBMISSIONS: 'Submissions',
  SONGS: 'Songs',
  HISTORY: 'History',
  PROGRAM: 'Program',
  PROGRAM_COMPARE: 'Program比較',
  HANDOFF: 'Handoff',
  LEGACY: '第34回候補曲'
};

const PART1_CATEGORIES = ['吹奏楽曲', 'オケ編曲'];
const PART2_CATEGORIES = ['ポップス', '映画・ミュージカル音楽', 'テレビ音楽', 'アニメ・ゲーム'];
const CATEGORY_ORDER = {
  '吹奏楽曲': 1, 'オケ編曲': 2, 'ポップス': 3,
  '映画・ミュージカル音楽': 4, 'テレビ音楽': 5, 'アニメ・ゲーム': 6
};

// Submissions 列定義 (全35列: A〜AAがシステム管理 / AB〜AIが運営・投票・引継ぎ用)
const SUBMISSION_HEADERS = [
  '投稿ID', '募集回次ID', '投稿日時', 'ステータス', '提出種別',       // A(1)〜E(5)
  '元募集回次', '持越回数', '前回投票数', '投稿者名',                  // F(6)〜I(9)
  '正規化名', 'PINハッシュ', 'リクエストID',                           // J(10)〜L(12) ※非表示
  '楽曲ID', '曲名', '作編曲者', 'ジャンル', '部区分',                  // M(13)〜Q(17)
  '出版社', '購入/レンタル', '概算費用', 'グレード', '演奏時間',       // R(18)〜V(22)
  '楽器編成', 'YouTube URL', '出版社URL', '備考', '過去6回該当',       // W(23)〜AA(27)
  '投票希望数', '投票率', '次回持越', 'レビューメモ',                  // AB(28)〜AE(31)
  '採否・配置', '確定区分', '確定費用', '楽譜係メモ'                   // AF(32)〜AI(35)
];

const SONG_HEADERS = [
  '楽曲ID', '曲名', '正規化曲名', '作編曲者', 'ジャンル',
  '出版社', '購入/レンタル', '概算費用', 'グレード', '演奏時間',
  '楽器編成', 'YouTube URL', '出版社URL', '最終登録回次', '更新日時'
];

const HISTORY_HEADERS = [
  '演奏会No', '演奏会名', '開催年月', '区分', '楽曲ID', '曲名', '作編曲者'
];

const DEFAULT_CONCERT_HISTORY_URL = 'https://todorokiwind.yokohama/%E6%BC%94%E5%A5%8F%E4%BC%9A/';
const DEFAULT_MANUAL_DOC_URL = 'https://docs.google.com/document/d/1I6TBcn84OOdKoFoVI4ynKzisO0bXzeXJOIE3Dn-kBOw/edit';

// ==========================================
// スプレッドシート専用メニュー
// ==========================================
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const playlistMenu = ui.createMenu('🎬 YouTube再生リスト作成')
    .addItem('すべて（第1部系＋第2部系）', 'createPlaylistAll')
    .addItem('第1部系のみ', 'createPlaylistPart1')
    .addItem('第2部系のみ', 'createPlaylistPart2');

  const toolsMenu = ui.createMenu('📦 初期設定・補助ツール')
    .addItem('🛠️ 初期セットアップ（新シート作成・設定キー補完）', 'setupSheets')
    .addItem(`📥 旧シート(${SHEETS.LEGACY})から楽曲マスターへ取り込み`, 'importLegacyToSongs')
    .addSeparator()
    .addItem('🎼 [手動用] プログラム作成シート(Program)を作成・案を追加', 'setupProgramSheet')
    .addItem('📊 [手動用] プログラム案を横並び比較シートへ集計', 'buildProgramComparisonSheet');

  ui.createMenu('⚙️ システム管理')
    .addItem('📖 運用フロー・進捗ガイドを表示', 'showOperationGuide')
    .addSeparator()
    .addItem('🔁 チェックした曲を今回の募集へ持ち越す', 'carryOverCheckedSongs')
    .addItem(`🔁 ${SHEETS.LEGACY}でチェックした曲を今回の募集へ持ち越す`, 'carryOverFromLegacySheet')
    .addSeparator()
    .addItem('📝 団員投票用Googleフォームを自動作成', 'createVotingForm')
    .addItem('📊 投票結果を集計してSubmissionsへ反映', 'aggregateVotesToSubmissions')
    .addSeparator()
    .addItem('🗳️ プログラム決選投票フォームを自動作成', 'createProgramVotingForm')
    .addItem('🏆 プログラム投票結果を集計', 'aggregateProgramVotes')
    .addItem('✅ 現在のProgram案をSubmissions(採否・配置)へ反映', 'applyProgramToSubmissions')
    .addSeparator()
    .addItem('🌐 公式サイトからHistoryを取り込む', 'importHistoryFromWebsite')
    .addItem('⚠️ 過去6回該当フラグを再計算', 'recalcRecentHistoryFlags')
    .addItem('🔄 閲覧ページのキャッシュを更新', 'clearAllCachesWithAlert')
    .addSeparator()
    .addSubMenu(playlistMenu)
    .addSubMenu(toolsMenu)
    .addToUi();
}

// ==========================================
// 初期セットアップ（既存データは保護）
// ==========================================
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  const defaultSettings = [
    ['設定キー', '設定値', '説明（編集するのはB列です）'],
    ['round_id', '2027_1', '現在の募集回次ID（次回募集時に変更 ※この行は移動不可）'],
    ['round_name', '第〇回定期演奏会', '画面・投票フォームに表示する演奏会名'],
    ['open_at', '', '募集開始日時（例: 2027-01-10 00:00 ／ 空欄＝即時開始）'],
    ['close_at', '', '募集締切日時（例: 2027-01-31 23:59 ／ 空欄＝無期限）'],
    ['manual_closed', 'FALSE', '緊急停止（TRUEで強制締切）'],
    ['max_total', '3', '1人あたりの合計上限曲数（0または空欄＝無制限）'],
    ['max_part1', '0', '第1部系（吹奏楽曲・オケ編曲）の1人上限（0または空欄＝無制限）'],
    ['max_part2', '0', '第2部系（ポップス・映画等）の1人上限（0または空欄＝無制限）'],
    ['carryover_max_times', '0', '持越し上限回数（0または空欄＝無制限 ／ 例: 1＝1回まで）'],
    ['budget_note', '', '募集画面に表示する予算枠の案内（例: 楽譜予算上限 〇万円）'],
    ['formation_note', '', '募集画面に表示する編成条件の案内（例: Ob不在・Hr3名等）'],
    ['exclude_recent_n', '6', '第1部で原則対象外とする直近演奏回数（デフォルト6回）'],
    ['show_submitter', 'TRUE', '閲覧ページに投稿者名を表示するか（TRUE=記名 / FALSE=匿名）'],
    ['public_site_url', 'https://senkyoku-system.web.app', '公開サイトのURL（投票フォームの案内文・サイドバーURL生成に使用）'],
    ['voting_form_url', '', '自動作成された団員投票フォームURL（自動記入）'],
    ['voting_response_sheet', '', '投票回答タブ名（自動記入）'],
    ['show_voting_link', 'FALSE', 'TRUEにすると閲覧ページに1次投票ボタンを表示'],
    ['committee_passcode', '', '選曲委員専用URL（committee.html?key=〇〇）の認証キー（空欄時はWeb編集無効）'],
    ['program_voting_form_url', '', '自動作成されたプログラム決選投票フォームURL（自動記入）'],
    ['program_voting_response_sheet', '', 'プログラム決選投票の回答タブ名（自動記入）'],
    ['show_program_voting_link', 'FALSE', 'TRUEにすると団員比較ページ(program.html)に候補案を公開＆投票ボタン表示'],
    ['owned_sheet_url', '', '所蔵楽譜スプレッドシートのURL（外部参照・任意）'],
    ['owned_sheet_name', '', '所蔵楽譜スプレッドシート内の対象シート名（空欄時は先頭シート）'],
    ['members_sheet_url', '', '団員名簿スプレッドシートのURL（B列=パート, C列=名前・任意）']
  ];

  let addedSettingKeys = [];
  let st = ss.getSheetByName(SHEETS.SETTINGS);
  if (!st || st.getLastRow() === 0) {
    if (!st) st = ss.insertSheet(SHEETS.SETTINGS);
    st.getRange(1, 1, defaultSettings.length, 3).setValues(defaultSettings);
    st.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#d9ead3');
    st.setColumnWidth(1, 195);
    st.setColumnWidth(2, 300);
    st.setColumnWidth(3, 460);
    st.getRange('B2').setNumberFormat('@');
    st.getRange('B4:B5').setNumberFormat('@');
  } else {
    // 既存の Settings がある場合は既存設定を保護しつつ、不足キーのみ末尾へ安全追記
    const existingRows = st.getDataRange().getDisplayValues();
    const existingKeys = new Set();
    for (let i = 1; i < existingRows.length; i++) {
      const k = String(existingRows[i][0] || '').trim();
      if (k) existingKeys.add(k);
    }
    const missingRows = defaultSettings.slice(1).filter(row => !existingKeys.has(row[0]));
    if (missingRows.length > 0) {
      st.getRange(st.getLastRow() + 1, 1, missingRows.length, 3).setValues(missingRows);
      addedSettingKeys = missingRows.map(r => r[0]);
    }
  }

  let sub = ss.getSheetByName(SHEETS.SUBMISSIONS);
  if (!sub) {
    sub = ss.insertSheet(SHEETS.SUBMISSIONS);
    sub.getRange(1, 1, 1, SUBMISSION_HEADERS.length).setValues([SUBMISSION_HEADERS]);
    sub.getRange(1, 1, 1, 27).setFontWeight('bold').setBackground('#cfe2f3');
    sub.getRange(1, 28, 1, 8).setFontWeight('bold').setBackground('#fff2cc');
    sub.setFrozenRows(1);
    sub.hideColumns(10, 3);
    sub.getRange('B:B').setNumberFormat('@');
    sub.getRange('T2:T').setNumberFormat('#,##0');
    sub.getRange('V2:V').setNumberFormat('[h]:mm:ss');
    sub.getRange('AC2:AC').setNumberFormat('0.0%');
    sub.getRange('AH2:AH').setNumberFormat('#,##0');
  }

  let sg = ss.getSheetByName(SHEETS.SONGS);
  if (!sg) {
    sg = ss.insertSheet(SHEETS.SONGS);
    sg.getRange(1, 1, 1, SONG_HEADERS.length).setValues([SONG_HEADERS]);
    sg.getRange(1, 1, 1, SONG_HEADERS.length).setFontWeight('bold').setBackground('#d9d2e9');
    sg.setFrozenRows(1);
    sg.hideColumns(3);
    sg.getRange('H2:H').setNumberFormat('#,##0');
    sg.getRange('J2:J').setNumberFormat('[h]:mm:ss');
  }

  let hi = ss.getSheetByName(SHEETS.HISTORY);
  if (!hi) {
    hi = ss.insertSheet(SHEETS.HISTORY);
    hi.getRange(1, 1, 1, HISTORY_HEADERS.length).setValues([HISTORY_HEADERS]);
    hi.getRange(1, 1, 1, HISTORY_HEADERS.length).setFontWeight('bold').setBackground('#fce5cd');
    hi.setFrozenRows(1);
  }

  let ho = ss.getSheetByName(SHEETS.HANDOFF);
  if (!ho) {
    ho = ss.insertSheet(SHEETS.HANDOFF);
    const hoHeaders = ['配置', '正式曲名', '作編曲者', '出版社', '希望区分', '確定区分', '概算費用', '確定費用', '演奏時間', '出版社URL', '楽譜係メモ'];
    ho.getRange(1, 1, 1, hoHeaders.length).setValues([hoHeaders]);
    ho.getRange(1, 1, 1, hoHeaders.length).setFontWeight('bold').setBackground('#d9ead3');
    ho.setFrozenRows(1);
    ho.getRange('A2').setFormula(
      '=IFERROR(FILTER({Submissions!AF2:AF,Submissions!N2:N,Submissions!O2:O,Submissions!R2:R,Submissions!S2:S,Submissions!AG2:AG,Submissions!T2:T,Submissions!AH2:AH,Submissions!V2:V,Submissions!Y2:Y,Submissions!AI2:AI},(Submissions!B2:B=Settings!$B$2)*(Submissions!D2:D="有効")*(Submissions!AF2:AF<>"")*(Submissions!AF2:AF<>"不採用")*(Submissions!AF2:AF<>"次点持越")),"決定曲はまだありません（Submissionsの「採否・配置」に 第1部 / 第2部 / アンコール 等を入力すると自動抽出されます）")'
    );
    ho.getRange('G2:H').setNumberFormat('#,##0');
    ho.getRange('I2:I').setNumberFormat('[h]:mm:ss');
  }

  if (!ss.getSheetByName(SHEETS.PROGRAM)) {
    buildProgramSheet_(ss, SHEETS.PROGRAM, '案A');
  }

  clearAllCaches_();
  const addedMsg = addedSettingKeys.length > 0
    ? `\n\nSettings シートに不足していた最新キー（${addedSettingKeys.length}件）を末尾へ追記しました:\n・${addedSettingKeys.join('\n・')}`
    : '';
  ui.alert('完了', `新システム用のシート（Settings / Submissions / Songs / History / Program / Handoff）を準備しました。\n※「${SHEETS.LEGACY}」および既存の設定値はそのまま保護されています。${addedMsg}`, ui.ButtonSet.OK);
}

// ==========================================
// 旧シート（第34回候補曲）から Songs マスターへ取り込み
// ==========================================
function importLegacyToSongs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const legacy = ss.getSheetByName(SHEETS.LEGACY);
  const songsSheet = ss.getSheetByName(SHEETS.SONGS);
  if (!legacy || !songsSheet) {
    ui.alert('エラー', `「${SHEETS.LEGACY}」または「Songs」シートが見つかりません。先に初期セットアップを実行してください。`, ui.ButtonSet.OK);
    return;
  }

  const values = legacy.getDataRange().getDisplayValues();
  if (values.length <= 1) {
    ui.alert('お知らせ', '取り込めるデータがありませんでした。', ui.ButtonSet.OK);
    return;
  }

  const h = values[0];
  const idx = name => h.indexOf(name);
  const existingRows = songsSheet.getLastRow() > 1 ? songsSheet.getDataRange().getDisplayValues() : [SONG_HEADERS];
  const existingNorms = new Set(existingRows.slice(1).map(r => r[2]));
  let nextNum = getNextSongNumber_(existingRows);

  const toAdd = [];
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');

  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    const title = String(idx('曲名') >= 0 ? r[idx('曲名')] : '').trim();
    if (!title) continue;
    const norm = normalizeText_(title);
    if (existingNorms.has(norm)) continue;
    existingNorms.add(norm);

    const rawCat = idx('ジャンル') >= 0 ? String(r[idx('ジャンル')] || '').trim() : '';
    const cat = rawCat === '映画音楽' ? '映画・ミュージカル音楽' : rawCat;
    const songId = 'S' + String(nextNum++).padStart(4, '0');
    const dur = formatDuration_(idx('演奏時間') >= 0 ? r[idx('演奏時間')] : '');

    toAdd.push([
      songId, title, norm,
      idx('作曲者/編曲者') >= 0 ? r[idx('作曲者/編曲者')] : '',
      cat, '', '', '',
      idx('グレード') >= 0 ? r[idx('グレード')] : '',
      dur,
      idx('楽器編成') >= 0 ? r[idx('楽器編成')] : '',
      idx('YouTube URL') >= 0 ? r[idx('YouTube URL')] : '',
      idx('楽譜サイトURL') >= 0 ? r[idx('楽譜サイトURL')] : '',
      '過去データ', nowStr
    ]);
  }

  if (toAdd.length > 0) {
    const startRow = songsSheet.getLastRow() + 1;
    songsSheet.getRange(startRow, 1, toAdd.length, SONG_HEADERS.length).setValues(toAdd);
    songsSheet.getRange(startRow, 10, toAdd.length, 1).setNumberFormat('[h]:mm:ss');
  }

  clearAllCaches_();
  ui.alert('取り込み完了', `${toAdd.length} 曲を Songs（楽曲マスター）に追加しました。\n（重複曲は自動でスキップしました）`, ui.ButtonSet.OK);
}

// ==========================================
// Web API エントリーポイント
// ==========================================
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'health';
    if (action === 'config') return jsonResponse_({ success: true, data: getClientBootData_() });
    if (action === 'list') return jsonResponse_({ success: true, data: getPublicListData_() });
    if (action === 'songs') return jsonResponse_({ success: true, data: getSongsMasterData_() });
    return jsonResponse_({ success: true, status: 'ok', message: '轟音楽団 選曲投稿システム API 稼働中' });
  } catch (err) {
    return jsonResponse_({ success: false, error: err.message || String(err) });
  }
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ success: false, error: 'POSTデータがありません' });
    }
    const body = JSON.parse(e.postData.contents);
    const action = body.action || (body.url ? 'scrape' : '');

    if (action === 'scrape') {
      if (!body.url) return jsonResponse_({ success: false, error: 'URLが空です' });
      return jsonResponse_(handleScrape_(body.url));
    }
    if (action === 'checkYoutube') return jsonResponse_(handleCheckYoutube_(body));
    if (action === 'getConfig') return jsonResponse_({ success: true, data: getClientBootData_() });
    if (action === 'getList') return jsonResponse_({ success: true, data: getPublicListData_() });
    if (action === 'getSongsMaster') return jsonResponse_({ success: true, data: getSongsMasterData_() });
    if (action === 'submit') return jsonResponse_(handleSubmit_(body));
    if (action === 'getMySubmissions') return jsonResponse_(handleGetMySubmissions_(body));
    if (action === 'withdraw') return jsonResponse_(handleWithdraw_(body));
    if (action === 'getProgramData') return jsonResponse_(handleGetProgramData_(body));
    if (action === 'saveProgramPlans') return jsonResponse_(handleSaveProgramPlans_(body));

    return jsonResponse_({ success: false, error: '不明なアクションです: ' + action });
  } catch (err) {
    return jsonResponse_({ success: false, error: err.message || String(err) });
  }
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ==========================================
// Settings / History 読み込み・更新
// ==========================================
function getSettingsRaw_() {
  const st = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.SETTINGS);
  const map = {};
  if (!st) return map;
  const rows = st.getDataRange().getDisplayValues();
  for (let i = 1; i < rows.length; i++) {
    const k = String(rows[i][0] || '').trim();
    if (k) map[k] = String(rows[i][1] || '').trim();
  }
  return map;
}

function setSettingValue_(key, value) {
  const st = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.SETTINGS);
  if (!st) return;
  const rows = st.getDataRange().getDisplayValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === key) {
      st.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  st.appendRow([key, value, '']);
}

function parseJstDate_(str) {
  if (!str) return null;
  let s = String(str).trim().replace(/\//g, '-').replace(' ', 'T');
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) s += 'T23:59:59+09:00';
  else if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(s)) s += ':00+09:00';
  else if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$/.test(s)) s += '+09:00';
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

function getPublicSettings_() {
  const s = getSettingsRaw_();
  const openAt = parseJstDate_(s.open_at);
  const closeAt = parseJstDate_(s.close_at);
  const now = new Date();
  const manualClosed = String(s.manual_closed || '').toUpperCase() === 'TRUE';
  const notOpened = openAt ? now < openAt : false;
  const pastDeadline = closeAt ? now > closeAt : false;

  return {
    roundId: s.round_id || 'default',
    roundName: s.round_name || '選曲公募',
    openAt: openAt ? openAt.toISOString() : '',
    closeAt: closeAt ? closeAt.toISOString() : '',
    openAtLabel: s.open_at || '',
    closeAtLabel: s.close_at || '',
    manualClosed,
    isClosed: manualClosed || notOpened || pastDeadline,
    closedReason: manualClosed ? 'manual' : (notOpened ? 'before_open' : (pastDeadline ? 'deadline' : '')),
    maxTotal: parseInt(s.max_total, 10) || 0,
    maxPart1: parseInt(s.max_part1, 10) || 0,
    maxPart2: parseInt(s.max_part2, 10) || 0,
    carryoverMaxTimes: parseInt(s.carryover_max_times, 10) || 0,
    budgetNote: s.budget_note || '',
    formationNote: s.formation_note || '',
    excludeRecentN: parseInt(s.exclude_recent_n, 10) || 6,
    showSubmitter: String(s.show_submitter || 'TRUE').toUpperCase() !== 'FALSE',
    publicSiteUrl: s.public_site_url || '',
    votingFormUrl: s.voting_form_url || '',
    votingResponseSheet: s.voting_response_sheet || '',
    showVotingLink: String(s.show_voting_link || '').toUpperCase() === 'TRUE',
    programVotingFormUrl: s.program_voting_form_url || '',
    programVotingResponseSheet: s.program_voting_response_sheet || '',
    showProgramVotingLink: String(s.show_program_voting_link || '').toUpperCase() === 'TRUE',
    hasCommitteePasscode: !!String(s.committee_passcode || '').trim()
  };
}

function extractTitleVariants_(title) {
  const raw = String(title || '').trim();
  if (!raw) return [];
  const set = new Set();
  const add = v => {
    const n = normalizeText_(v);
    if (n && n.length >= 2) set.add(n);
  };
  add(raw);
  const parts = raw.split(/[／/]/);
  if (parts.length > 1) {
    parts.forEach(p => add(p));
  }
  return Array.from(set);
}

function getRecentHistoryMap_(excludeN) {
  const hi = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.HISTORY);
  const bySongId = {};
  const byNormTitle = {};
  const bySongIdNo = {};
  const byNormTitleNo = {};
  if (!hi || hi.getLastRow() <= 1) return { bySongId, byNormTitle };

  const rows = hi.getDataRange().getDisplayValues().slice(1);
  const concertNums = [...new Set(rows.map(r => Number(r[0])).filter(n => !isNaN(n) && n > 0))]
    .sort((a, b) => b - a)
    .slice(0, excludeN);
  const targetSet = new Set(concertNums);

  rows.forEach(r => {
    const no = Number(r[0]);
    if (!targetSet.has(no)) return;
    const label = r[1] ? String(r[1]) : `第${no}回`;
    const songId = String(r[4] || '').trim();
    if (songId && (!bySongIdNo[songId] || no > bySongIdNo[songId])) {
      bySongId[songId] = label;
      bySongIdNo[songId] = no;
    }
    extractTitleVariants_(r[5] || '').forEach(nt => {
      if (!byNormTitleNo[nt] || no > byNormTitleNo[nt]) {
        byNormTitle[nt] = label;
        byNormTitleNo[nt] = no;
      }
    });
  });

  return { bySongId, byNormTitle };
}

function findRecentLabel_(recent, songId, title, extraTitles) {
  if (!recent) return '';
  if (songId && recent.bySongId[songId]) return recent.bySongId[songId];
  const titles = [title].concat(Array.isArray(extraTitles) ? extraTitles : []);
  for (let i = 0; i < titles.length; i++) {
    const variants = extractTitleVariants_(titles[i] || '');
    for (let j = 0; j < variants.length; j++) {
      if (recent.byNormTitle[variants[j]]) return recent.byNormTitle[variants[j]];
    }
  }
  return '';
}
function extractSpreadsheetId_(input) {
  const s = String(input || '').trim();
  if (!s) return '';
  const m = s.match(/\/d\/([a-zA-Z0-9_-]+)/);
  return m ? m[1] : s;
}

function secondsToHhMmSs_(sec) {
  const total = Math.max(0, Math.round(Number(sec) || 0));
  if (total === 0) return '';
  const h = Math.floor(total / 3600);
  const m = Math.floor((total % 3600) / 60);
  const s = total % 60;
  const pad = n => String(n).padStart(2, '0');
  return `${pad(h)}:${pad(m)}:${pad(s)}`;
}

function normalizeOwnedMatchKey_(str) {
  let s = String(str || '').normalize('NFKC').trim().toLowerCase();
  s = s.replace(/[「」『』"'“”‘’]/g, '');
  s = s.replace(/[〜～~]/g, '~');
  s = s.replace(/[\s\u3000]+/g, '');
  return s;
}

function cleanOwnedBaseTitle_(raw) {
  let s = String(raw || '').trim();
  s = s.replace(/[\s　・：:／/～~-]+$/g, '').trim();
  s = s.replace(/[（(]\s*(?:全曲|全楽章|全\d+楽章|フル|スコアのみ)\s*[)）]$/i, '').trim();
  if (s.length >= 4 && /より$/.test(s)) {
    s = s.replace(/より$/, '').trim();
  }
  return s.replace(/[\s　・：:／/～~-]+$/g, '').trim();
}

function parseOwnedSuiteInfo_(rawTitle) {
  const s = String(rawTitle || '').trim();
  if (!s) return { baseTitle: '', matchBase: '', partLabel: '', kind: '' };

  // 1) パート譜・スコア分冊（例: タンツィー～３つのロシア舞曲（金管・弦・打楽器・スコア） / （木管・））
  const splitMatch = s.match(/^(.+?)\s*[（(]\s*([^()（）]*(?:木管|金管|打楽器|パーカッション|弦|スコア|パート譜|分冊|その[0-9０-９①-⑩]|vol\.?\s*\d|上巻|下巻)[^()（）]*)\s*[)）]$/i);
  if (splitMatch && splitMatch[1].trim().length >= 2) {
    const baseTitle = cleanOwnedBaseTitle_(splitMatch[1]);
    return {
      baseTitle,
      matchBase: normalizeOwnedMatchKey_(baseTitle),
      partLabel: splitMatch[2].trim(),
      kind: 'score_split'
    };
  }

  // 2) 全角ローマ数字（Ⅰ〜Ⅹ）による楽章分割（例: 神曲　Ⅰ.地獄篇 / イーストコーストの風景より　Ⅰシェルターアイランド）
  const romanUniMatch = s.match(/^(.+?)[\s　・：:／/～~-]+([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅰⅱⅲⅳⅴⅵⅶⅷⅸⅹ](?:.*))$/);
  if (romanUniMatch && romanUniMatch[1].trim().length >= 2) {
    const baseTitle = cleanOwnedBaseTitle_(romanUniMatch[1]);
    return {
      baseTitle,
      matchBase: normalizeOwnedMatchKey_(baseTitle),
      partLabel: romanUniMatch[2].trim(),
      kind: 'movement'
    };
  }

  // 3) 半角ローマ数字（I., II., III., IV. 等）による楽章分割
  const romanAscMatch = s.match(/^(.+?)[\s　・：:／/]+((?:VIII|VII|VI|IV|IX|III|II|I|V|X)(?:\s*[.．、:：・-]\s*.*|[\s　]+.*))$/);
  if (romanAscMatch && romanAscMatch[1].trim().length >= 2) {
    const baseTitle = cleanOwnedBaseTitle_(romanAscMatch[1]);
    return {
      baseTitle,
      matchBase: normalizeOwnedMatchKey_(baseTitle),
      partLabel: romanAscMatch[2].trim(),
      kind: 'movement'
    };
  }

  // 4) 日本語・英語の楽章／パート表記（例: 第1楽章, 第2曲, 1楽章, Part 1, パート2, Mov.1, No.1, ①）
  const movMatch = s.match(/^(.+?)(?:[\s　・：:／/～~]+|(?<=[」』）)])[\s　]*)((?:第\s*[0-9０-９一二三四五六七八九十ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\s*(?:楽章|曲|部|場|幕)|[0-9０-９]+\s*楽章|(?:Part|パート|Mov\.?|Movement|No\.?)\s*[0-9０-９ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩIVX]+|[①②③④⑤⑥⑦⑧⑨⑩]).*)$/i);
  if (movMatch && movMatch[1].trim().length >= 2) {
    const baseTitle = cleanOwnedBaseTitle_(movMatch[1]);
    return {
      baseTitle,
      matchBase: normalizeOwnedMatchKey_(baseTitle),
      partLabel: movMatch[2].trim(),
      kind: 'movement'
    };
  }

  return { baseTitle: '', matchBase: '', partLabel: '', kind: '' };
}

function summarizeOwnedGrades_(items) {
  const raw = [];
  const nums = [];
  items.forEach(o => {
    const g = String(o.grade || '').trim();
    if (!g || raw.includes(g)) return;
    raw.push(g);
    const m = g.normalize('NFKC').match(/^(\d+(?:\.\d+)?)$/);
    if (m) nums.push(parseFloat(m[1]));
  });
  if (raw.length === 0) return '';
  if (raw.length === 1) return raw[0];
  if (nums.length === raw.length) {
    const mn = Math.min.apply(null, nums);
    const mx = Math.max.apply(null, nums);
    return mn === mx ? String(mn) : `${mn}〜${mx}`;
  }
  return raw[0];
}

function buildOwnedGroups_(ownedList) {
  // ベース曲名ごとに候補を集める（作編曲者が明確に異なる別曲は分ける）
  const buckets = [];
  const bucketIndexByBase = {};

  ownedList.forEach((o, idx) => {
    const baseKey = o.matchBaseJa || o.matchBaseEn;
    if (!baseKey || baseKey.length < 2) return;
    const compNorm = normalizeText_(o.composer || '');

    if (!bucketIndexByBase[baseKey]) bucketIndexByBase[baseKey] = [];
    let target = null;
    for (const bi of bucketIndexByBase[baseKey]) {
      const b = buckets[bi];
      if (!compNorm || !b.compNorm || b.compNorm === compNorm) {
        target = b;
        if (!b.compNorm && compNorm) b.compNorm = compNorm;
        break;
      }
    }
    if (!target) {
      target = {
        baseKey,
        compNorm,
        items: [],
        indices: []
      };
      bucketIndexByBase[baseKey].push(buckets.length);
      buckets.push(target);
    }
    target.items.push(o);
    target.indices.push(idx);
  });

  const groups = [];
  buckets.forEach(b => {
    if (b.items.length < 2) return;
    const items = b.items;
    const splitCnt = items.filter(o => (o.groupKindJa || o.groupKindEn) === 'score_split').length;
    const kind = splitCnt >= Math.ceil(items.length / 2) ? 'score_split' : 'movement';

    const titleJa = (items.find(o => o.baseTitleJa) || {}).baseTitleJa || '';
    const titleEn = (items.find(o => o.baseTitleEn) || {}).baseTitleEn || '';
    const title = titleJa || titleEn;
    const composer = (items.find(o => o.composer) || {}).composer || '';
    const publisher = (items.find(o => o.publisher) || {}).publisher || '';
    const category = (items.find(o => o.category) || {}).category || '';
    const grade = summarizeOwnedGrades_(items);

    const noList = [];
    items.forEach(o => {
      if (o.no && !noList.includes(o.no)) noList.push(o.no);
    });
    const ownedNo = noList.join(', ');

    const secs = items.map(o => durationToSeconds_(o.duration));
    const validSecs = secs.filter(v => v > 0);
    let duration = '';
    let missingDurNote = '';
    if (validSecs.length > 0) {
      if (kind === 'movement') {
        const totalSec = validSecs.reduce((a, c) => a + c, 0);
        duration = secondsToHhMmSs_(totalSec);
        if (validSecs.length < items.length) missingDurNote = '※一部楽章の時間未記入';
      } else {
        duration = secondsToHhMmSs_(Math.max.apply(null, validSecs));
      }
    }

    const partsText = items.map(o => {
      const label = o.partLabelJa || o.partLabelEn || o.titleJa || o.titleEn;
      const meta = [o.no ? `NO.${o.no}` : '', kind === 'movement' && o.duration ? o.duration : ''].filter(Boolean).join(', ');
      return meta ? `${label}(${meta})` : label;
    }).join(' / ');

    const headTag = kind === 'movement'
      ? `【全${items.length}楽章・所蔵まとめ】`
      : `【分冊${items.length}件・所蔵まとめ】`;
    const remarks = [headTag + partsText, missingDurNote].filter(Boolean).join(' ');

    groups.push({
      kind,
      title,
      titleEn: titleJa ? titleEn : '',
      matchBaseJa: titleJa ? normalizeOwnedMatchKey_(titleJa) : '',
      matchBaseEn: titleEn ? normalizeOwnedMatchKey_(titleEn) : '',
      composer,
      publisher,
      category,
      grade,
      duration,
      ownedNo,
      remarks,
      count: items.length,
      searchText: items.map(o => [o.titleJa, o.titleEn, o.no, o.remarks].filter(Boolean).join(' ')).join(' '),
      items
    });
  });

  return groups;
}

function getOwnedScores_() {
  const cached = getChunkedCache_('owned_scores_v2');
  if (cached) return cached;

  const s = getSettingsRaw_();
  const sheetId = extractSpreadsheetId_(s.owned_sheet_url);
  if (!sheetId) return [];

  let ss;
  try {
    ss = SpreadsheetApp.openById(sheetId);
  } catch (e) {
    console.error('所蔵楽譜スプレッドシートを開けません:', e);
    return [];
  }

  const targetName = String(s.owned_sheet_name || '').trim();
  const sh = targetName ? ss.getSheetByName(targetName) : ss.getSheets()[0];
  if (!sh || sh.getLastRow() <= 1) return [];

  const rows = sh.getDataRange().getDisplayValues();
  const headers = rows[0].map(h => String(h || '').trim());
  const findCol = names => {
    for (const name of names) {
      const i = headers.findIndex(h => normalizeText_(h) === normalizeText_(name));
      if (i !== -1) return i;
    }
    return -1;
  };

  const cNo = findCol(['NO.', 'NO', 'No.', 'No']);
  const cJa = findCol(['曲名（邦題）', '曲名(邦題)', '邦題']);
  const cEn = findCol(['曲名（英題）', '曲名(英題)', '英題']);
  const cComp = findCol(['作曲者', '作曲']);
  const cArr = findCol(['編曲者', '編曲']);
  const cPub = findCol(['出版社']);
  const cDur = findCol(['演奏時間']);
  const cGenre = findCol(['ジャンル']);
  const cGrade = findCol(['グレード']);
  const cNote = findCol(['備考']);

  const list = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const titleJa = cJa >= 0 ? String(r[cJa] || '').trim() : '';
    const titleEn = cEn >= 0 ? String(r[cEn] || '').trim() : '';
    if (!titleJa && !titleEn) continue;

    const comp = cComp >= 0 ? String(r[cComp] || '').trim() : '';
    const arr = cArr >= 0 ? String(r[cArr] || '').trim() : '';
    const rawGenre = cGenre >= 0 ? String(r[cGenre] || '').trim() : '';
    const category = rawGenre === '映画音楽' ? '映画・ミュージカル音楽' : rawGenre;

    const suiteJa = parseOwnedSuiteInfo_(titleJa);
    const suiteEn = parseOwnedSuiteInfo_(titleEn);

    list.push({
      no: cNo >= 0 ? String(r[cNo] || '').trim() : '',
      titleJa,
      titleEn,
      normJa: normalizeText_(titleJa),
      normEn: normalizeText_(titleEn),
      matchJa: normalizeOwnedMatchKey_(titleJa),
      matchEn: normalizeOwnedMatchKey_(titleEn),
      baseTitleJa: suiteJa.baseTitle,
      matchBaseJa: suiteJa.matchBase,
      partLabelJa: suiteJa.partLabel,
      groupKindJa: suiteJa.kind,
      baseTitleEn: suiteEn.baseTitle,
      matchBaseEn: suiteEn.matchBase,
      partLabelEn: suiteEn.partLabel,
      groupKindEn: suiteEn.kind,
      composer: arr ? (comp ? `${comp} / 編曲: ${arr}` : `編曲: ${arr}`) : comp,
      publisher: cPub >= 0 ? String(r[cPub] || '').trim() : '',
      duration: cDur >= 0 ? formatDuration_(r[cDur]) : '',
      category,
      grade: cGrade >= 0 ? String(r[cGrade] || '').trim() : '',
      remarks: cNote >= 0 ? String(r[cNote] || '').trim() : ''
    });
  }

  putChunkedCache_('owned_scores_v2', list, 600);
  return list;
}

function findOwnedMatches_(ownedList, title) {
  const nt = normalizeText_(title);
  const mk = normalizeOwnedMatchKey_(title);
  const cleaned = cleanOwnedBaseTitle_(title);
  const parsed = parseOwnedSuiteInfo_(title);
  const keys = new Set([nt, mk, normalizeOwnedMatchKey_(cleaned), parsed.matchBase].filter(k => k && k.length >= 2));
  if (keys.size === 0) return [];

  const exactHits = [];
  const baseHits = [];
  const seen = new Set();
  const pushHit = (arr, o, idx) => {
    if (seen.has(idx)) return;
    seen.add(idx);
    arr.push(o);
  };

  ownedList.forEach((o, idx) => {
    const oExact = [o.normJa, o.normEn, o.matchJa, o.matchEn].filter(Boolean);
    if (oExact.some(k => keys.has(k))) {
      pushHit(exactHits, o, idx);
      return;
    }
    const oBase = [o.matchBaseJa, o.matchBaseEn].filter(k => k && k.length >= 2);
    if (oBase.some(k => keys.has(k))) {
      pushHit(baseHits, o, idx);
      return;
    }
    // 5文字以上の明確なタイトルは部分一致（例: 「交響組曲イーストコーストの風景」等）でも救済
    const longInputKeys = [...keys].filter(k => k.length >= 5);
    if (longInputKeys.length > 0 && oBase.some(bk => bk.length >= 5 && longInputKeys.some(ik => ik.includes(bk) || bk.includes(ik)))) {
      pushHit(baseHits, o, idx);
    }
  });

  const combined = exactHits.length > 0 ? exactHits : baseHits;
  return combined
    .slice(0, 8)
    .map(o => ({
      no: o.no,
      titleJa: o.titleJa,
      titleEn: o.titleEn,
      baseTitleJa: o.baseTitleJa || '',
      partLabelJa: o.partLabelJa || '',
      groupKindJa: o.groupKindJa || '',
      composer: o.composer,
      publisher: o.publisher,
      duration: o.duration,
      grade: o.grade,
      category: o.category,
      remarks: o.remarks
    }));
}

function isMemberSummaryOrNumericRow_(part, name) {
  const p = String(part || '').normalize('NFKC').trim();
  const n = String(name || '').normalize('NFKC').trim();
  if (!p || !n) return true;
  // 見出し行・集計行（合計・人数など）を除外
  if (/^(パート|パート名|part|合計|総計|小計|計|総人数|団員数|人数|total|sum|count)$/i.test(p)) return true;
  if (/^(名前|氏名|お名前|団員名|name|合計|総計|小計|計|総人数|団員数|人数|total|sum|count)$/i.test(n)) return true;
  // 数字のみ・人数表記（例: 3, 12, 5人, 4名, 3名(休団1), 計5名, (3), 10.5% 等）・記号のみ・数式エラーを除外
  if (/^[+-]?\d+(?:[.,]\d+)?\s*(?:人|名|名様|件|%)?$/.test(n)) return true;
  if (/^(?:計|合計|約)?\s*\d+(?:\.\d+)?\s*(?:人|名)(?:\s*\(.*\))?$/.test(n)) return true;
  if (/^(?:計|合計|約)\s*\d+(?:\.\d+)?(?:\s*\(.*\))?$/.test(n)) return true;
  if (/^\(\s*\d+(?:\s*(?:人|名))?\s*\)$/.test(n)) return true;
  if (/^[-ー―—‐・.]+$/.test(n)) return true;
  if (/^#[A-Z0-9\/!?]+$/i.test(n) || /^#[A-Z0-9\/!?]+$/i.test(p)) return true;
  return false;
}

function getMembers_() {
  const cached = getChunkedCache_('members_list_v2');
  if (cached) return cached;
  const s = getSettingsRaw_();
  const sheetId = extractSpreadsheetId_(s.members_sheet_url);
  if (!sheetId) return [];
  let ss;
  try {
    ss = SpreadsheetApp.openById(sheetId);
  } catch (e) {
    console.error('団員名簿スプレッドシートを開けません:', e);
    return [];
  }
  const sh = ss.getSheets()[0]; // 一番左のシート
  if (!sh || sh.getLastRow() < 1) return [];
  // B列(2)=パート, C列(3)=名前
  const rows = sh.getRange(1, 2, sh.getLastRow(), 2).getDisplayValues();
  const raw = [];
  const seen = new Set();
  const nameToParts = {};
  for (let i = 0; i < rows.length; i++) {
    const part = String(rows[i][0] || '').trim();
    const name = String(rows[i][1] || '').trim();
    if (isMemberSummaryOrNumericRow_(part, name)) continue;
    const key = `${part}\t${name}`;
    if (seen.has(key)) continue;
    seen.add(key);
    raw.push({ part, name });
    if (!nameToParts[name]) nameToParts[name] = new Set();
    nameToParts[name].add(part);
  }
  const list = raw.map(m => ({
    part: m.part,
    name: nameToParts[m.name].size > 1 ? `${m.name}（${m.part}）` : m.name
  }));
  putChunkedCache_('members_list_v2', list, 600);
  return list;
}

function getClientBootData_() {
  const listData = getPublicListData_();
  const recent = getRecentHistoryMap_(listData.settings.excludeRecentN);
  const ownedScores = getOwnedScores_();
  const members = getMembers_();
  const activeSongs = listData.items.map(it => ({
    title: it.title,
    normTitle: normalizeText_(it.title),
    songId: it.songId,
    submitType: it.submitType
  }));
  return {
    settings: listData.settings,
    activeSongs,
    recentByNormTitle: recent.byNormTitle,
    recentBySongId: recent.bySongId,
    ownedScores,
    members
  };
}


// ==========================================
// キャッシュ管理 & 公開リスト配信
// ==========================================
function putChunkedCache_(baseKey, obj, ttlSec) {
  const cache = CacheService.getScriptCache();
  const str = JSON.stringify(obj);
  const chunkSize = 25000; // UTF-8バイト制限(100KB)を安全に回避
  const count = Math.ceil(str.length / chunkSize);
  if (count > 30) return;
  const map = {};
  map[baseKey + '_meta'] = String(count);
  for (let i = 0; i < count; i++) {
    map[baseKey + '_' + i] = str.slice(i * chunkSize, (i + 1) * chunkSize);
  }
  cache.putAll(map, ttlSec || 300);
}

function getChunkedCache_(baseKey) {
  const cache = CacheService.getScriptCache();
  const meta = cache.get(baseKey + '_meta');
  if (!meta) return null;
  const count = parseInt(meta, 10);
  const keys = [];
  for (let i = 0; i < count; i++) keys.push(baseKey + '_' + i);
  const parts = cache.getAll(keys);
  let str = '';
  for (let i = 0; i < count; i++) {
    if (parts[keys[i]] === undefined) return null;
    str += parts[keys[i]];
  }
  try { return JSON.parse(str); } catch (e) { return null; }
}

function clearAllCaches_() {
  const cache = CacheService.getScriptCache();
  const bases = ['public_list', 'songs_master', 'songs_master_v2', 'owned_scores', 'owned_scores_v2', 'members_list', 'members_list_v2', 'program_public'];
  const keys = [];
  bases.forEach(b => {
    keys.push(b + '_meta');
    for (let i = 0; i < 30; i++) keys.push(b + '_' + i);
  });
  cache.removeAll(keys);
}

function clearAllCachesWithAlert() {
  clearAllCaches_();
  SpreadsheetApp.getUi().alert('更新完了', '閲覧ページと過去曲一覧のキャッシュを更新しました。', SpreadsheetApp.getUi().ButtonSet.OK);
}

function getPublicListData_() {
  const cached = getChunkedCache_('public_list');
  if (cached) return cached;

  const settings = getPublicSettings_();
  const recent = getRecentHistoryMap_(settings.excludeRecentN);
  const ownedList = getOwnedScores_();
  const sub = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.SUBMISSIONS);
  const items = [];

  if (sub && sub.getLastRow() > 1) {
    const rows = sub.getDataRange().getDisplayValues().slice(1);
    rows.forEach(r => {
      if (String(r[1] || '').trim() !== settings.roundId) return;
      if (String(r[3] || '').trim() !== '有効') return;

      const songId = String(r[12] || '').trim();
      const title = String(r[13] || '').trim();
      const salesType = String(r[18] || '');
      const recentLabel = findRecentLabel_(recent, songId, title);
      const priceNum = Number(String(r[19] || '').replace(/[^\d]/g, '')) || 0;
      const ownedMatches = (salesType === '所蔵（既存）' || salesType === '個人所有') ? [] : findOwnedMatches_(ownedList, title);

      items.push({
        submissionId: String(r[0] || ''),
        submittedAt: String(r[2] || ''),
        submitType: String(r[4] || '新規投稿'),
        originRound: String(r[5] || ''),
        carryoverCount: parseInt(r[6], 10) || 0,
        prevVotes: String(r[7] || ''),
        submitterName: settings.showSubmitter ? String(r[8] || '') : '',
        songId,
        title,
        composer: String(r[14] || ''),
        category: String(r[15] || ''),
        partGroup: String(r[16] || ''),
        publisher: String(r[17] || ''),
        salesType,
        estimatedPrice: priceNum,
        grade: String(r[20] || ''),
        duration: formatDuration_(r[21] || ''),
        formation: String(r[22] || ''),
        youtubeUrl: String(r[23] || ''),
        publisherUrl: String(r[24] || ''),
        remarks: String(r[25] || ''),
        recentConcert: recentLabel,
        ownedMatches
      });
    });
  }

  items.sort((a, b) => {
    const oA = CATEGORY_ORDER[a.category] || 99;
    const oB = CATEGORY_ORDER[b.category] || 99;
    if (oA !== oB) return oA - oB;
    const dA = a.duration || '99:99:99';
    const dB = b.duration || '99:99:99';
    if (dA < dB) return -1;
    if (dA > dB) return 1;
    return a.submittedAt.localeCompare(b.submittedAt);
  });

  const payload = { settings, items, updatedAt: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm') };
  putChunkedCache_('public_list', payload, 300);
  return payload;
}

function getSongsMasterData_() {
  const cached = getChunkedCache_('songs_master_v2');
  if (cached) return cached;

  const settings = getPublicSettings_();
  const recent = getRecentHistoryMap_(settings.excludeRecentN);
  const ownedList = getOwnedScores_();
  const ownedGroups = buildOwnedGroups_(ownedList);
  const sg = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.SONGS);

  const usedOwnedIdx = new Set();
  const usedGroupIdx = new Set();
  const catalog = [];

  // 1) Songsを軸に、邦題/英題が一致する所蔵楽譜（単曲または組曲・分冊グループ）を自動合体
  if (sg && sg.getLastRow() > 1) {
    const rows = sg.getDataRange().getDisplayValues().slice(1);
    rows.forEach(r => {
      const songId = String(r[0] || '').trim();
      const title = String(r[1] || '').trim();
      if (!title) return;
      const nt = normalizeText_(title);
      const mk = normalizeOwnedMatchKey_(cleanOwnedBaseTitle_(title));

      const hitIndices = [];
      ownedList.forEach((o, oi) => {
        if ((o.normJa && o.normJa === nt) || (o.normEn && o.normEn === nt) || (o.matchJa && o.matchJa === mk)) {
          hitIndices.push(oi);
          usedOwnedIdx.add(oi);
        }
      });
      const owned = hitIndices.length > 0 ? ownedList[hitIndices[0]] : null;

      // 単曲一致が無ければ、楽章・分冊まとめグループと照合
      let matchedGroup = null;
      if (!owned) {
        for (let gi = 0; gi < ownedGroups.length; gi++) {
          const g = ownedGroups[gi];
          if ((g.matchBaseJa && g.matchBaseJa === mk) || (g.matchBaseEn && g.matchBaseEn === mk)) {
            matchedGroup = g;
            usedGroupIdx.add(gi);
            break;
          }
        }
      }

      const sComp = String(r[3] || '').trim();
      const sCatRaw = String(r[4] || '').trim();
      const sCat = sCatRaw === '映画音楽' ? '映画・ミュージカル音楽' : sCatRaw;
      const sPub = String(r[5] || '').trim();
      const sSales = String(r[6] || '').trim();
      const sPrice = Number(String(r[7] || '').replace(/[^\d]/g, '')) || 0;
      const sGrade = String(r[8] || '').trim();
      const sDur = formatDuration_(r[9] || '');
      const sForm = String(r[10] || '').trim();
      const sYt = String(r[11] || '').trim();
      const sUrl = String(r[12] || '').trim();
      const lastRound = String(r[13] || '').trim();
      const ownedSource = owned || matchedGroup;
      const recentLabel = findRecentLabel_(recent, songId, title, ownedSource ? [ownedSource.titleEn] : []);

      const ownedComp = ownedSource ? ownedSource.composer : '';
      const composerDiffers = !!(ownedSource && sComp && ownedComp && normalizeText_(sComp) !== normalizeText_(ownedComp));

      catalog.push({
        source: ownedSource ? 'both' : 'song',
        songId,
        title,
        titleEn: ownedSource ? ownedSource.titleEn : '',
        composer: sComp || ownedComp,
        ownedComposer: composerDiffers ? ownedComp : '',
        category: sCat || (ownedSource ? ownedSource.category : ''),
        publisher: sPub || (ownedSource ? ownedSource.publisher : ''),
        salesType: ownedSource ? '所蔵（既存）' : (sSales || '購入'),
        estimatedPrice: ownedSource ? 0 : sPrice,
        grade: sGrade || (ownedSource ? ownedSource.grade : ''),
        duration: sDur || (ownedSource ? ownedSource.duration : ''),
        formation: sForm,
        youtubeUrl: sYt,
        publisherUrl: sUrl,
        ownedNo: owned ? owned.no : (matchedGroup ? matchedGroup.ownedNo : ''),
        ownedRemarks: owned ? owned.remarks : (matchedGroup ? matchedGroup.remarks : ''),
        ownedCount: owned ? hitIndices.length : (matchedGroup ? matchedGroup.count : 0),
        isOwnedGroup: !!matchedGroup,
        ownedGroupKind: matchedGroup ? matchedGroup.kind : '',
        ownedGroupCount: matchedGroup ? matchedGroup.count : 0,
        searchText: matchedGroup ? matchedGroup.searchText : '',
        hasDetails: !!(sForm && sYt),
        lastRound,
        recentConcert: recentLabel
      });
    });
  }

  // 2) Songsにまだ無い「楽章まとめ／分冊まとめ」所蔵グループを追加
  ownedGroups.forEach((g, gi) => {
    if (usedGroupIdx.has(gi)) return;
    const recentLabel = findRecentLabel_(recent, '', g.title, [g.titleEn]);
    catalog.push({
      source: 'owned',
      songId: '',
      title: g.title,
      titleEn: g.titleEn,
      composer: g.composer,
      ownedComposer: '',
      category: g.category,
      publisher: g.publisher,
      salesType: '所蔵（既存）',
      estimatedPrice: 0,
      grade: g.grade,
      duration: g.duration,
      formation: '',
      youtubeUrl: '',
      publisherUrl: '',
      ownedNo: g.ownedNo,
      ownedRemarks: g.remarks,
      ownedCount: g.count,
      isOwnedGroup: true,
      ownedGroupKind: g.kind,
      ownedGroupCount: g.count,
      searchText: g.searchText,
      hasDetails: false,
      lastRound: '',
      recentConcert: recentLabel
    });
  });

  // 3) Songsにまだ無い所蔵楽譜（単曲・単楽章）を追加
  ownedList.forEach((o, oi) => {
    if (usedOwnedIdx.has(oi)) return;
    const displayTitle = o.titleJa || o.titleEn;
    const recentLabel = findRecentLabel_(recent, '', o.titleJa, [o.titleEn]);
    catalog.push({
      source: 'owned',
      songId: '',
      title: displayTitle,
      titleEn: o.titleJa ? o.titleEn : '',
      composer: o.composer,
      ownedComposer: '',
      category: o.category,
      publisher: o.publisher,
      salesType: '所蔵（既存）',
      estimatedPrice: 0,
      grade: o.grade,
      duration: o.duration,
      formation: '',
      youtubeUrl: '',
      publisherUrl: '',
      ownedNo: o.no,
      ownedRemarks: o.remarks,
      ownedCount: 1,
      isOwnedGroup: false,
      ownedGroupKind: '',
      ownedGroupCount: 0,
      searchText: '',
      hasDetails: false,
      lastRound: '',
      recentConcert: recentLabel
    });
  });

  // 並び順：所蔵(完全版) → 所蔵(組曲/分冊まとめ) → 所蔵(単曲・単楽章) → 過去投稿(未所蔵) → 五十音順
  const rank = x => {
    if (x.source === 'both' && x.hasDetails) return 0;
    if (x.isOwnedGroup) return 1;
    if (x.source === 'both' || x.source === 'owned') return 2;
    return 3;
  };
  catalog.sort((a, b) => {
    const rDiff = rank(a) - rank(b);
    if (rDiff !== 0) return rDiff;
    return a.title.localeCompare(b.title, 'ja');
  });

  const payload = { songs: catalog };
  putChunkedCache_('songs_master_v2', payload, 300);
  return payload;
}

// ==========================================
// 投稿受付（追記方式 ＋ 排他ロック ＋ 二重防止 ＋ 制限チェック）
// ==========================================
function handleSubmit_(body) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const settings = getPublicSettings_();
    if (settings.isClosed) {
      return { success: false, error: '現在は募集期間外（または締め切り済み）のため投稿できません。' };
    }

    const requestId = String(body.clientRequestId || '').trim();
    const submitterName = String(body.submitterName || '').trim();
    const normName = normalizeText_(submitterName);
    const items = Array.isArray(body.songs) ? body.songs : [];

    if (!submitterName || !normName) return { success: false, error: '投稿者名を入力してください。' };
    if (items.length === 0) return { success: false, error: '少なくとも1曲は入力してください。' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const subSheet = ss.getSheetByName(SHEETS.SUBMISSIONS);
    const songsSheet = ss.getSheetByName(SHEETS.SONGS);
    if (!subSheet || !songsSheet) {
      return { success: false, error: 'シートが初期化されていません。選曲係に連絡してください。' };
    }

    const subRows = subSheet.getLastRow() > 1 ? subSheet.getDataRange().getDisplayValues().slice(1) : [];

    if (requestId) {
      const cache = CacheService.getScriptCache();
      if (cache.get('req_' + requestId) || subRows.some(r => String(r[11] || '') === requestId)) {
        return { success: true, duplicateIgnored: true, message: 'すでに受け付け済みです。' };
      }
    }

    let existingTotal = 0, existingPart1 = 0, existingPart2 = 0;
    for (let i = 0; i < subRows.length; i++) {
      const r = subRows[i];
      if (String(r[1] || '') !== settings.roundId) continue;
      if (String(r[3] || '') !== '有効') continue;
      if (String(r[9] || '') !== normName) continue;

      existingTotal++;
      if (r[16] === '第1部系') existingPart1++;
      else existingPart2++;
    }

    let addPart1 = 0, addPart2 = 0;
    const cleaned = [];
    for (let i = 0; i < items.length; i++) {
      const s = items[i];
      const title = String(s.title || '').trim();
      const composer = String(s.composer || '').trim();
      let category = String(s.category || '').trim();
      if (category === '映画音楽') category = '映画・ミュージカル音楽';
      const publisher = String(s.publisher || '').trim();
      const salesType = String(s.salesType || '').trim();
      const rawPriceStr = String(s.estimatedPrice ?? '').replace(/[^\d]/g, '');
      const grade = String(s.grade || '').trim();
      const duration = formatDuration_(String(s.duration || '').trim());
      const youtubeUrl = String(s.youtubeUrl || '').trim();
      const publisherUrl = String(s.publisherUrl || '').trim();
      const formation = String(s.formation || '').trim();
      const remarks = String(s.remarks || '').trim();

      if (!title || !composer || !category || !publisher || !salesType || rawPriceStr === '' || !grade || !youtubeUrl || !formation) {
        return { success: false, error: `${i + 1}曲目に未入力の必須項目があります。` };
      }
      if (!PART1_CATEGORIES.includes(category) && !PART2_CATEGORIES.includes(category)) {
        return { success: false, error: `${i + 1}曲目のジャンル「${category}」が不正です。選択肢から選んでください。` };
      }
      if (!duration) {
        return { success: false, error: `${i + 1}曲目の演奏時間は「9:30」や「9分30秒」の形式で入力してください。` };
      }

      const partGroup = PART1_CATEGORIES.includes(category) ? '第1部系' : '第2部系';
      if (partGroup === '第1部系') addPart1++; else addPart2++;
      const normalizedPrice = (salesType === '所蔵（既存）' || salesType === '個人所有') ? 0 : Number(rawPriceStr);

      cleaned.push({
        quotedSongId: String(s.songId || '').trim(),
        title, composer, category, partGroup, publisher, salesType,
        estimatedPrice: normalizedPrice, grade, duration, youtubeUrl, publisherUrl, formation, remarks
      });
    }

    if (settings.maxTotal > 0 && existingTotal + cleaned.length > settings.maxTotal) {
      const rem = Math.max(0, settings.maxTotal - existingTotal);
      return { success: false, error: `投稿上限（合計${settings.maxTotal}曲）を超えます。現在の残り枠：${rem}曲。\n差し替えたい場合は「自分の投稿を確認・取り下げ」から先に取り下げてください。` };
    }
    if (settings.maxPart1 > 0 && existingPart1 + addPart1 > settings.maxPart1) {
      const rem = Math.max(0, settings.maxPart1 - existingPart1);
      return { success: false, error: `第1部系（吹奏楽曲・オケ編曲）の上限（${settings.maxPart1}曲）を超えます。残り枠：${rem}曲。` };
    }
    if (settings.maxPart2 > 0 && existingPart2 + addPart2 > settings.maxPart2) {
      const rem = Math.max(0, settings.maxPart2 - existingPart2);
      return { success: false, error: `第2部系（ポップス・映画等）の上限（${settings.maxPart2}曲）を超えます。残り枠：${rem}曲。` };
    }

    const songRows = songsSheet.getLastRow() > 1 ? songsSheet.getDataRange().getDisplayValues() : [SONG_HEADERS];
    const songRowByNorm = {};
    const songRowById = {};
    for (let i = 1; i < songRows.length; i++) {
      if (songRows[i][0]) songRowById[songRows[i][0]] = i;
      if (songRows[i][2]) songRowByNorm[songRows[i][2]] = i;
    }
    let nextSongNum = getNextSongNumber_(songRows);
    const recent = getRecentHistoryMap_(settings.excludeRecentN);
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');

    const newSubRows = [];
    const newSongRows = [];
    const batchSongIdByNorm = {};

    cleaned.forEach(item => {
      const normTitle = normalizeText_(item.title);
      const isQuoted = !!item.quotedSongId;
      const existIdx = item.quotedSongId && songRowById[item.quotedSongId] !== undefined
        ? songRowById[item.quotedSongId]
        : (songRowByNorm[normTitle] !== undefined ? songRowByNorm[normTitle] : -1);

      let songId = '';
      if (existIdx !== -1) {
        songId = songRows[existIdx][0];
        // ★既存Songsの「空欄のみ」安全に自動補完（既存値は上書きしない）
        const sr = songRows[existIdx];
        const fillBlank = (colIdx, val) => {
          if (!String(sr[colIdx] || '').trim() && val !== '' && val !== undefined) {
            songsSheet.getRange(existIdx + 1, colIdx + 1).setValue(val);
            sr[colIdx] = String(val);
          }
        };
        fillBlank(3, item.composer);
        fillBlank(4, item.category);
        fillBlank(5, item.publisher);
        if (item.salesType === '所蔵（既存）' || (!String(sr[6] || '').trim() && item.salesType !== '個人所有')) {
          fillBlank(6, item.salesType);
        }
        const curPrice = Number(String(sr[7] || '').replace(/[^\d]/g, '')) || 0;
        if (curPrice === 0 && item.estimatedPrice > 0 && item.salesType !== '個人所有') {
          songsSheet.getRange(existIdx + 1, 8).setValue(item.estimatedPrice).setNumberFormat('#,##0');
          sr[7] = String(item.estimatedPrice);
        }
        fillBlank(8, item.grade);
        if (!String(sr[9] || '').trim() && item.duration) {
          songsSheet.getRange(existIdx + 1, 10).setValue(item.duration).setNumberFormat('[h]:mm:ss');
          sr[9] = item.duration;
        }
        fillBlank(10, item.formation);
        fillBlank(11, item.youtubeUrl);
        fillBlank(12, item.publisherUrl);
        songsSheet.getRange(existIdx + 1, 14, 1, 2).setValues([[settings.roundName, nowStr]]);
      } else if (batchSongIdByNorm[normTitle]) {
        songId = batchSongIdByNorm[normTitle];
      } else {
        songId = 'S' + String(nextSongNum++).padStart(4, '0');
        batchSongIdByNorm[normTitle] = songId;
        newSongRows.push([
          songId, item.title, normTitle, item.composer, item.category,
          item.publisher,
          item.salesType === '個人所有' ? '' : item.salesType,
          item.salesType === '個人所有' ? '' : item.estimatedPrice,
          item.grade, item.duration, item.formation, item.youtubeUrl, item.publisherUrl,
          settings.roundName, nowStr
        ]);
      }

      const recentLabel = findRecentLabel_(recent, songId, item.title);
      const submissionId = 'SUB-' + Utilities.getUuid().slice(0, 8).toUpperCase();
      const submitType = isQuoted ? '過去曲再提案' : '新規投稿';

      newSubRows.push([
        submissionId, settings.roundId, nowStr, '有効', submitType,
        settings.roundId, 0, '', submitterName,
        normName, '', requestId,
        songId, item.title, item.composer, item.category, item.partGroup,
        item.publisher, item.salesType, item.estimatedPrice, item.grade, item.duration,
        item.formation, item.youtubeUrl, item.publisherUrl, item.remarks,
        recentLabel ? `要確認(${recentLabel})` : ''
      ]);
    });

    const subStartRow = subSheet.getLastRow() + 1;
    subSheet.getRange(subStartRow, 1, newSubRows.length, 27).setValues(newSubRows);
    subSheet.getRange(subStartRow, 2, newSubRows.length, 1).setNumberFormat('@');
    subSheet.getRange(subStartRow, 20, newSubRows.length, 1).setNumberFormat('#,##0');
    subSheet.getRange(subStartRow, 22, newSubRows.length, 1).setNumberFormat('[h]:mm:ss');
    subSheet.getRange(subStartRow, 30, newSubRows.length, 1).insertCheckboxes();

    if (newSongRows.length > 0) {
      const sgStartRow = songsSheet.getLastRow() + 1;
      songsSheet.getRange(sgStartRow, 1, newSongRows.length, SONG_HEADERS.length).setValues(newSongRows);
      songsSheet.getRange(sgStartRow, 8, newSongRows.length, 1).setNumberFormat('#,##0');
      songsSheet.getRange(sgStartRow, 10, newSongRows.length, 1).setNumberFormat('[h]:mm:ss');
    }

    if (requestId) CacheService.getScriptCache().put('req_' + requestId, '1', 600);
    clearAllCaches_();

    return {
      success: true,
      addedCount: newSubRows.length,
      counts: { total: existingTotal + cleaned.length, part1: existingPart1 + addPart1, part2: existingPart2 + addPart2 }
    };
  } finally {
    lock.releaseLock();
  }
}

// ==========================================
// 自分の投稿の確認・取り下げ（論理削除）
// ==========================================
function handleGetMySubmissions_(body) {
  const settings = getPublicSettings_();
  const normName = normalizeText_(body.submitterName || '');
  if (!normName) return { success: false, error: '投稿者名を選択（入力）してください。' };

  const subSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.SUBMISSIONS);
  const items = [];

  if (subSheet && subSheet.getLastRow() > 1) {
    const rows = subSheet.getDataRange().getDisplayValues().slice(1);
    rows.forEach(r => {
      if (String(r[1] || '') !== settings.roundId) return;
      if (String(r[3] || '') !== '有効') return;
      if (String(r[9] || '') !== normName) return;
      items.push({
        submissionId: String(r[0] || ''),
        submittedAt: String(r[2] || ''),
        submitType: String(r[4] || ''),
        title: String(r[13] || ''),
        composer: String(r[14] || ''),
        category: String(r[15] || ''),
        partGroup: String(r[16] || ''),
        publisher: String(r[17] || ''),
        salesType: String(r[18] || ''),
        estimatedPrice: Number(String(r[19] || '').replace(/[^\d]/g, '')) || 0,
        duration: formatDuration_(r[21] || '')
      });
    });
  }

  return { success: true, settings, items };
}

function handleWithdraw_(body) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const settings = getPublicSettings_();
    if (settings.isClosed) {
      return { success: false, error: '募集期間終了後は取り下げできません。選曲係へご連絡ください。' };
    }
    const normName = normalizeText_(body.submitterName || '');
    const targetId = String(body.submissionId || '').trim();
    if (!normName || !targetId) return { success: false, error: '必要な情報が不足しています。' };

    const subSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.SUBMISSIONS);
    if (!subSheet || subSheet.getLastRow() <= 1) return { success: false, error: '対象の投稿が見つかりません。' };

    const rows = subSheet.getDataRange().getDisplayValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '') !== targetId) continue;
      if (String(rows[i][1] || '') !== settings.roundId) return { success: false, error: '今回の募集の投稿ではないため取り下げできません。' };
      if (String(rows[i][9] || '') !== normName) {
        return { success: false, error: '投稿者名が一致しないため取り下げできません。' };
      }
      if (String(rows[i][3] || '') !== '有効') return { success: false, error: 'すでに取り下げ済みです。' };
      subSheet.getRange(i + 1, 4).setValue('取り下げ');
      clearAllCaches_();
      return { success: true, message: '投稿を取り下げました。' };
    }
    return { success: false, error: '対象の投稿が見つかりません。' };
  } finally {
    lock.releaseLock();
  }
}

// ==========================================
// 団員投票用Googleフォームの自動作成（パターンA：1曲1問・詳細付き・チェックボックス1択）
// ==========================================
function createVotingForm() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listData = getPublicListData_();
  const settings = listData.settings;
  const items = listData.items;

  if (items.length === 0) {
    ui.alert('お知らせ', `現在の募集回次（${settings.roundId}）に有効な投稿が1件もありません。`, ui.ButtonSet.OK);
    return;
  }

  const confirm = ui.alert(
    '投票フォームの作成',
    `${settings.roundName}（${items.length}曲）の団員投票用Googleフォームを作成し、回答先をこのスプレッドシートへ接続します。\nよろしいですか？`,
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const form = FormApp.create(`${settings.roundName} 選曲アンケート（やってみたい曲調査）`);
  const listUrl = settings.publicSiteUrl ? `${settings.publicSiteUrl.replace(/\/$/, '')}/list.html` : '';
  form.setDescription(
    `演奏してみたいと思う曲に「演奏してみたい」のチェックを入れて送信してください（何曲でも選択可能です）。\n` +
    (listUrl ? `\n一覧・検索・楽器編成の確認はこちら：\n${listUrl}\n` : '') +
    `\n※参考音源URLや演奏時間・概算費用は各曲の説明欄に記載しています。`
  );

  form.addTextItem().setTitle('お名前（重複回答の確認用）').setRequired(true);

  let currentGenre = '';
  items.forEach(it => {
    if (it.category !== currentGenre) {
      currentGenre = it.category;
      form.addSectionHeaderItem().setTitle(`■ ${currentGenre}（${it.partGroup}）`);
    }
    const priceText = it.estimatedPrice ? `¥${Number(it.estimatedPrice).toLocaleString()}` : '¥0 / 要確認';
    const helpLines = [
      `作編曲：${it.composer}`,
      `出版社：${it.publisher}（${it.salesType}／概算 ${priceText}）`,
      `グレード：${it.grade} ／ 演奏時間：${it.duration}`,
      `参考音源：${it.youtubeUrl}`
    ];
    if (it.remarks) helpLines.push(`備考：${it.remarks}`);
    if (it.submitType === '前回持越し') {
      helpLines.push(`※前回高関心からの持越し（持越${it.carryoverCount}回目${it.prevVotes ? '・前回 ' + it.prevVotes : ''}）`);
    }
    if (it.recentConcert) {
      helpLines.push(`※参考：直近演奏履歴あり（${it.recentConcert}）`);
    }

    form.addCheckboxItem()
      .setTitle(`[${it.submissionId}] ${it.title}`)
      .setHelpText(helpLines.join('\n'))
      .setChoiceValues(['演奏してみたい'])
      .setRequired(false);
  });

  const beforeIds = new Set(ss.getSheets().map(s => s.getSheetId()));
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();
  Utilities.sleep(1500);

  let responseSheetName = '';
  const newSheet = ss.getSheets().find(s => !beforeIds.has(s.getSheetId()));
  if (newSheet) {
    const baseName = `投票回答_${settings.roundId}`;
    responseSheetName = ss.getSheetByName(baseName)
      ? `${baseName}_${Utilities.formatDate(new Date(), 'Asia/Tokyo', 'MMdd_HHmm')}`
      : baseName;
    newSheet.setName(responseSheetName);
  }

  const publishedUrl = form.getPublishedUrl();
  const editUrl = form.getEditUrl();
  setSettingValue_('voting_form_url', publishedUrl);
  if (responseSheetName) setSettingValue_('voting_response_sheet', responseSheetName);
  clearAllCaches_();

  ui.alert(
    '🎉 投票フォームを作成しました！',
    `回答タブ「${responseSheetName || 'フォームの回答'}」をこのスプレッドシートに追加しました。\n\n【団員共有用URL（回答URL）】\n${publishedUrl}\n\n【管理者用編集URL】\n${editUrl}\n\n※回答URLは Settings シートにも保存しました。\n※閲覧ページ(list.html)にボタンを出したい時は Settings の show_voting_link を TRUE にしてください。`,
    ui.ButtonSet.OK
  );
}

// ==========================================
// 投票結果を集計して Submissions（投票希望数・投票率）へ反映
// ==========================================
function aggregateVotesToSubmissions() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getPublicSettings_();
  const resSheetName = settings.votingResponseSheet;

  if (!resSheetName) {
    ui.alert('エラー', 'Settingsシートの「voting_response_sheet」に投票回答タブ名が設定されていません。', ui.ButtonSet.OK);
    return;
  }
  const resSheet = ss.getSheetByName(resSheetName);
  const subSheet = ss.getSheetByName(SHEETS.SUBMISSIONS);
  if (!resSheet || !subSheet) {
    ui.alert('エラー', `シート「${resSheetName}」または「Submissions」が見つかりません。`, ui.ButtonSet.OK);
    return;
  }

  const resRows = resSheet.getDataRange().getDisplayValues();
  if (resRows.length <= 1) {
    ui.alert('お知らせ', 'まだ投票回答が0件です。', ui.ButtonSet.OK);
    return;
  }

  const resHeaders = resRows[0];
  const answers = resRows.slice(1).filter(r => r.some(c => String(c || '').trim() !== ''));
  const totalVoters = answers.length;

  const voteCounts = {};
  for (let col = 0; col < resHeaders.length; col++) {
    const m = String(resHeaders[col] || '').match(/^\[(SUB-[A-Z0-9]+)\]/);
    if (!m) continue;
    const subId = m[1];
    let cnt = 0;
    answers.forEach(r => { if (String(r[col] || '').trim() !== '') cnt++; });
    voteCounts[subId] = cnt;
  }

  const subLastRow = subSheet.getLastRow();
  if (subLastRow <= 1) return;
  const subRows = subSheet.getDataRange().getDisplayValues().slice(1);
  let updated = 0;

  for (let i = 0; i < subRows.length; i++) {
    const subId = String(subRows[i][0] || '').trim();
    if (voteCounts[subId] !== undefined) {
      const cnt = voteCounts[subId];
      const rate = totalVoters > 0 ? cnt / totalVoters : 0;
      subSheet.getRange(i + 2, 28, 1, 2).setValues([[cnt, rate]]);
      subSheet.getRange(i + 2, 29).setNumberFormat('0.0%');
      updated++;
    }
  }

  ui.alert('集計完了', `回答者数：${totalVoters} 名\n集計を反映した曲数：${updated} 曲\n\n※Submissionsシートを「投票希望数」や「投票率」で並べ替えて選考・持越しチェックにご活用ください。`, ui.ButtonSet.OK);
}

// ==========================================
// 関心度が高かった曲の一部持越し（A案：選曲係チェック済みのみ）
// ==========================================
function carryOverCheckedSongs() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getPublicSettings_();
  const subSheet = ss.getSheetByName(SHEETS.SUBMISSIONS);
  if (!subSheet || subSheet.getLastRow() <= 1) return;

  const rows = subSheet.getDataRange().getDisplayValues().slice(1);

  const currentNorms = new Set();
  const currentSongIds = new Set();
  rows.forEach(r => {
    if (String(r[1] || '') === settings.roundId && String(r[3] || '') === '有効') {
      if (r[12]) currentSongIds.add(String(r[12]).trim());
      if (r[13]) currentNorms.add(normalizeText_(r[13]));
    }
  });

  const candidates = [];
  const seenBatchNorms = new Set();
  const seenBatchSongIds = new Set();
  let sameRoundCount = 0, skippedByLimit = 0, skippedAdopted = 0, skippedDup = 0;

  rows.forEach((r, idx) => {
    if (String(r[29] || '').toUpperCase() !== 'TRUE') return;
    if (String(r[3] || '') !== '有効') return;

    if (String(r[1] || '') === settings.roundId) { sameRoundCount++; return; }

    const decision = String(r[31] || '').trim();
    if (decision && decision !== '不採用' && decision !== '次点持越') { skippedAdopted++; return; }

    const prevCount = parseInt(r[6], 10) || 0;
    if (settings.carryoverMaxTimes > 0 && prevCount >= settings.carryoverMaxTimes) { skippedByLimit++; return; }

    const songId = String(r[12] || '').trim();
    const normTitle = normalizeText_(r[13] || '');
    if ((songId && (currentSongIds.has(songId) || seenBatchSongIds.has(songId))) || currentNorms.has(normTitle) || seenBatchNorms.has(normTitle)) {
      skippedDup++;
      return;
    }

    if (songId) seenBatchSongIds.add(songId);
    if (normTitle) seenBatchNorms.add(normTitle);
    candidates.push({ rowIndex: idx + 2, row: r });
  });

  if (candidates.length === 0) {
    let msg = `今回の募集回次（${settings.roundId}）へ持ち越せる曲が見つかりませんでした。`;
    if (sameRoundCount > 0) {
      msg += `\n\n⚠️ チェックされた ${sameRoundCount} 曲は、すでに現在の round_id（${settings.roundId}）の曲です。\n先に Settings シートの「round_id」を新しい回次（例: 2027_2）に書き換えてから実行してください。`;
    }
    if (skippedByLimit > 0) msg += `\n・持越し回数上限（${settings.carryoverMaxTimes}回）超過：${skippedByLimit}曲`;
    if (skippedAdopted > 0) msg += `\n・採用済みのため除外：${skippedAdopted}曲`;
    if (skippedDup > 0) msg += `\n・すでに今回分へ登録済み（または重複チェック）：${skippedDup}曲`;
    ui.alert('お知らせ', msg, ui.ButtonSet.OK);
    return;
  }

  const confirm = ui.alert(
    '持越しの確認',
    `チェックされた ${candidates.length} 曲を、今回の募集回次（${settings.roundId}）へ持ち越します。\n（※持越し分は団員の個人上限枠を消費しません）\n\nよろしいですか？`,
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const freshRows = subSheet.getLastRow() > 1 ? subSheet.getDataRange().getDisplayValues().slice(1) : [];
    const freshNorms = new Set();
    const freshSongIds = new Set();
    freshRows.forEach(r => {
      if (String(r[1] || '').trim() === settings.roundId && String(r[3] || '').trim() === '有効') {
        if (r[12]) freshSongIds.add(String(r[12]).trim());
        if (r[13]) freshNorms.add(normalizeText_(r[13]));
      }
    });

    const recent = getRecentHistoryMap_(settings.excludeRecentN);
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
    const newRows = [];
    const processed = [];

    candidates.forEach(c => {
      const r = c.row;
      const songId = String(r[12] || '').trim();
      const title = String(r[13] || '').trim();
      const normTitle = normalizeText_(title);
      if ((songId && freshSongIds.has(songId)) || freshNorms.has(normTitle)) {
        skippedDup++;
        return;
      }
      const recentLabel = findRecentLabel_(recent, songId, title);
      const prevVotes = r[27] ? `${r[27]}票${r[28] ? '(' + r[28] + ')' : ''}` : String(r[7] || '');
      const nextCarryCount = (parseInt(r[6], 10) || 0) + 1;
      const originRound = String(r[5] || r[1] || '');
      const newSubId = 'SUB-' + Utilities.getUuid().slice(0, 8).toUpperCase();
      const salesType = String(r[18] || '').trim();
      const priceNum = (salesType === '所蔵（既存）' || salesType === '個人所有')
        ? 0
        : (Number(String(r[19] || '').replace(/[^\d]/g, '')) || 0);

      newRows.push([
        newSubId, settings.roundId, nowStr, '有効', '前回持越し',
        originRound, nextCarryCount, prevVotes, '前回持越し',
        '', '', '',
        songId, title, r[14], r[15], r[16],
        r[17], salesType, priceNum, r[20], formatDuration_(r[21] || ''),
        r[22], r[23], r[24], r[25],
        recentLabel ? `要確認(${recentLabel})` : ''
      ]);
      if (songId) freshSongIds.add(songId);
      if (normTitle) freshNorms.add(normTitle);
      processed.push(c);
    });

    if (newRows.length === 0) {
      ui.alert('お知らせ', `持ち越せる新規対象曲がありませんでした。（重複スキップ：${skippedDup}曲）`, ui.ButtonSet.OK);
      return;
    }

    const startRow = subSheet.getLastRow() + 1;
    subSheet.getRange(startRow, 1, newRows.length, 27).setValues(newRows);
    subSheet.getRange(startRow, 2, newRows.length, 1).setNumberFormat('@');
    subSheet.getRange(startRow, 20, newRows.length, 1).setNumberFormat('#,##0');
    subSheet.getRange(startRow, 22, newRows.length, 1).setNumberFormat('[h]:mm:ss');
    subSheet.getRange(startRow, 30, newRows.length, 1).insertCheckboxes();

    processed.forEach(c => subSheet.getRange(c.rowIndex, 30).setValue(false));
    clearAllCaches_();

    let doneMsg = `${newRows.length} 曲を ${settings.roundId} へ持ち越しました！`;
    if (skippedByLimit > 0) doneMsg += `\n（持越し上限超過でスキップ：${skippedByLimit}曲）`;
    if (skippedDup > 0) doneMsg += `\n（重複のためスキップ：${skippedDup}曲）`;
    ui.alert('完了', doneMsg, ui.ButtonSet.OK);
  } finally {
    lock.releaseLock();
  }
}

// ==========================================
// 旧シート（第34回候補曲）からの持越し機能
// ==========================================
function findHeaderCol_(headers, candidates) {
  for (let i = 0; i < candidates.length; i++) {
    const target = normalizeText_(candidates[i]);
    const idx = headers.findIndex(h => normalizeText_(h) === target);
    if (idx !== -1) return idx;
  }
  return -1;
}

function isScrapableUrl_(url) {
  const u = String(url || '').trim();
  if (!/^https?:\/\//i.test(u)) return false;
  return u.includes('fostermusic.jp') ||
    u.includes('gakufu.co.jp') ||
    u.includes('rocketmusic') ||
    u.includes('winds-score.com') ||
    u.includes('brain-shop.net') ||
    u.includes('ymm.co.jp') ||
    u.includes('cafua.shop') ||
    u.includes('cafua');
}

function ensureLegacyCarryoverColumn_(legacySheet) {
  const lastRow = legacySheet.getLastRow();
  const lastCol = Math.max(legacySheet.getLastColumn(), 1);
  const headers = legacySheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(h => String(h || '').trim());

  let colIdx = findHeaderCol_(headers, ['次回持越', '持越', '持ち越し']);
  let created = false;
  if (colIdx === -1) {
    colIdx = lastCol;
    const colNum = colIdx + 1;
    legacySheet.getRange(1, colNum).setValue('次回持越').setFontWeight('bold').setBackground('#fff2cc');
    created = true;
  }

  const colNum = colIdx + 1;
  if (lastRow > 1) {
    legacySheet.getRange(2, colNum, lastRow - 1, 1).insertCheckboxes();
  }
  return { colIdx, colNum, created };
}

function carryOverFromLegacySheet() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const legacySheet = ss.getSheetByName(SHEETS.LEGACY);
  const subSheet = ss.getSheetByName(SHEETS.SUBMISSIONS);
  const songsSheet = ss.getSheetByName(SHEETS.SONGS);

  if (!legacySheet) {
    ui.alert('エラー', `「${SHEETS.LEGACY}」シートが見つかりません。`, ui.ButtonSet.OK);
    return;
  }
  if (!subSheet || !songsSheet) {
    ui.alert('エラー', '「Submissions」または「Songs」シートが見つかりません。先に初期セットアップを実行してください。', ui.ButtonSet.OK);
    return;
  }
  if (legacySheet.getLastRow() <= 1) {
    ui.alert('お知らせ', `「${SHEETS.LEGACY}」にデータがありません。`, ui.ButtonSet.OK);
    return;
  }

  const legacyRows = legacySheet.getDataRange().getDisplayValues();
  const headers = legacyRows[0].map(h => String(h || '').trim());
  const cCarry = findHeaderCol_(headers, ['次回持越', '持越', '持ち越し']);

  if (cCarry === -1) {
    const addRes = ui.alert(
      '「次回持越」列がありません',
      `「${SHEETS.LEGACY}」に「次回持越」チェックボックス列が見つかりませんでした。\n今すぐ右端に「次回持越」列を追加しますか？`,
      ui.ButtonSet.YES_NO
    );
    if (addRes === ui.Button.YES) {
      ensureLegacyCarryoverColumn_(legacySheet);
      ui.alert('追加完了', `「${SHEETS.LEGACY}」の右端に「次回持越」列とチェックボックスを追加しました。\n持ち越したい曲にチェックを入れてから、もう一度実行してください。`, ui.ButtonSet.OK);
    }
    return;
  }

  const cTitle = findHeaderCol_(headers, ['曲名', '正式曲名']);
  if (cTitle === -1) {
    ui.alert('エラー', `「${SHEETS.LEGACY}」に「曲名」列が見つかりません。`, ui.ButtonSet.OK);
    return;
  }

  const cCompArr = findHeaderCol_(headers, ['作曲者/編曲者', '作編曲者', '作曲/編曲']);
  const cComp = findHeaderCol_(headers, ['作曲者', '作曲']);
  const cArr = findHeaderCol_(headers, ['編曲者', '編曲']);
  const cGenre = findHeaderCol_(headers, ['ジャンル', 'カテゴリ']);
  const cPub = findHeaderCol_(headers, ['出版社']);
  const cSales = findHeaderCol_(headers, ['購入/レンタル', '区分', '販売形態']);
  const cPrice = findHeaderCol_(headers, ['概算費用', '費用', '価格', '金額']);
  const cGrade = findHeaderCol_(headers, ['グレード', '難易度']);
  const cDur = findHeaderCol_(headers, ['演奏時間', '時間']);
  const cForm = findHeaderCol_(headers, ['楽器編成', '編成']);
  const cYt = findHeaderCol_(headers, ['YouTube URL', 'YouTube', '音源URL', '参考音源URL']);
  const cUrl = findHeaderCol_(headers, ['楽譜サイトURL', '出版社URL', '楽譜URL', 'URL']);
  const cRemarks = findHeaderCol_(headers, ['備考', 'メモ', 'コメント']);
  const cOrigin = findHeaderCol_(headers, ['元募集回次', '募集回次ID', '募集回次']);
  const cVotes = findHeaderCol_(headers, ['前回投票数', '得票数', '投票希望数', '投票数']);

  const settings = getPublicSettings_();
  const subRows = subSheet.getLastRow() > 1 ? subSheet.getDataRange().getDisplayValues().slice(1) : [];
  const currentNorms = new Set();
  const currentSongIds = new Set();
  subRows.forEach(r => {
    if (String(r[1] || '').trim() === settings.roundId && String(r[3] || '').trim() === '有効') {
      if (r[12]) currentSongIds.add(String(r[12]).trim());
      if (r[13]) currentNorms.add(normalizeText_(r[13]));
    }
  });

  const validSalesTypes = ['購入', 'レンタル', '所蔵（既存）', '個人所有', '不明・要確認'];
  const validCategories = PART1_CATEGORIES.concat(PART2_CATEGORIES);
  const getVal = (row, idx) => (idx >= 0 ? String(row[idx] || '').trim() : '');

  const candidates = [];
  const seenBatchNorms = new Set();
  let skippedDup = 0;
  let skippedEmptyTitle = 0;

  for (let i = 1; i < legacyRows.length; i++) {
    const r = legacyRows[i];
    if (String(r[cCarry] || '').trim().toUpperCase() !== 'TRUE') continue;

    const title = getVal(r, cTitle);
    if (!title) { skippedEmptyTitle++; continue; }

    const normTitle = normalizeText_(title);
    if (currentNorms.has(normTitle) || seenBatchNorms.has(normTitle)) {
      skippedDup++;
      continue;
    }
    seenBatchNorms.add(normTitle);

    let composer = getVal(r, cCompArr);
    if (!composer) {
      const comp = getVal(r, cComp);
      const arr = getVal(r, cArr);
      composer = arr ? (comp ? `${comp} / 編曲: ${arr}` : `編曲: ${arr}`) : comp;
    }

    const rawCat = getVal(r, cGenre);
    const category = rawCat === '映画音楽' ? '映画・ミュージカル音楽' : rawCat;
    const rawSales = getVal(r, cSales);
    const salesType = validSalesTypes.includes(rawSales) ? rawSales : '';
    const rawPriceStr = getVal(r, cPrice).replace(/[^\d]/g, '');

    const rawVotes = getVal(r, cVotes);
    const prevVotes = /^\d+$/.test(rawVotes) ? `${rawVotes}票` : rawVotes;

    candidates.push({
      rowIndex: i + 1,
      title,
      normTitle,
      composer,
      category,
      publisher: getVal(r, cPub),
      salesType,
      estimatedPrice: rawPriceStr !== '' ? Number(rawPriceStr) : null,
      grade: getVal(r, cGrade),
      duration: formatDuration_(getVal(r, cDur)),
      formation: getVal(r, cForm),
      youtubeUrl: getVal(r, cYt),
      publisherUrl: getVal(r, cUrl),
      remarks: getVal(r, cRemarks),
      originRound: getVal(r, cOrigin) || SHEETS.LEGACY,
      prevVotes
    });
  }

  if (candidates.length === 0) {
    let msg = `「${SHEETS.LEGACY}」で今回の募集回次（${settings.roundId}）へ持ち越せる曲が見つかりませんでした。`;
    if (skippedDup > 0) msg += `\n・すでに今回分へ登録済み（または重複チェック）：${skippedDup}曲`;
    if (skippedEmptyTitle > 0) msg += `\n・曲名が空欄のため除外：${skippedEmptyTitle}曲`;
    ui.alert('お知らせ', msg, ui.ButtonSet.OK);
    return;
  }

  const confirm = ui.alert(
    `${SHEETS.LEGACY}からの持越し確認`,
    `「${SHEETS.LEGACY}」でチェックされた ${candidates.length} 曲を、今回の募集回次（${settings.roundId}）へ持ち越します。\n（※持越し分は団員の個人上限枠を消費しません）\n\n不足項目（出版社・区分・費用・編成等）は Songs マスター・所蔵楽譜・楽譜サイトURLから自動補完を試みます。\nよろしいですか？`,
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const freshSubRows = subSheet.getLastRow() > 1 ? subSheet.getDataRange().getDisplayValues().slice(1) : [];
    const freshNorms = new Set();
    const freshSongIds = new Set();
    freshSubRows.forEach(r => {
      if (String(r[1] || '').trim() === settings.roundId && String(r[3] || '').trim() === '有効') {
        if (r[12]) freshSongIds.add(String(r[12]).trim());
        if (r[13]) freshNorms.add(normalizeText_(r[13]));
      }
    });

    const songRows = songsSheet.getLastRow() > 1 ? songsSheet.getDataRange().getDisplayValues() : [SONG_HEADERS];
    const songRowByNorm = {};
    for (let i = 1; i < songRows.length; i++) {
      const nt = String(songRows[i][2] || '').trim() || normalizeText_(songRows[i][1] || '');
      if (nt && songRowByNorm[nt] === undefined) songRowByNorm[nt] = i;
    }
    let nextSongNum = getNextSongNumber_(songRows);

    const ownedList = getOwnedScores_();
    const recent = getRecentHistoryMap_(settings.excludeRecentN);
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');

    const newSubRows = [];
    const newSongRows = [];
    const processedCandidates = [];

    let ownedMatchedCount = 0;
    let scrapeSuccessCount = 0;
    let scrapeFailCount = 0;
    let unknownSalesCount = 0;
    let missingCategoryCount = 0;
    let skippedDupBySongId = 0;

    candidates.forEach(c => {
      if (freshNorms.has(c.normTitle)) {
        skippedDupBySongId++;
        return;
      }

      const existIdx = songRowByNorm[c.normTitle] !== undefined ? songRowByNorm[c.normTitle] : -1;
      const sr = existIdx !== -1 ? songRows[existIdx] : null;
      const existingSongId = sr ? String(sr[0] || '').trim() : '';
      if (existingSongId && freshSongIds.has(existingSongId)) {
        skippedDupBySongId++;
        return;
      }

      let composer = c.composer;
      let category = c.category;
      let publisher = c.publisher;
      let salesType = c.salesType;
      let estimatedPrice = c.estimatedPrice;
      let grade = c.grade;
      let duration = c.duration;
      let formation = c.formation;
      let youtubeUrl = c.youtubeUrl;
      let publisherUrl = c.publisherUrl;
      let remarks = c.remarks;

      // 1) Songs マスターから空欄を補完
      if (sr) {
        if (!composer) composer = String(sr[3] || '').trim();
        if (!category) {
          const sCat = String(sr[4] || '').trim();
          category = sCat === '映画音楽' ? '映画・ミュージカル音楽' : sCat;
        }
        if (!publisher) publisher = String(sr[5] || '').trim();
        const sSales = String(sr[6] || '').trim();
        if (!salesType && validSalesTypes.includes(sSales)) salesType = sSales;
        const sPriceRaw = String(sr[7] || '').replace(/[^\d]/g, '');
        if ((estimatedPrice === null || estimatedPrice === 0) && sPriceRaw !== '' && Number(sPriceRaw) > 0) {
          estimatedPrice = Number(sPriceRaw);
        }
        if (!grade) grade = String(sr[8] || '').trim();
        if (!duration) duration = formatDuration_(sr[9] || '');
        if (!formation) formation = String(sr[10] || '').trim();
        if (!youtubeUrl) youtubeUrl = String(sr[11] || '').trim();
        if (!publisherUrl) publisherUrl = String(sr[12] || '').trim();
      }

      // 2) 所蔵楽譜と照合して補完
      const owned = ownedList.find(o => (o.normJa && o.normJa === c.normTitle) || (o.normEn && o.normEn === c.normTitle));
      if (owned) {
        ownedMatchedCount++;
        if (!salesType || salesType === '不明・要確認') {
          salesType = '所蔵（既存）';
          estimatedPrice = 0;
        }
        if (!composer && owned.composer) composer = owned.composer;
        if (!publisher && owned.publisher) publisher = owned.publisher;
        if (!category && owned.category) category = owned.category;
        if (!grade && owned.grade) grade = owned.grade;
        if (!duration && owned.duration) duration = owned.duration;
        if (owned.no) {
          const tag = `【所蔵NO.${owned.no}】`;
          if (!remarks.includes(tag)) {
            remarks = [tag, owned.remarks || '', remarks].filter(Boolean).join(' ').trim();
          }
        }
      }

      // 3) 楽譜サイトURLがあり不足項目がある場合はスクレイピングで補完を試行
      const keepZero = (salesType === '所蔵（既存）' || salesType === '個人所有');
      const needsScrape = isScrapableUrl_(publisherUrl) && (
        !composer ||
        !publisher ||
        !salesType ||
        salesType === '不明・要確認' ||
        (!keepZero && (estimatedPrice === null || estimatedPrice === 0)) ||
        !grade ||
        !duration ||
        !formation ||
        !youtubeUrl
      );

      if (needsScrape) {
        try {
          const scraped = handleScrape_(publisherUrl);
          if (scraped && scraped.success && scraped.data) {
            const d = scraped.data;
            scrapeSuccessCount++;
            if (!composer) {
              let scComp = d.composer || '';
              if (d.arranger) scComp += (scComp ? ` / 編曲: ${d.arranger}` : `編曲: ${d.arranger}`);
              composer = scComp;
            }
            if (!publisher && d.publisher) publisher = d.publisher;
            if (!keepZero && (!salesType || salesType === '不明・要確認')) {
              salesType = validSalesTypes.includes(d.salesType) ? d.salesType : '購入';
            }
            const scPrice = Number(String(d.estimatedPrice || '').replace(/[^\d]/g, '')) || 0;
            if (!keepZero && (estimatedPrice === null || estimatedPrice === 0) && scPrice > 0) {
              estimatedPrice = scPrice;
            }
            if (!grade && d.grade) grade = d.grade;
            if (!duration && d.duration) duration = formatDuration_(d.duration);
            if (!formation && d.formation) formation = d.formation;
            if (!youtubeUrl && d.youtubeUrl) {
              youtubeUrl = d.youtubeUrl;
              if (Array.isArray(d.extraYoutubeVideos) && d.extraYoutubeVideos.length > 0) {
                const extraLines = d.extraYoutubeVideos
                  .filter(v => v && v.url && !remarks.includes(v.url))
                  .map((v, idx) => `${v.label || `音源${idx + 2}`}${v.durationLabel ? ` (${v.durationLabel})` : ''}: ${v.url}`);
                if (extraLines.length > 0) {
                  remarks = [remarks, '【参考音源（2本目以降）】\n' + extraLines.join('\n')].filter(Boolean).join('\n');
                }
              }
            }
          } else {
            scrapeFailCount++;
          }
        } catch (e) {
          console.error(`${SHEETS.LEGACY}持越しスクレイピング失敗:`, publisherUrl, e);
          scrapeFailCount++;
        }
      }

      // 4) 最終フォールバック
      if (!validSalesTypes.includes(salesType)) {
        salesType = '不明・要確認';
      }
      if (salesType === '不明・要確認') unknownSalesCount++;
      const finalPrice = (salesType === '所蔵（既存）' || salesType === '個人所有') ? 0 : (estimatedPrice || 0);
      if (!validCategories.includes(category)) missingCategoryCount++;
      const partGroup = PART1_CATEGORIES.includes(category) ? '第1部系' : (category ? '第2部系' : '');

      // 5) Songs マスターへ安全同期（既存曲は空欄のみ補完、未登録曲は新規追加）
      let songId = '';
      if (sr) {
        songId = existingSongId || ('S' + String(nextSongNum++).padStart(4, '0'));
        if (!existingSongId) {
          songsSheet.getRange(existIdx + 1, 1).setValue(songId);
          sr[0] = songId;
        }
        const fillBlank = (colIdx, val) => {
          if (!String(sr[colIdx] || '').trim() && val !== '' && val !== undefined && val !== null) {
            songsSheet.getRange(existIdx + 1, colIdx + 1).setValue(val);
            sr[colIdx] = String(val);
          }
        };
        fillBlank(3, composer);
        fillBlank(4, category);
        fillBlank(5, publisher);
        if (salesType === '所蔵（既存）' || (!String(sr[6] || '').trim() && salesType !== '個人所有' && salesType !== '不明・要確認')) {
          fillBlank(6, salesType);
        }
        const curPrice = Number(String(sr[7] || '').replace(/[^\d]/g, '')) || 0;
        if (curPrice === 0 && finalPrice > 0 && salesType !== '個人所有') {
          songsSheet.getRange(existIdx + 1, 8).setValue(finalPrice).setNumberFormat('#,##0');
          sr[7] = String(finalPrice);
        }
        fillBlank(8, grade);
        if (!String(sr[9] || '').trim() && duration) {
          songsSheet.getRange(existIdx + 1, 10).setValue(duration).setNumberFormat('[h]:mm:ss');
          sr[9] = duration;
        }
        fillBlank(10, formation);
        fillBlank(11, youtubeUrl);
        fillBlank(12, publisherUrl);
        songsSheet.getRange(existIdx + 1, 14, 1, 2).setValues([[settings.roundName, nowStr]]);
      } else {
        songId = 'S' + String(nextSongNum++).padStart(4, '0');
        songRowByNorm[c.normTitle] = -1;
        newSongRows.push([
          songId, c.title, c.normTitle, composer, category,
          publisher,
          (salesType === '個人所有' || salesType === '不明・要確認') ? '' : salesType,
          (salesType === '個人所有' || salesType === '不明・要確認') ? '' : finalPrice,
          grade, duration, formation, youtubeUrl, publisherUrl,
          settings.roundName, nowStr
        ]);
      }

      const recentLabel = findRecentLabel_(recent, songId, c.title);
      const newSubId = 'SUB-' + Utilities.getUuid().slice(0, 8).toUpperCase();

      newSubRows.push([
        newSubId, settings.roundId, nowStr, '有効', '前回持越し',
        c.originRound, 1, c.prevVotes, '前回持越し',
        '', '', '',
        songId, c.title, composer, category, partGroup,
        publisher, salesType, finalPrice, grade, duration,
        formation, youtubeUrl, publisherUrl, remarks,
        recentLabel ? `要確認(${recentLabel})` : ''
      ]);
      freshNorms.add(c.normTitle);
      freshSongIds.add(songId);
      processedCandidates.push(c);
    });

    if (newSubRows.length === 0) {
      ui.alert('お知らせ', `持ち越せる新規対象曲がありませんでした。（重複スキップ：${skippedDup + skippedDupBySongId}曲）`, ui.ButtonSet.OK);
      return;
    }

    const startRow = subSheet.getLastRow() + 1;
    subSheet.getRange(startRow, 1, newSubRows.length, 27).setValues(newSubRows);
    subSheet.getRange(startRow, 2, newSubRows.length, 1).setNumberFormat('@');
    subSheet.getRange(startRow, 20, newSubRows.length, 1).setNumberFormat('#,##0');
    subSheet.getRange(startRow, 22, newSubRows.length, 1).setNumberFormat('[h]:mm:ss');
    subSheet.getRange(startRow, 30, newSubRows.length, 1).insertCheckboxes();

    if (newSongRows.length > 0) {
      const sgStartRow = songsSheet.getLastRow() + 1;
      songsSheet.getRange(sgStartRow, 1, newSongRows.length, SONG_HEADERS.length).setValues(newSongRows);
      songsSheet.getRange(sgStartRow, 8, newSongRows.length, 1).setNumberFormat('#,##0');
      songsSheet.getRange(sgStartRow, 10, newSongRows.length, 1).setNumberFormat('[h]:mm:ss');
    }

    processedCandidates.forEach(c => legacySheet.getRange(c.rowIndex, cCarry + 1).setValue(false));
    clearAllCaches_();

    const summary = [`「${SHEETS.LEGACY}」から ${newSubRows.length} 曲を ${settings.roundId} へ持ち越しました！`];
    if (ownedMatchedCount > 0) summary.push(`・所蔵楽譜と一致（自動補完）：${ownedMatchedCount}曲`);
    if (scrapeSuccessCount > 0) summary.push(`・楽譜サイトURLから自動取得成功：${scrapeSuccessCount}曲`);
    if (scrapeFailCount > 0) summary.push(`・楽譜サイトURLの自動取得に失敗：${scrapeFailCount}曲`);
    if (skippedDup + skippedDupBySongId > 0) summary.push(`・今回分へ登録済みのためスキップ：${skippedDup + skippedDupBySongId}曲`);
    if (unknownSalesCount > 0 || missingCategoryCount > 0) {
      summary.push('');
      if (unknownSalesCount > 0) summary.push(`⚠️ 区分が「不明・要確認」の曲が ${unknownSalesCount} 曲あります。必要に応じて Submissions シートで補完してください。`);
      if (missingCategoryCount > 0) summary.push(`⚠️ ジャンルが未設定または6種以外の曲が ${missingCategoryCount} 曲あります（一覧表示のため Submissions で設定してください）。`);
    }
    ui.alert('完了', summary.join('\n'), ui.ButtonSet.OK);
  } finally {
    lock.releaseLock();
  }
}

// ==========================================
// 公式サイトから History シートへ定期演奏会履歴を取り込み
// ==========================================
function toHalfWidthDigits_(str) {
  return String(str || '').replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0));
}

function extractNextHistoryPageUrl_(html) {
  const m = String(html || '').match(/<div[^>]*class="[^"]*pager-links[^"]*"[^>]*>[\s\S]*?<a[^>]+href="([^"]+)"[^>]*>(?:<[^>]+>)*\s*次へ/i);
  return m ? decodeHtmlEntities_(m[1]).trim() : '';
}

function parseHistorySongLine_(rawLine) {
  let s = String(rawLine || '').trim();
  s = s.replace(/^[・･•]\s*/, '').trim();
  if (!s) return null;

  s = s.replace(/[\s　]*feat\.[\s\S]*$/i, '').trim();
  s = s.replace(/[\s　]*[(（]\s*日本初演曲\s*[)）]\s*$/, '').trim();
  s = s.replace(/([)）])一\s*$/, '$1').trim();

  let title = s;
  let composer = '';
  const compMatch = s.match(/[(（]\s*(?:作曲|編曲)[\s\S]*$/);
  if (compMatch) {
    title = s.slice(0, compMatch.index).trim();
    composer = compMatch[0].trim();
    composer = composer.replace(/^[(（]\s*/, '').replace(/\s*[)）]$/, '').trim();
    const openCnt = (composer.match(/[(（]/g) || []).length;
    const closeCnt = (composer.match(/[)）]/g) || []).length;
    if (closeCnt < openCnt) {
      composer = composer + '）'.repeat(openCnt - closeCnt);
    }
    composer = composer.replace(/[\s　]+/g, ' ').trim();
  }

  title = title.replace(/[\s　]*[／/]\s*$/, '').replace(/[\s　]+/g, ' ').trim();
  if (!title) return null;

  return { title, composer };
}

function parseConcertHistoryHtml_(html) {
  let body = String(html || '');
  const mainMatch = body.match(/<div[^>]*class="[^"]*entry-content[^"]*"[^>]*>([\s\S]*?)(?:<div[^>]*class="[^"]*pager-links|<footer|<\/article>|$)/i);
  if (mainMatch) body = mainMatch[1];

  body = body.replace(/<div[^>]*class="[^"]*su-posts[\s\S]*$/i, '');
  body = body.replace(/<div[^>]*class="[^"]*is-style-info-box[\s\S]*?<\/div>/gi, '');
  body = body.replace(/<figure[\s\S]*?<\/figure>/gi, '');
  body = body.replace(/<iframe[\s\S]*?<\/iframe>/gi, '');
  body = body.replace(/<!--[\s\S]*?-->/g, '');

  const h3Regex = /<h3[^>]*>([\s\S]*?)<\/h3>/gi;
  const headings = [];
  let m;
  while ((m = h3Regex.exec(body)) !== null) {
    headings.push({
      text: decodeHtmlEntities_(m[1].replace(/<[^>]+>/g, '')).replace(/[\s　]+/g, ' ').trim(),
      start: m.index,
      end: h3Regex.lastIndex
    });
  }

  const records = [];

  for (let i = 0; i < headings.length; i++) {
    const h = headings[i];
    const noMatch = toHalfWidthDigits_(h.text).match(/第\s*(\d+)\s*回\s*定期演奏会/);
    if (!noMatch) continue; // 定期演奏会以外（上期収録会など）は対象外

    const concertNo = parseInt(noMatch[1], 10);
    const concertName = `第${concertNo}回定期演奏会`;
    const blockEnd = i + 1 < headings.length ? headings[i + 1].start : body.length;
    const blockHtml = body.slice(h.end, blockEnd);

    const textWithLines = decodeHtmlEntities_(
      blockHtml
        .replace(/<br\s*\/?>/gi, '\n')
        .replace(/<\/(?:p|div|li|h[1-6])>/gi, '\n')
        .replace(/<[^>]+>/g, '')
    );
    const rawLines = textWithLines.split('\n').map(l => l.replace(/\r/g, '').trim()).filter(Boolean);

    let yearMonth = '';
    for (let li = 0; li < rawLines.length; li++) {
      const dm = toHalfWidthDigits_(rawLines[li]).match(/([12]\d{3})\s*年\s*(\d{1,2})\s*月/);
      if (dm) {
        yearMonth = `${dm[1]}/${String(parseInt(dm[2], 10)).padStart(2, '0')}`;
        break;
      }
    }

    let currentSection = '';
    const sectionLines = [];

    for (let li = 0; li < rawLines.length; li++) {
      const line = rawLines[li];
      const normLine = toHalfWidthDigits_(line).normalize('NFKC').trim();

      const secMatch = normLine.match(/^第\s*([一二三1-3])\s*部(?:\s|$)/);
      if (secMatch) {
        const numMap = { '一': '1', '二': '2', '三': '3', '1': '1', '2': '2', '3': '3' };
        currentSection = `第${numMap[secMatch[1]]}部`;
        continue;
      }
      if (/^(?:bonus|アンコール|encore)\b/i.test(normLine)) {
        currentSection = 'SKIP';
        continue;
      }
      if (currentSection !== '第1部' && currentSection !== '第2部' && currentSection !== '第3部') {
        continue;
      }

      if (/^[・･•]/.test(line)) {
        sectionLines.push({ section: currentSection, line });
      } else if (sectionLines.length > 0 && sectionLines[sectionLines.length - 1].section === currentSection) {
        const prev = sectionLines[sectionLines.length - 1].line;
        const openCnt = (prev.match(/[(（]/g) || []).length;
        const closeCnt = (prev.match(/[)）]/g) || []).length;
        if (openCnt > closeCnt || /^[(（]/.test(line) || /(?:作曲|編曲)/.test(line)) {
          sectionLines[sectionLines.length - 1].line = prev + ' ' + line;
        }
      }
    }

    sectionLines.forEach(item => {
      const parsed = parseHistorySongLine_(item.line);
      if (!parsed) return;
      records.push({
        concertNo,
        concertName,
        yearMonth,
        section: item.section,
        title: parsed.title,
        composer: parsed.composer
      });
    });
  }

  return records;
}

function importHistoryFromWebsite() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hiSheet = ss.getSheetByName(SHEETS.HISTORY);
  const songsSheet = ss.getSheetByName(SHEETS.SONGS);

  if (!hiSheet) {
    ui.alert('エラー', '「History」シートが見つかりません。先に初期セットアップを実行してください。', ui.ButtonSet.OK);
    return;
  }

  const rawSettings = getSettingsRaw_();
  const startUrl = rawSettings.history_source_url || DEFAULT_CONCERT_HISTORY_URL;

  const confirm = ui.alert(
    '公式サイトからHistoryを取り込み',
    `轟音楽団の公式サイトから定期演奏会（第1部〜第3部）の演奏曲を取得し、未登録の曲だけを History シートへ追記します。\n\n対象URL:\n${startUrl}\n\nよろしいですか？`,
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const visited = new Set();
  const allRecords = [];
  let url = startUrl;
  let pageCount = 0;

  try {
    while (url && !visited.has(url) && pageCount < 10) {
      visited.add(url);
      pageCount++;
      const html = fetchHtml_(url);
      const recs = parseConcertHistoryHtml_(html);
      recs.forEach(r => allRecords.push(r));
      url = extractNextHistoryPageUrl_(html);
    }
  } catch (e) {
    ui.alert('エラー', '公式サイトの取得に失敗しました。\n' + (e.message || String(e)), ui.ButtonSet.OK);
    return;
  }

  if (allRecords.length === 0) {
    ui.alert('お知らせ', '公式サイトから取り込める演奏会データが見つかりませんでした。', ui.ButtonSet.OK);
    return;
  }

  // Songs マスターから邦題・英題バリアント → songId マップを構築
  const songIdByNorm = {};
  if (songsSheet && songsSheet.getLastRow() > 1) {
    const sRows = songsSheet.getDataRange().getDisplayValues().slice(1);
    sRows.forEach(r => {
      const sid = String(r[0] || '').trim();
      if (!sid) return;
      extractTitleVariants_(r[1] || '').forEach(nt => {
        if (!songIdByNorm[nt]) songIdByNorm[nt] = sid;
      });
      const storedNorm = String(r[2] || '').trim();
      if (storedNorm && !songIdByNorm[storedNorm]) songIdByNorm[storedNorm] = sid;
    });
  }

  // 既存の History から重複判定セットを構築（演奏会No × 曲名バリアント）
  const existingKeys = new Set();
  if (hiSheet.getLastRow() > 1) {
    const hiRows = hiSheet.getDataRange().getDisplayValues().slice(1);
    hiRows.forEach(r => {
      const no = Number(r[0]);
      if (isNaN(no) || no <= 0) return;
      extractTitleVariants_(r[5] || '').forEach(nt => {
        existingKeys.add(`${no}\t${nt}`);
      });
    });
  }

  const toAdd = [];
  let skippedDup = 0;
  let linkedSongIdCount = 0;
  const addedConcertNos = new Set();

  allRecords.forEach(rec => {
    const variants = extractTitleVariants_(rec.title);
    const isDup = variants.some(nt => existingKeys.has(`${rec.concertNo}\t${nt}`));
    if (isDup) {
      skippedDup++;
      return;
    }

    let songId = '';
    for (let i = 0; i < variants.length; i++) {
      if (songIdByNorm[variants[i]]) {
        songId = songIdByNorm[variants[i]];
        break;
      }
    }
    if (songId) linkedSongIdCount++;

    variants.forEach(nt => existingKeys.add(`${rec.concertNo}\t${nt}`));
    addedConcertNos.add(rec.concertNo);

    toAdd.push([
      rec.concertNo,
      rec.concertName,
      rec.yearMonth,
      rec.section,
      songId,
      rec.title,
      rec.composer
    ]);
  });

  if (toAdd.length > 0) {
    const startRow = hiSheet.getLastRow() + 1;
    hiSheet.getRange(startRow, 1, toAdd.length, HISTORY_HEADERS.length).setValues(toAdd);
    hiSheet.getRange(startRow, 3, toAdd.length, 1).setNumberFormat('@');
    clearAllCaches_();
  }

  const concertList = Array.from(addedConcertNos).sort((a, b) => b - a);
  const msgLines = [
    `公式サイト（全${pageCount}ページ）から ${allRecords.length} 曲を読み取りました。`,
    `・History へ新規追記：${toAdd.length} 曲` + (concertList.length > 0 ? `（第${concertList[concertList.length - 1]}回〜第${concertList[0]}回）` : ''),
    `・うち Songs マスターと楽曲ID紐付け：${linkedSongIdCount} 曲`,
    `・すでに登録済みのためスキップ：${skippedDup} 曲`
  ];
  if (toAdd.length > 0) {
    msgLines.push('', '※閲覧ページ・投稿フォームの直近演奏判定へ即時反映しました。Submissions の「過去6回該当」列も更新したい場合は「⚠️ 過去6回該当フラグを再計算」を実行してください。');
  }

  ui.alert('取り込み完了', msgLines.join('\n'), ui.ButtonSet.OK);
}

// ==========================================
// 運用フロー・進捗ガイド（右サイドバー）
// ==========================================
const GUIDE_STATE_PROP_KEY = 'OPERATION_GUIDE_STATE_V1';

function showOperationGuide() {
  const html = HtmlService.createHtmlOutputFromFile('GuideSidebar')
    .setTitle('📖 運用フロー・進捗ガイド');
  SpreadsheetApp.getUi().showSidebar(html);
}

function getGuideState() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSettings = getSettingsRaw_();
  const settings = getPublicSettings_();
  const raw = PropertiesService.getDocumentProperties().getProperty(GUIDE_STATE_PROP_KEY);
  let state = { checks: {}, memo: '', updatedAt: '' };
  if (raw) {
    try {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') state = parsed;
    } catch (e) {}
  }
  const baseUrl = (settings.publicSiteUrl || 'https://senkyoku-system.web.app').replace(/\/$/, '');
  const committeePass = String(rawSettings.committee_passcode || '').trim();
  const committeeUrl = committeePass ? `${baseUrl}/committee.html?key=${encodeURIComponent(committeePass)}` : '';
  return {
    roundId: settings.roundId,
    roundName: settings.roundName,
    legacySheetName: SHEETS.LEGACY,
    hasLegacySheet: !!ss.getSheetByName(SHEETS.LEGACY),
    hasProgramSheet: !!ss.getSheetByName(SHEETS.PROGRAM),
    manualDocUrl: rawSettings.manual_doc_url || DEFAULT_MANUAL_DOC_URL,
    programPublicUrl: `${baseUrl}/program.html`,
    committeeUrl,
    state
  };
}

function saveGuideState(payload) {
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'MM/dd HH:mm');
  const safeState = {
    checks: (payload && payload.checks && typeof payload.checks === 'object') ? payload.checks : {},
    memo: (payload && typeof payload.memo === 'string') ? payload.memo : '',
    updatedAt: nowStr
  };
  PropertiesService.getDocumentProperties().setProperty(GUIDE_STATE_PROP_KEY, JSON.stringify(safeState));
  return { ok: true, updatedAt: nowStr };
}

function resetGuideState() {
  PropertiesService.getDocumentProperties().deleteProperty(GUIDE_STATE_PROP_KEY);
  return { ok: true };
}

function activateGuideSheet(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(String(sheetName || ''));
  if (sh) ss.setActiveSheet(sh);
}

// ==========================================
// プログラム作成シート（Program）作成・複数案追加・Submissions反映
// ==========================================
const PROGRAM_FIRST_ROW = 11;
const PROGRAM_LAST_ROW = 40;
const PROGRAM_PARTS = ['第1部', '第2部', '第3部', 'アンコール', '予備・検討中'];
const PROGRAM_ADOPT_PARTS = ['第1部', '第2部', '第3部', 'アンコール'];
const PROGRAM_VERSION_PROP_KEY = 'PROGRAM_PLANS_VERSION_V1';

function getProgramVersionInfo_() {
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(PROGRAM_VERSION_PROP_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && parsed.version) return parsed;
    }
  } catch (e) {}
  return { version: '0', savedBy: '', savedAt: '' };
}

function bumpProgramVersion_(savedBy) {
  const info = {
    version: String(Date.now()),
    savedBy: String(savedBy || '').trim() || '選曲委員',
    savedAt: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'MM/dd HH:mm')
  };
  try {
    PropertiesService.getDocumentProperties().setProperty(PROGRAM_VERSION_PROP_KEY, JSON.stringify(info));
  } catch (e) {}
  return info;
}

function buildProgramSheet_(ss, sheetName, planLabel) {
  const sh = ss.insertSheet(sheetName);
  const totalRows = PROGRAM_LAST_ROW - PROGRAM_FIRST_ROW + 1;

  // 1行目: タイトルバー
  sh.getRange('A1:C1').merge().setValue('🎼 プログラム編成シミュレーション')
    .setFontWeight('bold').setFontSize(12).setBackground('#1e3a8a').setFontColor('#ffffff');
  sh.getRange('D1:F1').merge().setFormula('=Settings!B3')
    .setFontWeight('bold').setFontSize(11).setBackground('#1e3a8a').setFontColor('#ffffff');
  sh.getRange('G1:H1').merge().setFormula('="回次: "&Settings!B2')
    .setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#dbeafe');
  sh.getRange('I1').setValue('案名:').setHorizontalAlignment('right')
    .setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#dbeafe');
  sh.getRange('J1:K1').merge().setValue(planLabel || '案A')
    .setFontWeight('bold').setBackground('#fef08a').setFontColor('#111827');
  sh.getRange('L1:O1').merge().setValue('※黄色セルを入力してください')
    .setFontSize(9).setBackground('#1e3a8a').setFontColor('#dbeafe');
  sh.setRowHeight(1, 30);

  // 2行目: 操作ガイド
  sh.getRange('A2:O2').merge()
    .setValue('「配置」と「候補曲（プルダウン）」を選ぶと曲情報・時間・費用が自動集計されます。タブ複製（またはメニュー）で案B・案Cを比較でき、決定後は「⚙️ システム管理」→「✅ 現在のProgram案をSubmissionsへ反映」でHandoffまで連動します。')
    .setFontSize(9).setFontColor('#374151').setBackground('#eff6ff').setWrap(true);
  sh.setRowHeight(2, 32);

  // 3〜8行目: リアルタイム集計ダッシュボード
  sh.getRange('A3:H3').setValues([[
    '区分', '曲数', '合計演奏時間', '目標時間(目安)', '時間差(過不足)', '概算費用合計', '平均グレード', '直近/重複注意'
  ]]).setFontWeight('bold').setBackground('#dbeafe').setHorizontalAlignment('center');

  const dashRows = [
    ['第1部', '=COUNTIFS($A$11:$A$40,A4,$C$11:$C$40,"<>")', '=SUMIFS($G$11:$G$40,$A$11:$A$40,A4)', '00:25:00', '=IF(D4="","",IF(C4>=D4,"+","-")&TEXT(ABS(C4-D4),"[h]:mm:ss"))', '=SUMIFS($J$11:$J$40,$A$11:$A$40,A4)', '=IFERROR(AVERAGEIFS($H$11:$H$40,$A$11:$A$40,A4),"")', '=IF(COUNTIFS($A$11:$A$40,A4,$M$11:$M$40,"<>")>0,"⚠️ "&COUNTIFS($A$11:$A$40,A4,$M$11:$M$40,"<>")&"件","OK")'],
    ['第2部', '=COUNTIFS($A$11:$A$40,A5,$C$11:$C$40,"<>")', '=SUMIFS($G$11:$G$40,$A$11:$A$40,A5)', '00:35:00', '=IF(D5="","",IF(C5>=D5,"+","-")&TEXT(ABS(C5-D5),"[h]:mm:ss"))', '=SUMIFS($J$11:$J$40,$A$11:$A$40,A5)', '=IFERROR(AVERAGEIFS($H$11:$H$40,$A$11:$A$40,A5),"")', '=IF(COUNTIFS($A$11:$A$40,A5,$M$11:$M$40,"<>")>0,"⚠️ "&COUNTIFS($A$11:$A$40,A5,$M$11:$M$40,"<>")&"件","OK")'],
    ['第3部', '=COUNTIFS($A$11:$A$40,A6,$C$11:$C$40,"<>")', '=SUMIFS($G$11:$G$40,$A$11:$A$40,A6)', '', '=IF(D6="","",IF(C6>=D6,"+","-")&TEXT(ABS(C6-D6),"[h]:mm:ss"))', '=SUMIFS($J$11:$J$40,$A$11:$A$40,A6)', '=IFERROR(AVERAGEIFS($H$11:$H$40,$A$11:$A$40,A6),"")', '=IF(COUNTIFS($A$11:$A$40,A6,$M$11:$M$40,"<>")>0,"⚠️ "&COUNTIFS($A$11:$A$40,A6,$M$11:$M$40,"<>")&"件","OK")'],
    ['アンコール', '=COUNTIFS($A$11:$A$40,A7,$C$11:$C$40,"<>")', '=SUMIFS($G$11:$G$40,$A$11:$A$40,A7)', '00:05:00', '=IF(D7="","",IF(C7>=D7,"+","-")&TEXT(ABS(C7-D7),"[h]:mm:ss"))', '=SUMIFS($J$11:$J$40,$A$11:$A$40,A7)', '=IFERROR(AVERAGEIFS($H$11:$H$40,$A$11:$A$40,A7),"")', '=IF(COUNTIFS($A$11:$A$40,A7,$M$11:$M$40,"<>")>0,"⚠️ "&COUNTIFS($A$11:$A$40,A7,$M$11:$M$40,"<>")&"件","OK")'],
    ['合計（本編＋EC）', '=SUM(B4:B7)', '=SUM(C4:C7)', '=IF(COUNTIFS(B4:B7,">0",D4:D7,">0")=0,"",SUMIFS(D4:D7,B4:B7,">0"))', '=IF(D8="","",IF(C8>=D8,"+","-")&TEXT(ABS(C8-D8),"[h]:mm:ss"))', '=SUM(F4:F7)', '=IFERROR(AVERAGEIFS($H$11:$H$40,$A$11:$A$40,"<>予備・検討中",$A$11:$A$40,"<>"),"")', '=IF(COUNTIFS($A$11:$A$40,"<>予備・検討中",$A$11:$A$40,"<>",$M$11:$M$40,"<>")>0,"⚠️ "&COUNTIFS($A$11:$A$40,"<>予備・検討中",$A$11:$A$40,"<>",$M$11:$M$40,"<>")&"件","OK")']
  ];
  sh.getRange('A4:H8').setValues(dashRows);
  sh.getRange('D4:D7').setBackground('#fef9c3');
  sh.getRange('A8:H8').setFontWeight('bold').setBackground('#e0f2fe');
  sh.getRange('B4:B8').setNumberFormat('#,##0"曲"');
  sh.getRange('C4:D8').setNumberFormat('[h]:mm:ss');
  sh.getRange('F4:F8').setNumberFormat('¥#,##0');
  sh.getRange('G4:G8').setNumberFormat('0.0');
  sh.getRange('A3:H8').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // 右側: 予算チェック＆案メモ（J3:O8）
  sh.getRange('J3:L3').setValues([['予算上限目安(円)', '予算残額', '判定']])
    .setFontWeight('bold').setBackground('#dcfce7').setHorizontalAlignment('center');
  sh.getRange('J4:L4').setValues([['', '=IF(J4="","",J4-F8)', '=IF(J4="","",IF(J4>=F8,"✅ 予算内","⚠️ 予算超過"))']]);
  sh.getRange('J4').setBackground('#fef9c3').setNumberFormat('¥#,##0');
  sh.getRange('K4').setNumberFormat('¥#,##0');
  sh.getRange('L4').setHorizontalAlignment('center').setFontWeight('bold');
  sh.getRange('J3:L4').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  sh.getRange('M3:O3').merge().setValue('この案のコンセプト・メモ（手入力）')
    .setFontWeight('bold').setBackground('#f3f4f6');
  sh.getRange('M4:O8').merge().setBackground('#fef9c3').setVerticalAlignment('top').setWrap(true);
  sh.getRange('M3:O8').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  sh.getRange('J6:L6').merge().setValue('予備・検討中の曲数').setFontWeight('bold').setBackground('#f3f4f6');
  sh.getRange('J7:L7').merge().setFormula('=COUNTIFS($A$11:$A$40,"予備・検討中",$C$11:$C$40,"<>")').setNumberFormat('#,##0"曲"').setHorizontalAlignment('center');
  sh.getRange('J6:L7').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // 10行目: メイン編成表ヘッダー
  const mainHeaders = [
    '配置', '部内順', '候補曲（プルダウン選択）', '作編曲者', 'ジャンル',
    '出版社', '演奏時間', 'グレード', '区分', '概算費用',
    '投票数', '投票率', '過去6回/重複', '参考音源', '編成メモ（手入力）',
    '候補リスト(自動)', '投稿ID(自動)'
  ];
  sh.getRange(10, 1, 1, mainHeaders.length).setValues([mainHeaders]).setFontWeight('bold');
  sh.getRange(10, 1, 1, 1).setBackground('#fef08a');
  sh.getRange(10, 2, 1, 1).setBackground('#cfe2f3');
  sh.getRange(10, 3, 1, 1).setBackground('#fef08a');
  sh.getRange(10, 4, 1, 11).setBackground('#cfe2f3');
  sh.getRange(10, 15, 1, 1).setBackground('#fef08a');

  // 非表示P列: 現在のround_idの有効曲プルダウン元（投票数降順）
  sh.getRange('P1').setValue('候補リスト(自動)');
  sh.getRange('P2').setFormula(
    '=IFERROR(ARRAYFORMULA(INDEX(SORT(FILTER({"["&Submissions!$A$2:$A&"] "&Submissions!$N$2:$N,IF(ISNUMBER(Submissions!$AB$2:$AB),Submissions!$AB$2:$AB,-1)},(Submissions!$B$2:$B=Settings!$B$2)*(Submissions!$D$2:$D="有効")),2,FALSE),0,1)),"")'
  );

  // 11〜40行目: 曲順テーブル数式を一括セット
  const bodyFormulas = [];
  for (let r = PROGRAM_FIRST_ROW; r <= PROGRAM_LAST_ROW; r++) {
    bodyFormulas.push([
      '', // A: 配置（手入力プルダウン）
      `=IF(OR(A${r}="",C${r}=""),"",COUNTIFS($A$11:A${r},A${r},$C$11:C${r},"<>"))`, // B: 部内順
      '', // C: 候補曲（手入力プルダウン）
      `=IF($Q${r}="","",IFERROR(INDEX(Submissions!$O$2:$O,MATCH($Q${r},Submissions!$A$2:$A,0)),""))`, // D: 作編曲者
      `=IF($Q${r}="","",IFERROR(INDEX(Submissions!$P$2:$P,MATCH($Q${r},Submissions!$A$2:$A,0)),""))`, // E: ジャンル
      `=IF($Q${r}="","",IFERROR(INDEX(Submissions!$R$2:$R,MATCH($Q${r},Submissions!$A$2:$A,0)),""))`, // F: 出版社
      `=IF($Q${r}="","",IFERROR(INDEX(Submissions!$V$2:$V,MATCH($Q${r},Submissions!$A$2:$A,0)),""))`, // G: 演奏時間
      `=IF($Q${r}="","",IFERROR(VALUE(INDEX(Submissions!$U$2:$U,MATCH($Q${r},Submissions!$A$2:$A,0))),INDEX(Submissions!$U$2:$U,MATCH($Q${r},Submissions!$A$2:$A,0))))`, // H: グレード
      `=IF($Q${r}="","",IFERROR(INDEX(Submissions!$S$2:$S,MATCH($Q${r},Submissions!$A$2:$A,0)),""))`, // I: 区分
      `=IF($Q${r}="","",IFERROR(INDEX(Submissions!$T$2:$T,MATCH($Q${r},Submissions!$A$2:$A,0)),0))`, // J: 概算費用
      `=IF($Q${r}="","",IFERROR(INDEX(Submissions!$AB$2:$AB,MATCH($Q${r},Submissions!$A$2:$A,0)),""))`, // K: 投票数
      `=IF($Q${r}="","",IFERROR(INDEX(Submissions!$AC$2:$AC,MATCH($Q${r},Submissions!$A$2:$A,0)),""))`, // L: 投票率
      `=IF($Q${r}="","",IF(COUNTIF($Q$11:$Q$40,$Q${r})>1,"⚠️重複 ","")&IFERROR(INDEX(Submissions!$AA$2:$AA,MATCH($Q${r},Submissions!$A$2:$A,0)),""))`, // M: 過去6回/重複
      `=IF($Q${r}="","",IFERROR(IF(INDEX(Submissions!$X$2:$X,MATCH($Q${r},Submissions!$A$2:$A,0))="","",HYPERLINK(INDEX(Submissions!$X$2:$X,MATCH($Q${r},Submissions!$A$2:$A,0)),"▶ 音源")),""))`, // N: 参考音源
      '', // O: 編成メモ（手入力）
      '', // P: 非表示候補リスト領域
      `=IF(C${r}="","",IFERROR(REGEXEXTRACT(C${r},"^\\[(SUB-[A-Z0-9]+)\\]"),""))` // Q: 抽出投稿ID
    ]);
  }
  sh.getRange(PROGRAM_FIRST_ROW, 1, totalRows, 15).setValues(bodyFormulas.map(row => row.slice(0, 15)));
  sh.getRange(PROGRAM_FIRST_ROW, 17, totalRows, 1).setValues(bodyFormulas.map(row => [row[16]]));

  // 入力欄の背景とデータ入力規則（プルダウン）
  sh.getRange(PROGRAM_FIRST_ROW, 1, totalRows, 1).setBackground('#fefce8');
  sh.getRange(PROGRAM_FIRST_ROW, 3, totalRows, 1).setBackground('#fefce8');
  sh.getRange(PROGRAM_FIRST_ROW, 15, totalRows, 1).setBackground('#fefce8');

  const partRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(PROGRAM_PARTS, true)
    .setAllowInvalid(false)
    .build();
  sh.getRange(PROGRAM_FIRST_ROW, 1, totalRows, 1).setDataValidation(partRule);

  const songRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(sh.getRange('P2:P'), true)
    .setAllowInvalid(true)
    .build();
  sh.getRange(PROGRAM_FIRST_ROW, 3, totalRows, 1).setDataValidation(songRule);

  // 表示形式・枠線・列幅
  sh.getRange(PROGRAM_FIRST_ROW, 2, totalRows, 1).setHorizontalAlignment('center');
  sh.getRange(PROGRAM_FIRST_ROW, 7, totalRows, 1).setNumberFormat('[h]:mm:ss');
  sh.getRange(PROGRAM_FIRST_ROW, 8, totalRows, 1).setHorizontalAlignment('center');
  sh.getRange(PROGRAM_FIRST_ROW, 10, totalRows, 1).setNumberFormat('¥#,##0');
  sh.getRange(PROGRAM_FIRST_ROW, 11, totalRows, 1).setNumberFormat('#,##0');
  sh.getRange(PROGRAM_FIRST_ROW, 12, totalRows, 1).setNumberFormat('0.0%');
  sh.getRange(PROGRAM_FIRST_ROW, 14, totalRows, 1).setHorizontalAlignment('center');
  sh.getRange(10, 1, totalRows + 1, 15).setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  const widths = [105, 55, 290, 170, 130, 120, 85, 70, 95, 95, 65, 65, 135, 70, 210];
  widths.forEach((w, idx) => sh.setColumnWidth(idx + 1, w));
  sh.setFrozenRows(10);
  sh.hideColumns(16, 2); // P, Q列は補助列のため非表示

  return sh;
}

function setupProgramSheet() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SHEETS.SUBMISSIONS) || !ss.getSheetByName(SHEETS.SETTINGS)) {
    ui.alert('エラー', '先に「🛠️ 初期セットアップ（新シート作成）」を実行してください。', ui.ButtonSet.OK);
    return;
  }

  const existing = ss.getSheetByName(SHEETS.PROGRAM);
  if (!existing) {
    const sh = buildProgramSheet_(ss, SHEETS.PROGRAM, '案A');
    ss.setActiveSheet(sh);
    ui.alert('作成完了', 'プログラム作成シート「Program」を作成しました！\n\n・A列で配置、C列プルダウンで候補曲を選ぶと、演奏時間・費用・投票数・過去6回注意が自動集計されます。\n・複数案を比較したい場合は、このメニューを再度実行するか、タブを右クリックして「コピーを作成」してください。', ui.ButtonSet.OK);
    return;
  }

  // すでに Program がある場合は比較用の新案タブを追加
  const labels = ['B', 'C', 'D', 'E', 'F', 'G', 'H'];
  let nextName = '';
  let nextLabel = '';
  for (let i = 0; i < labels.length; i++) {
    const cand = `${SHEETS.PROGRAM}_案${labels[i]}`;
    if (!ss.getSheetByName(cand)) {
      nextName = cand;
      nextLabel = `案${labels[i]}`;
      break;
    }
  }
  if (!nextName) {
    nextLabel = '案' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'MMdd_HHmm');
    nextName = `${SHEETS.PROGRAM}_${nextLabel}`;
  }

  const confirm = ui.alert(
    '新しいプログラム案シートを追加',
    `すでに「${SHEETS.PROGRAM}」シートがあります。\n比較用に新しい案シート「${nextName}」を追加しますか？`,
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const sh = buildProgramSheet_(ss, nextName, nextLabel);
  ss.setActiveSheet(sh);
  ui.alert('追加完了', `比較用のプログラム案シート「${nextName}」を追加しました！`, ui.ButtonSet.OK);
}

function applyProgramToSubmissions() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getActiveSheet();
  const subSheet = ss.getSheetByName(SHEETS.SUBMISSIONS);

  if (!subSheet || subSheet.getLastRow() <= 1) {
    ui.alert('エラー', '「Submissions」シートにデータがありません。', ui.ButtonSet.OK);
    return;
  }

  // アクティブシートが Program 形式か検証
  const hA = String(sh.getRange('A10').getDisplayValue() || '').trim();
  const hC = String(sh.getRange('C10').getDisplayValue() || '').trim();
  if (hA !== '配置' || !hC.includes('候補曲')) {
    ui.alert('お知らせ', `先に反映したいプログラム案のシート（例：「${SHEETS.PROGRAM}」や「${SHEETS.PROGRAM}_案B」）を開いた状態で実行してください。`, ui.ButtonSet.OK);
    return;
  }

  const settings = getPublicSettings_();
  const planName = String(sh.getRange('J1').getDisplayValue() || '').trim() || sh.getName();
  const lastRow = Math.max(sh.getLastRow(), PROGRAM_LAST_ROW);
  const rowCount = lastRow - PROGRAM_FIRST_ROW + 1;
  if (rowCount <= 0) {
    ui.alert('お知らせ', 'プログラム表に曲が入力されていません。', ui.ButtonSet.OK);
    return;
  }

  const progRows = sh.getRange(PROGRAM_FIRST_ROW, 1, rowCount, 3).getDisplayValues();
  const planBySubId = {};
  const planList = [];
  const dupIds = [];

  progRows.forEach(r => {
    const part = String(r[0] || '').trim();
    const songCell = String(r[2] || '').trim();
    if (!PROGRAM_ADOPT_PARTS.includes(part) || !songCell) return;
    const m = songCell.match(/^\[(SUB-[A-Z0-9]+)\]\s*(.*)$/);
    if (!m) return;
    const subId = m[1];
    const title = m[2] || songCell;
    if (planBySubId[subId]) {
      dupIds.push(title);
      return;
    }
    planBySubId[subId] = part;
    planList.push({ subId, part, title });
  });

  if (planList.length === 0) {
    ui.alert('お知らせ', `シート「${sh.getName()}」に採用配置（第1部 / 第2部 / 第3部 / アンコール）の曲が1曲も選ばれていません。`, ui.ButtonSet.OK);
    return;
  }
  if (dupIds.length > 0) {
    ui.alert('エラー', `同じ曲が複数回選ばれています。重複を解消してから実行してください：\n・${dupIds.join('\n・')}`, ui.ButtonSet.OK);
    return;
  }

  const subRows = subSheet.getDataRange().getDisplayValues().slice(1);
  const matchedToSet = [];
  const toClearOldAdopted = [];
  const foundSubIds = new Set();

  for (let i = 0; i < subRows.length; i++) {
    const r = subRows[i];
    if (String(r[1] || '').trim() !== settings.roundId) continue;
    if (String(r[3] || '').trim() !== '有効') continue;

    const subId = String(r[0] || '').trim();
    const title = String(r[13] || '').trim();
    const curDecision = String(r[31] || '').trim();

    if (planBySubId[subId]) {
      foundSubIds.add(subId);
      matchedToSet.push({ rowNum: i + 2, subId, part: planBySubId[subId], title });
    } else if (curDecision && curDecision !== '不採用' && curDecision !== '次点持越') {
      toClearOldAdopted.push({ rowNum: i + 2, subId, oldDecision: curDecision, title });
    }
  }

  const missingInRound = planList.filter(p => !foundSubIds.has(p.subId));
  if (matchedToSet.length === 0) {
    ui.alert('エラー', `現在の募集回次（${settings.roundId}）の有効な投稿に一致する曲が見つかりませんでした。`, ui.ButtonSet.OK);
    return;
  }

  const previewLines = [
    `シート「${sh.getName()}」（${planName}）の決定曲 ${matchedToSet.length} 曲を、Submissions（${settings.roundId}）の「採否・配置（AF列）」へ反映します。`,
    ''
  ];
  matchedToSet.forEach(m => previewLines.push(`・[${m.part}] ${m.title}`));

  if (toClearOldAdopted.length > 0) {
    previewLines.push(
      '',
      `※今回の案に含まれない既採用曲（${toClearOldAdopted.length}曲）の AF列は空欄に戻して差し替えます（不採用・次点持越はそのまま保持）：`
    );
    toClearOldAdopted.slice(0, 5).forEach(c => previewLines.push(`  - ${c.title}（旧: ${c.oldDecision}）`));
    if (toClearOldAdopted.length > 5) previewLines.push('  ほか');
  }
  if (missingInRound.length > 0) {
    previewLines.push('', `⚠️ 現在回次（${settings.roundId}）の有効投稿に見つからない曲（${missingInRound.length}曲）はスキップします。`);
  }
  previewLines.push('', '反映してよろしいですか？（Handoff タブにも自動反映されます）');

  const confirm = ui.alert('プログラム決定の反映確認', previewLines.join('\n'), ui.ButtonSet.YES_NO);
  if (confirm !== ui.Button.YES) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    matchedToSet.forEach(m => {
      subSheet.getRange(m.rowNum, 32).setValue(m.part);
    });
    toClearOldAdopted.forEach(c => {
      subSheet.getRange(c.rowNum, 32).setValue('');
    });
    SpreadsheetApp.flush();
    clearAllCaches_();
  } finally {
    lock.releaseLock();
  }

  const doneMsg = [
    `「${sh.getName()}」の ${matchedToSet.length} 曲を Submissions の「採否・配置（AF列）」へ反映しました！`,
    toClearOldAdopted.length > 0 ? `（既採用の差し替えクリア：${toClearOldAdopted.length}曲）` : '',
    '',
    'Handoff タブを開くと、決定曲が楽譜係向けに自動抽出されています。'
  ].filter(Boolean).join('\n');
  ui.alert('反映完了', doneMsg, ui.ButtonSet.OK);
}

// ==========================================
// プログラム決選投票フォーム自動作成 ＆ 集計
// ==========================================
function collectProgramPlans_(ss) {
  const subSheet = ss.getSheetByName(SHEETS.SUBMISSIONS);
  const youtubeBySubId = {};
  if (subSheet && subSheet.getLastRow() > 1) {
    const subRows = subSheet.getDataRange().getDisplayValues().slice(1);
    subRows.forEach(r => {
      const sid = String(r[0] || '').trim();
      if (sid) youtubeBySubId[sid] = String(r[23] || '').trim();
    });
  }

  const plans = [];
  const sheets = ss.getSheets();
  sheets.forEach(sh => {
    if (sh.getLastRow() < PROGRAM_FIRST_ROW || sh.getLastColumn() < 3) return;
    const hA = String(sh.getRange('A10').getDisplayValue() || '').trim();
    const hC = String(sh.getRange('C10').getDisplayValue() || '').trim();
    if (hA !== '配置' || !hC.includes('候補曲')) return;

    const sheetName = sh.getName();
    const planName = String(sh.getRange('J1').getDisplayValue() || '').trim() || sheetName;
    const conceptMemo = String(sh.getRange('M4').getDisplayValue() || '').trim();
    const totalDuration = String(sh.getRange('C8').getDisplayValue() || '').trim();
    const timeDiff = String(sh.getRange('E8').getDisplayValue() || '').trim();
    const totalCost = String(sh.getRange('F8').getDisplayValue() || '').trim();
    const avgGrade = String(sh.getRange('G8').getDisplayValue() || '').trim();
    const warningSummary = String(sh.getRange('H8').getDisplayValue() || '').trim();
    const budgetStatus = String(sh.getRange('L4').getDisplayValue() || '').trim();

    const lastRow = Math.max(sh.getLastRow(), PROGRAM_LAST_ROW);
    const rowCount = lastRow - PROGRAM_FIRST_ROW + 1;
    const maxCols = Math.min(Math.max(sh.getLastColumn(), 15), 15);
    const rows = sh.getRange(PROGRAM_FIRST_ROW, 1, rowCount, maxCols).getDisplayValues();

    const songs = [];
    rows.forEach(r => {
      const part = String(r[0] || '').trim();
      const songCell = String(r[2] || '').trim();
      if (!PROGRAM_ADOPT_PARTS.includes(part) || !songCell) return;
      const m = songCell.match(/^\[(SUB-[A-Z0-9]+)\]\s*(.*)$/);
      const subId = m ? m[1] : '';
      const title = m ? (m[2] || songCell) : songCell;
      const votesRaw = String(r[10] || '').replace(/[^\d]/g, '');
      songs.push({
        part,
        subId,
        title,
        composer: String(r[3] || '').trim(),
        genre: String(r[4] || '').trim(),
        duration: String(r[6] || '').trim(),
        grade: String(r[7] || '').trim(),
        salesType: String(r[8] || '').trim(),
        votes: votesRaw !== '' ? Number(votesRaw) : null,
        voteRate: String(r[11] || '').trim(),
        warning: String(r[12] || '').trim(),
        youtubeUrl: (subId && youtubeBySubId[subId]) ? youtubeBySubId[subId] : '',
        memo: String(r[14] || '').trim()
      });
    });

    if (songs.length > 0) {
      const usedParts = PROGRAM_ADOPT_PARTS.filter(pt => songs.some(s => s.part === pt));
      const votedSongs = songs.filter(s => s.votes !== null);
      const totalFirstVotes = votedSongs.reduce((acc, s) => acc + s.votes, 0);
      const avgFirstVotes = votedSongs.length > 0 ? (totalFirstVotes / votedSongs.length) : null;
      plans.push({
        sheetName,
        planName,
        conceptMemo,
        totalDuration,
        timeDiff,
        totalCost,
        budgetStatus,
        avgGrade,
        warningSummary,
        usedParts,
        usedPartsLabel: usedParts.length === 1 ? `${usedParts[0]}のみ` : usedParts.join('・'),
        totalFirstVotes,
        avgFirstVotes,
        hasVotes: votedSongs.length > 0,
        songs
      });
    }
  });

  return plans;
}

function getCompareSelectionState_(ss) {
  const checkedMap = {};
  const memoMap = {};
  const cmp = ss.getSheetByName(SHEETS.PROGRAM_COMPARE);
  if (!cmp || cmp.getLastRow() < 5 || cmp.getLastColumn() < 2) {
    return { hasSheet: false, checkedMap, memoMap };
  }
  const vals = cmp.getDataRange().getDisplayValues();
  const sheetNamesRow = vals[2] || []; // 3行目: シート名
  const checkRow = vals[4] || [];      // 5行目: ☑️ 投票にかける
  const memoRowIdx = vals.findIndex(r => String(r[0] || '').trim().startsWith('比較メモ'));
  const memoRow = memoRowIdx >= 0 ? vals[memoRowIdx] : [];

  for (let c = 1; c < sheetNamesRow.length; c++) {
    const sName = String(sheetNamesRow[c] || '').trim();
    if (!sName) continue;
    checkedMap[sName] = String(checkRow[c] || '').trim().toUpperCase() === 'TRUE';
    if (memoRow[c]) memoMap[sName] = String(memoRow[c]);
  }
  return { hasSheet: true, checkedMap, memoMap };
}

function getProgramWebCandidates_(ss, settings, includeCommitteeFields) {
  const recent = getRecentHistoryMap_(settings.excludeRecentN);
  const sub = ss.getSheetByName(SHEETS.SUBMISSIONS);
  const list = [];
  if (!sub || sub.getLastRow() <= 1) return list;

  const rows = sub.getDataRange().getDisplayValues().slice(1);
  rows.forEach(r => {
    if (String(r[1] || '').trim() !== settings.roundId) return;
    if (String(r[3] || '').trim() !== '有効') return;

    const submissionId = String(r[0] || '').trim();
    const songId = String(r[12] || '').trim();
    const title = String(r[13] || '').trim();
    const duration = formatDuration_(r[21] || '');
    const priceNum = Number(String(r[19] || '').replace(/[^\d]/g, '')) || 0;
    const recentLabel = findRecentLabel_(recent, songId, title);

    const item = {
      submissionId,
      songId,
      title,
      composer: String(r[14] || ''),
      category: String(r[15] || ''),
      partGroup: String(r[16] || ''),
      publisher: String(r[17] || ''),
      salesType: String(r[18] || ''),
      estimatedPrice: priceNum,
      grade: String(r[20] || ''),
      duration,
      durationSec: durationToSeconds_(duration),
      formation: String(r[22] || ''),
      youtubeUrl: String(r[23] || ''),
      publisherUrl: String(r[24] || ''),
      remarks: String(r[25] || ''),
      recentConcert: recentLabel,
      submitType: String(r[4] || '新規投稿'),
      carryoverCount: parseInt(r[6], 10) || 0,
      prevVotes: String(r[7] || '')
    };

    if (includeCommitteeFields) {
      const votesRaw = String(r[27] || '').replace(/[^\d]/g, '');
      item.votes = votesRaw !== '' ? Number(votesRaw) : null;
      item.voteRate = String(r[28] || '').trim();
      item.decision = String(r[31] || '').trim();
      item.reviewMemo = String(r[30] || '').trim();
    }
    list.push(item);
  });

  if (includeCommitteeFields) {
    list.sort((a, b) => {
      const vA = a.votes === null ? -1 : a.votes;
      const vB = b.votes === null ? -1 : b.votes;
      if (vA !== vB) return vB - vA;
      const oA = CATEGORY_ORDER[a.category] || 99;
      const oB = CATEGORY_ORDER[b.category] || 99;
      if (oA !== oB) return oA - oB;
      return a.title.localeCompare(b.title, 'ja');
    });
  }
  return list;
}

function collectProgramPlansRaw_(ss) {
  const cmpState = getCompareSelectionState_(ss);
  const plans = [];
  const sheets = ss.getSheets();

  sheets.forEach(sh => {
    if (sh.getLastRow() < 10 || sh.getLastColumn() < 3) return;
    const hA = String(sh.getRange('A10').getDisplayValue() || '').trim();
    const hC = String(sh.getRange('C10').getDisplayValue() || '').trim();
    if (hA !== '配置' || !hC.includes('候補曲')) return;

    const sheetName = sh.getName();
    const planName = String(sh.getRange('J1').getDisplayValue() || '').trim() || sheetName;
    const conceptMemo = String(sh.getRange('M4').getDisplayValue() || '').trim();
    const budgetRaw = String(sh.getRange('J4').getDisplayValue() || '').replace(/[^\d]/g, '');
    const budgetLimit = budgetRaw !== '' ? Number(budgetRaw) : null;

    const targetVals = sh.getRange('D4:D7').getDisplayValues().map(r => formatDuration_(r[0] || ''));
    const targetDurations = {
      '第1部': targetVals[0] || '',
      '第2部': targetVals[1] || '',
      '第3部': targetVals[2] || '',
      'アンコール': targetVals[3] || ''
    };

    const lastRow = Math.max(sh.getLastRow(), PROGRAM_LAST_ROW);
    const rowCount = Math.max(0, lastRow - PROGRAM_FIRST_ROW + 1);
    const maxCols = Math.min(Math.max(sh.getLastColumn(), 15), 15);
    const rows = rowCount > 0 ? sh.getRange(PROGRAM_FIRST_ROW, 1, rowCount, maxCols).getDisplayValues() : [];

    const songs = [];
    rows.forEach(r => {
      const part = String(r[0] || '').trim();
      const songCell = String(r[2] || '').trim();
      if (!PROGRAM_PARTS.includes(part) || !songCell) return;
      const m = songCell.match(/^\[(SUB-[A-Z0-9]+)\]\s*(.*)$/);
      if (!m) return;
      songs.push({
        part,
        subId: m[1],
        title: m[2] || songCell,
        memo: String(r[14] || '').trim()
      });
    });

    plans.push({
      sheetName,
      planName,
      conceptMemo,
      budgetLimit,
      targetDurations,
      selectedForVote: !!cmpState.checkedMap[sheetName],
      compareMemo: cmpState.memoMap[sheetName] || '',
      songs
    });
  });

  return plans;
}

function handleGetProgramData_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSettings = getSettingsRaw_();
  const settings = getPublicSettings_();
  const configuredPass = String(rawSettings.committee_passcode || '').trim();
  const inputPass = String((body && body.passcode) || '').trim();

  let isCommittee = false;
  let authError = '';
  if (inputPass) {
    if (!configuredPass) {
      authError = 'Settings シートに「committee_passcode」（選曲委員専用URLキー）が設定されていないため、委員専用画面を開けません。';
    } else if (inputPass === configuredPass) {
      isCommittee = true;
    } else {
      authError = '選曲委員専用URLキーが一致しません。';
    }
  }

  if (!isCommittee && !authError) {
    const cached = getChunkedCache_('program_public');
    if (cached) return { success: true, data: cached };
  }

  const allPlans = collectProgramPlansRaw_(ss);
  const candidates = getProgramWebCandidates_(ss, settings, isCommittee);
  const candidateMap = {};
  candidates.forEach(c => { candidateMap[c.submissionId] = c; });

  if (isCommittee) {
    const verInfo = getProgramVersionInfo_();
    return {
      success: true,
      data: {
        settings,
        isCommittee: true,
        plans: allPlans,
        candidates,
        plansVersion: verInfo.version,
        lastSavedBy: verInfo.savedBy,
        lastSavedAt: verInfo.savedAt,
        updatedAt: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm')
      }
    };
  }

  // 閲覧専用モード: 選曲係が Settings の show_program_voting_link を TRUE にした時のみ団員へ公開
  let publicPlans = [];
  if (settings.showProgramVotingLink) {
    const nonEmptyPlans = allPlans
      .map(p => ({
        sheetName: p.sheetName,
        planName: p.planName,
        conceptMemo: p.conceptMemo,
        selectedForVote: p.selectedForVote,
        songs: p.songs.filter(s => PROGRAM_ADOPT_PARTS.includes(s.part) && candidateMap[s.subId])
      }))
      .filter(p => p.songs.length > 0);

    const checkedOnly = nonEmptyPlans.filter(p => p.selectedForVote);
    publicPlans = checkedOnly.length > 0 ? checkedOnly : nonEmptyPlans;
  }

  const usedSongIds = new Set();
  publicPlans.forEach(p => p.songs.forEach(s => usedSongIds.add(s.subId)));
  const publicSongsById = {};
  usedSongIds.forEach(id => { if (candidateMap[id]) publicSongsById[id] = candidateMap[id]; });

  const payload = {
    settings,
    isCommittee: false,
    authError,
    plans: publicPlans,
    songsById: publicSongsById,
    updatedAt: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm')
  };

  if (!authError) {
    putChunkedCache_('program_public', payload, 300);
  }
  return { success: true, data: payload };
}

function writePlanDataToSheet_(sh, plan, titleBySubId) {
  sh.getRange('J1').setValue(String(plan.planName || sh.getName()).trim());
  sh.getRange('M4').setValue(String(plan.conceptMemo || ''));
  const budgetVal = (plan.budgetLimit !== null && plan.budgetLimit !== undefined && String(plan.budgetLimit).trim() !== '')
    ? Number(String(plan.budgetLimit).replace(/[^\d]/g, ''))
    : '';
  sh.getRange('J4').setValue(budgetVal === '' || isNaN(budgetVal) ? '' : budgetVal);

  const td = plan.targetDurations || {};
  const targetRows = [
    [formatDuration_(td['第1部'] || '')],
    [formatDuration_(td['第2部'] || '')],
    [formatDuration_(td['第3部'] || '')],
    [formatDuration_(td['アンコール'] || '')]
  ];
  sh.getRange('D4:D7').setValues(targetRows);

  const totalRows = PROGRAM_LAST_ROW - PROGRAM_FIRST_ROW + 1;
  const colA = [];
  const colC = [];
  const colO = [];
  const songs = Array.isArray(plan.songs) ? plan.songs.slice(0, totalRows) : [];

  for (let i = 0; i < totalRows; i++) {
    const s = songs[i];
    if (s && PROGRAM_PARTS.includes(s.part) && s.subId) {
      const title = titleBySubId[s.subId] || s.title || '';
      colA.push([s.part]);
      colC.push([`[${s.subId}] ${title}`]);
      colO.push([String(s.memo || '')]);
    } else {
      colA.push(['']);
      colC.push(['']);
      colO.push(['']);
    }
  }

  sh.getRange(PROGRAM_FIRST_ROW, 1, totalRows, 1).setValues(colA);
  sh.getRange(PROGRAM_FIRST_ROW, 3, totalRows, 1).setValues(colC);
  sh.getRange(PROGRAM_FIRST_ROW, 15, totalRows, 1).setValues(colO);
}

function handleSaveProgramPlans_(body) {
  const rawSettings = getSettingsRaw_();
  const configuredPass = String(rawSettings.committee_passcode || '').trim();
  const inputPass = String((body && body.passcode) || '').trim();
  if (!configuredPass) {
    return { success: false, error: 'Settings シートに「committee_passcode」が設定されていないため保存できません。' };
  }
  if (!inputPass || inputPass !== configuredPass) {
    return { success: false, error: '選曲委員専用URLキーが一致しません。' };
  }

  const incomingPlans = Array.isArray(body && body.plans) ? body.plans : [];
  if (incomingPlans.length === 0) {
    return { success: false, error: '保存するプログラム案が1件もありません。' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    // 楽観的ロック: 他の委員やスプレッドシート側で先に更新されていた場合は衝突を通知
    const curVer = getProgramVersionInfo_();
    const baseVersion = body && body.baseVersion !== undefined ? String(body.baseVersion) : '';
    const forceOverwrite = !!(body && body.forceOverwrite);
    if (baseVersion && curVer.version !== '0' && curVer.version !== baseVersion && !forceOverwrite) {
      const who = curVer.savedBy ? `${curVer.savedBy}（${curVer.savedAt}）` : '別の担当者';
      return {
        success: false,
        conflict: true,
        currentVersion: curVer.version,
        lastSavedBy: curVer.savedBy,
        lastSavedAt: curVer.savedAt,
        error: `あなたが編集している間に、${who} がプログラム案を更新しました。上書きを防ぐため保存を中断しました。`
      };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const subSheet = ss.getSheetByName(SHEETS.SUBMISSIONS);
    const titleBySubId = {};
    if (subSheet && subSheet.getLastRow() > 1) {
      const sRows = subSheet.getDataRange().getDisplayValues().slice(1);
      sRows.forEach(r => {
        const sid = String(r[0] || '').trim();
        if (sid) titleBySubId[sid] = String(r[13] || '').trim();
      });
    }

    const isProgramSheet = sh => {
      if (!sh || sh.getLastRow() < 10 || sh.getLastColumn() < 3) return false;
      const hA = String(sh.getRange('A10').getDisplayValue() || '').trim();
      const hC = String(sh.getRange('C10').getDisplayValue() || '').trim();
      return hA === '配置' && hC.includes('候補曲');
    };

    const usedSheetNames = new Set();
    const savedCheckedMap = {};
    const savedMemoMap = {};
    const savedNames = [];

    incomingPlans.forEach((plan, idx) => {
      let shName = String(plan.sheetName || '').trim();
      let sh = shName ? ss.getSheetByName(shName) : null;

      if (sh && !isProgramSheet(sh)) {
        sh = null;
        shName = '';
      }

      if (!sh) {
        // 新規タブ名を安全に採番
        const labels = ['', '_案B', '_案C', '_案D', '_案E', '_案F', '_案G', '_案H', '_案I', '_案J'];
        for (let i = 0; i < labels.length; i++) {
          const cand = SHEETS.PROGRAM + labels[i];
          if (!ss.getSheetByName(cand) && !usedSheetNames.has(cand)) {
            shName = cand;
            break;
          }
        }
        if (!shName || ss.getSheetByName(shName)) {
          shName = `${SHEETS.PROGRAM}_${Utilities.formatDate(new Date(), 'Asia/Tokyo', 'MMdd_HHmmss')}_${idx + 1}`;
        }
        sh = buildProgramSheet_(ss, shName, plan.planName || `案${idx + 1}`);
      }

      usedSheetNames.add(shName);
      writePlanDataToSheet_(sh, plan, titleBySubId);
      savedCheckedMap[shName] = !!plan.selectedForVote;
      savedMemoMap[shName] = String(plan.compareMemo || '');
      savedNames.push(shName);
    });

    // 削除指定された Program 系タブがあれば安全に削除（最低1タブは残す）
    const deletedList = Array.isArray(body && body.deletedSheetNames) ? body.deletedSheetNames : [];
    deletedList.forEach(name => {
      const targetName = String(name || '').trim();
      if (!targetName || usedSheetNames.has(targetName)) return;
      const sh = ss.getSheetByName(targetName);
      if (sh && isProgramSheet(sh) && ss.getSheets().length > 1) {
        ss.deleteSheet(sh);
      }
    });

    SpreadsheetApp.flush();

    // Program比較タブも最新化（☑️チェックと比較メモを保存内容で反映）
    rebuildProgramComparisonSheetInternal_(ss, savedCheckedMap, savedMemoMap);
    const newVer = bumpProgramVersion_((body && body.editorName) || '選曲委員');
    clearAllCaches_();

    return {
      success: true,
      savedCount: savedNames.length,
      savedSheetNames: savedNames,
      plansVersion: newVer.version,
      lastSavedBy: newVer.savedBy,
      lastSavedAt: newVer.savedAt,
      updatedAt: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm')
    };
  } finally {
    lock.releaseLock();
  }
}

function rebuildProgramComparisonSheetInternal_(ss, overrideCheckedMap, overrideMemoMap) {
  const plans = collectProgramPlans_(ss);
  if (plans.length === 0) return false;

  const prev = getCompareSelectionState_(ss);
  const checkedMap = overrideCheckedMap || prev.checkedMap;
  const memoMap = overrideMemoMap || prev.memoMap;

  let sh = ss.getSheetByName(SHEETS.PROGRAM_COMPARE);
  if (!sh) {
    sh = ss.insertSheet(SHEETS.PROGRAM_COMPARE);
  } else {
    sh.clear();
  }

  const colCount = plans.length + 1;
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  const settings = getPublicSettings_();

  sh.getRange(1, 1, 1, colCount).merge()
    .setValue(`📊 プログラム案 横並び比較ボード（${settings.roundName} / ${plans.length}案 / 更新: ${nowStr}）`)
    .setFontWeight('bold').setFontSize(12).setBackground('#1e3a8a').setFontColor('#ffffff');
  sh.setRowHeight(1, 30);

  sh.getRange(2, 1, 1, colCount).merge()
    .setValue('「☑️ 投票にかける」にチェックを入れた案（3〜4案）だけが「🗳️ プログラム決選投票フォームを自動作成」の対象になります。各案を修正したら、このメニューを再実行すると最新化されます（☑️と手入力の比較メモは保持）。')
    .setFontSize(9).setFontColor('#374151').setBackground('#eff6ff').setWrap(true);
  sh.setRowHeight(2, 32);

  const rows = [
    ['シート名'].concat(plans.map(p => p.sheetName)),
    ['案名'].concat(plans.map(p => p.planName)),
    ['☑️ 投票にかける'].concat(plans.map(p => !!checkedMap[p.sheetName])),
    ['対象部'].concat(plans.map(p => p.usedPartsLabel)),
    ['曲数'].concat(plans.map(p => `${p.songs.length}曲`)),
    ['合計演奏時間（目標差）'].concat(plans.map(p => p.totalDuration ? `${p.totalDuration}${p.timeDiff ? `（${p.timeDiff}）` : ''}` : '-')),
    ['概算費用合計（予算判定）'].concat(plans.map(p => p.totalCost ? `${p.totalCost}${p.budgetStatus ? `（${p.budgetStatus}）` : ''}` : '-')),
    ['平均グレード'].concat(plans.map(p => p.avgGrade || '-')),
    ['1次投票 合計 / 平均'].concat(plans.map(p => p.hasVotes ? `合計 ${p.totalFirstVotes}票（平均 ${p.avgFirstVotes.toFixed(1)}票/曲）` : '未集計')),
    ['過去6回 / 重複注意'].concat(plans.map(p => p.warningSummary || 'OK')),
    ['コンセプト・メモ'].concat(plans.map(p => p.conceptMemo || '')),
    ['比較メモ（手入力）'].concat(plans.map(p => memoMap[p.sheetName] || ''))
  ];

  const activeParts = PROGRAM_ADOPT_PARTS.filter(pt => plans.some(p => p.songs.some(s => s.part === pt)));
  const partHeaderRows = [];
  activeParts.forEach(part => {
    const maxInPart = plans.reduce((mx, p) => Math.max(mx, p.songs.filter(s => s.part === part).length), 0);
    partHeaderRows.push(3 + rows.length);
    rows.push([`▼ ${part}`].concat(plans.map(p => {
      const cnt = p.songs.filter(s => s.part === part).length;
      return cnt > 0 ? `${cnt}曲` : '（なし）';
    })));

    for (let idx = 0; idx < maxInPart; idx++) {
      const line = [`${part} ${idx + 1}曲目`];
      plans.forEach(p => {
        const partSongs = p.songs.filter(s => s.part === part);
        const s = partSongs[idx];
        if (!s) { line.push(''); return; }
        const meta = [
          s.duration || '',
          s.grade ? `Gr.${s.grade}` : '',
          s.salesType || '',
          s.votes !== null ? `1次:${s.votes}票` : ''
        ].filter(Boolean).join(' / ');
        const cellLines = [s.title];
        if (meta) cellLines.push(meta);
        if (s.warning) cellLines.push(s.warning);
        if (s.memo) cellLines.push(`メモ: ${s.memo}`);
        line.push(cellLines.join('\n'));
      });
      rows.push(line);
    }
  });

  sh.getRange(3, 1, rows.length, colCount).setValues(rows)
    .setVerticalAlignment('top').setWrap(true)
    .setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  sh.getRange(3, 1, rows.length, 1).setFontWeight('bold').setBackground('#f3f4f6');
  sh.getRange(3, 2, 1, plans.length).setFontSize(9).setFontColor('#6b7280').setBackground('#f9fafb');
  sh.getRange(4, 1, 1, colCount).setFontWeight('bold').setFontSize(11).setBackground('#1d4ed8').setFontColor('#ffffff');
  sh.getRange(5, 1, 1, colCount).setBackground('#fef9c3').setVerticalAlignment('middle');
  sh.getRange(5, 2, 1, plans.length).insertCheckboxes().setHorizontalAlignment('center');
  sh.getRange(14, 2, 1, plans.length).setBackground('#fefce8');

  partHeaderRows.forEach(rNum => {
    sh.getRange(rNum, 1, 1, colCount).setFontWeight('bold').setBackground('#dbeafe').setFontColor('#1e3a8a');
  });

  sh.setColumnWidth(1, 180);
  for (let c = 2; c <= colCount; c++) {
    sh.setColumnWidth(c, 250);
  }
  sh.setFrozenRows(5);
  sh.setFrozenColumns(1);
  return { sh, count: plans.length };
}

function buildProgramComparisonSheet() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const res = rebuildProgramComparisonSheetInternal_(ss);
  if (!res) {
    ui.alert('お知らせ', `採用曲（第1部〜第3部・アンコール）が入力された「${SHEETS.PROGRAM}」系シートが見つかりませんでした。\n先にプログラム案を作成してから実行してください。`, ui.ButtonSet.OK);
    return;
  }
  bumpProgramVersion_('スプレッドシート操作');
  clearAllCaches_();
  ss.setActiveSheet(res.sh);
  ui.alert(
    '比較ボードを更新しました',
    `${res.count} 個のプログラム案を「${SHEETS.PROGRAM_COMPARE}」タブへ横並びでまとめました！\n\n・5行目の「☑️ 投票にかける」にチェックを入れた案（3〜4案）だけが、決選投票フォーム作成および program.html 閲覧モードの対象になります。\n・各案タブを修正したあとは、もう一度このメニューを実行すると最新内容へ更新されます。`,
    ui.ButtonSet.OK
  );
}

function createProgramVotingForm() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getPublicSettings_();
  const allPlans = collectProgramPlans_(ss);

  if (allPlans.length === 0) {
    ui.alert('お知らせ', `採用曲（第1部〜第3部・アンコール）が入力された「${SHEETS.PROGRAM}」系シートが見つかりませんでした。\n先にプログラム案を作成してから実行してください。`, ui.ButtonSet.OK);
    return;
  }

  // Program比較タブで「☑️ 投票にかける」にチェックされた案があれば、その案だけに絞り込む
  const cmpState = getCompareSelectionState_(ss);
  const checkedPlans = cmpState.hasSheet
    ? allPlans.filter(p => !!cmpState.checkedMap[p.sheetName])
    : [];
  const filteredByCompare = checkedPlans.length > 0;
  const plans = filteredByCompare ? checkedPlans : allPlans;

  const planPreview = plans.map((p, idx) =>
    `${idx + 1}. [${p.sheetName}] ${p.planName}（${p.usedPartsLabel}・全${p.songs.length}曲${p.totalDuration ? ' / ' + p.totalDuration : ''}）`
  ).join('\n');

  const sourceNote = filteredByCompare
    ? `（※「${SHEETS.PROGRAM_COMPARE}」タブで ☑️ チェックされた ${plans.length} 案のみを対象にします）`
    : `（※「${SHEETS.PROGRAM_COMPARE}」タブの ☑️ チェックが無いため、入力済みの全 ${plans.length} 案を対象にします）`;
  const warnSingle = plans.length === 1 ? '\n\n⚠️ 対象案が1つだけです。複数案を比較する場合は先に案を追加・チェックしてください。' : '';
  const confirm = ui.alert(
    'プログラム決選投票フォームの作成',
    `${settings.roundName} のプログラム決選投票フォームを作成します（ラジオボタン1案選択＋任意コメント）。\n${sourceNote}\n\n【対象のプログラム案（${plans.length}案）】\n${planPreview}${warnSingle}\n\nよろしいですか？`,
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  // 全案が単一の部（例：第1部のみ）ならタイトルにも反映
  const allPartsSet = new Set();
  plans.forEach(p => p.usedParts.forEach(pt => allPartsSet.add(pt)));
  const scopeLabel = allPartsSet.size === 1 ? `（${Array.from(allPartsSet)[0]}）` : '';

  const form = FormApp.create(`${settings.roundName}${scopeLabel} プログラム決選投票`);
  const listUrl = settings.publicSiteUrl ? `${settings.publicSiteUrl.replace(/\/$/, '')}/list.html` : '';
  form.setDescription(
    `選曲委員会で絞り込んだプログラム案の中から、もっとも演奏してみたい案を1つ選んで投票してください。\n` +
    (listUrl ? `\n全候補曲の詳細・楽器編成の確認はこちら：\n${listUrl}\n` : '') +
    `\n※各案の曲目・演奏時間・参考音源URLは下記の案内欄をご確認ください。`
  );

  form.addTextItem().setTitle('お名前（重複回答の確認用）').setRequired(true);

  const choiceLabels = [];
  plans.forEach(p => {
    const headerMeta = [
      `全${p.songs.length}曲`,
      p.totalDuration ? `合計 ${p.totalDuration}` : '',
      p.avgGrade ? `平均Gr.${p.avgGrade}` : ''
    ].filter(Boolean).join(' ／ ');

    const descLines = [];
    if (p.conceptMemo) {
      descLines.push(`【コンセプト・メモ】\n${p.conceptMemo}`, '');
    }

    PROGRAM_ADOPT_PARTS.forEach(part => {
      const partSongs = p.songs.filter(s => s.part === part);
      if (partSongs.length === 0) return;
      descLines.push(`▼ ${part}`);
      partSongs.forEach((s, idx) => {
        const meta = [s.composer, s.duration, s.grade ? `Gr.${s.grade}` : ''].filter(Boolean).join(' ／ ');
        descLines.push(`${idx + 1}. ${s.title}${meta ? `（${meta}）` : ''}`);
        if (s.youtubeUrl) descLines.push(`   ▶ 音源: ${s.youtubeUrl}`);
        if (s.memo) descLines.push(`   ※ ${s.memo}`);
      });
      descLines.push('');
    });

    form.addSectionHeaderItem()
      .setTitle(`■ ${p.planName}（${headerMeta}）`)
      .setHelpText(descLines.join('\n').trim());

    choiceLabels.push(`[${p.sheetName}] ${p.planName}（全${p.songs.length}曲${p.totalDuration ? ' / ' + p.totalDuration : ''}）`);
  });

  form.addMultipleChoiceItem()
    .setTitle('もっとも演奏してみたいプログラム案を1つ選んでください')
    .setChoiceValues(choiceLabels)
    .setRequired(true);

  form.addParagraphTextItem()
    .setTitle('ご意見・ご感想・曲順や演出へのコメント（任意）')
    .setRequired(false);

  const beforeIds = new Set(ss.getSheets().map(s => s.getSheetId()));
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();
  Utilities.sleep(1500);

  let responseSheetName = '';
  const newSheet = ss.getSheets().find(s => !beforeIds.has(s.getSheetId()));
  if (newSheet) {
    const baseName = `プログラム投票回答_${settings.roundId}`;
    responseSheetName = ss.getSheetByName(baseName)
      ? `${baseName}_${Utilities.formatDate(new Date(), 'Asia/Tokyo', 'MMdd_HHmm')}`
      : baseName;
    newSheet.setName(responseSheetName);
  }

  const publishedUrl = form.getPublishedUrl();
  const editUrl = form.getEditUrl();
  setSettingValue_('program_voting_form_url', publishedUrl);
  if (responseSheetName) setSettingValue_('program_voting_response_sheet', responseSheetName);
  const rawSettings = getSettingsRaw_();
  if (rawSettings.show_program_voting_link === undefined) {
    setSettingValue_('show_program_voting_link', 'FALSE');
  }
  clearAllCaches_();

  ui.alert(
    '🎉 プログラム決選投票フォームを作成しました！',
    `対象案数：${plans.length} 案\n回答タブ「${responseSheetName || 'フォームの回答'}」をこのスプレッドシートへ接続しました。\n\n【団員共有用URL（回答URL）】\n${publishedUrl}\n\n【管理者用編集URL】\n${editUrl}\n\n※回答URLは Settings シートの program_voting_form_url に保存しました。\n※閲覧ページ(list.html)にボタンを出したい時は Settings の show_program_voting_link を TRUE にしてキャッシュを更新してください。`,
    ui.ButtonSet.OK
  );
}

function aggregateProgramVotes() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getPublicSettings_();
  const resSheetName = settings.programVotingResponseSheet;

  if (!resSheetName) {
    ui.alert('エラー', 'Settingsシートの「program_voting_response_sheet」にプログラム投票回答タブ名が設定されていません。\n先に「🗳️ プログラム決選投票フォームを自動作成」を実行してください。', ui.ButtonSet.OK);
    return;
  }
  const resSheet = ss.getSheetByName(resSheetName);
  if (!resSheet) {
    ui.alert('エラー', `回答シート「${resSheetName}」が見つかりません。`, ui.ButtonSet.OK);
    return;
  }

  const rows = resSheet.getDataRange().getDisplayValues();
  if (rows.length <= 1) {
    ui.alert('お知らせ', 'まだ投票回答が0件です。', ui.ButtonSet.OK);
    return;
  }

  const headers = rows[0].map(h => String(h || '').trim());
  const summaryHeaderText = 'プログラム投票 集計結果';
  const existingSummaryCol = headers.indexOf(summaryHeaderText);
  const formColCount = existingSummaryCol !== -1 ? existingSummaryCol : headers.length;

  let voteCol = headers.slice(0, formColCount).findIndex(h => h.includes('プログラム案'));
  if (voteCol === -1) {
    // フォールバック: 回答値に [Program 等を含む列を探す
    for (let c = 0; c < formColCount; c++) {
      if (rows.slice(1).some(r => /^\[[^\]]+\]\s*/.test(String(r[c] || '').trim()))) {
        voteCol = c;
        break;
      }
    }
  }
  if (voteCol === -1) {
    ui.alert('エラー', '回答シートからプログラム案の投票列を特定できませんでした。', ui.ButtonSet.OK);
    return;
  }

  const nameCol = headers.slice(0, formColCount).findIndex(h => h.includes('お名前') || h.includes('名前'));
  const validAnswers = rows.slice(1).filter(r => String(r[voteCol] || '').trim() !== '');
  if (validAnswers.length === 0) {
    ui.alert('お知らせ', '有効な投票回答が0件です。', ui.ButtonSet.OK);
    return;
  }

  const counts = {};
  const nameCounts = {};
  validAnswers.forEach(r => {
    const choice = String(r[voteCol] || '').trim();
    counts[choice] = (counts[choice] || 0) + 1;
    if (nameCol >= 0) {
      const n = normalizeText_(r[nameCol] || '');
      if (n) nameCounts[n] = (nameCounts[n] || 0) + 1;
    }
  });

  const duplicateNamesCount = Object.values(nameCounts).filter(c => c > 1).length;
  const totalVotes = validAnswers.length;
  const ranking = Object.keys(counts)
    .map(label => ({
      label,
      votes: counts[label],
      rate: totalVotes > 0 ? counts[label] / totalVotes : 0
    }))
    .sort((a, b) => b.votes - a.votes || a.label.localeCompare(b.label, 'ja'));

  // 回答シートの右側（既存の集計表位置、なければフォーム列の2列右）に集計表を出力
  const startCol = existingSummaryCol !== -1 ? existingSummaryCol + 1 : formColCount + 2;
  const clearRows = Math.max(resSheet.getLastRow(), ranking.length + 6);
  resSheet.getRange(1, startCol, clearRows, 4).clearContent();

  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  resSheet.getRange(1, startCol, 1, 4).setValues([[summaryHeaderText, `有効回答: ${totalVotes}名`, `集計日時: ${nowStr}`, duplicateNamesCount > 0 ? `※重複名 ${duplicateNamesCount}件` : '']])
    .setFontWeight('bold').setBackground('#dbeafe');
  resSheet.getRange(2, startCol, 1, 4).setValues([['順位', 'プログラム案', '得票数', '得票率']])
    .setFontWeight('bold').setBackground('#e0f2fe');

  const outRows = ranking.map((item, idx) => [`${idx + 1}位`, item.label, item.votes, item.rate]);
  resSheet.getRange(3, startCol, outRows.length, 4).setValues(outRows);
  resSheet.getRange(3, startCol + 2, outRows.length, 1).setNumberFormat('#,##0"票"');
  resSheet.getRange(3, startCol + 3, outRows.length, 1).setNumberFormat('0.0%');
  resSheet.getRange(2, startCol, outRows.length + 1, 4).setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  const msgLines = [
    `有効回答数：${totalVotes} 名` + (duplicateNamesCount > 0 ? `（⚠️ 同一氏名の重複回答あり：${duplicateNamesCount} 名分を確認してください）` : ''),
    '',
    '【集計ランキング】'
  ];
  ranking.forEach((item, idx) => {
    msgLines.push(`${idx + 1}位：${item.votes}票（${(item.rate * 100).toFixed(1)}%） ${item.label}`);
  });
  msgLines.push(
    '',
    `※回答タブ「${resSheetName}」の右側にも集計表を出力しました。`,
    '※採用するプログラム案が決まったら、その案のタブを開いた状態で「✅ 現在のProgram案をSubmissions(採否・配置)へ反映」を実行してください。'
  );

  ui.alert('🏆 プログラム決選投票 集計結果', msgLines.join('\n'), ui.ButtonSet.OK);
}

// ==========================================
// 過去6回該当フラグの再計算
// ==========================================
function recalcRecentHistoryFlags() {
  const settings = getPublicSettings_();
  const recent = getRecentHistoryMap_(settings.excludeRecentN);
  const sub = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.SUBMISSIONS);
  if (!sub || sub.getLastRow() <= 1) return;

  const rows = sub.getDataRange().getDisplayValues().slice(1);
  const flags = rows.map(r => {
    const label = findRecentLabel_(recent, String(r[12] || '').trim(), String(r[13] || ''));
    return [label ? `要確認(${label})` : ''];
  });
  sub.getRange(2, 27, flags.length, 1).setValues(flags);
  clearAllCaches_();
  SpreadsheetApp.getUi().alert('完了', '過去6回該当フラグを再計算しました。', SpreadsheetApp.getUi().ButtonSet.OK);
}

// ==========================================
// YouTube再生リスト自動作成
// ==========================================
function createPlaylistAll() { createYouTubePlaylist_('all'); }
function createPlaylistPart1() { createYouTubePlaylist_('第1部系'); }
function createPlaylistPart2() { createYouTubePlaylist_('第2部系'); }

function createYouTubePlaylist_(targetGroup) {
  const ui = SpreadsheetApp.getUi();
  const settings = getPublicSettings_();
  const label = targetGroup === 'all' ? 'すべて' : targetGroup;
  const res = ui.prompt('YouTube再生リスト作成', `作成する再生リスト名を入力してください（対象：${label}）:`, ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const playlistTitle = res.getResponseText().trim() || `${settings.roundName} 選曲候補（${label}）`;

  const listData = getPublicListData_();
  const videoIds = [];
  const skippedSongs = [];
  listData.items.forEach(it => {
    if (targetGroup !== 'all' && it.partGroup !== targetGroup) return;
    let addedForSong = false;
    const mainVid = extractYouTubeId_(it.youtubeUrl);
    if (mainVid) {
      if (!videoIds.includes(mainVid)) videoIds.push(mainVid);
      addedForSong = true;
    }
    extractAllYouTubeIdsFromText_(it.remarks).forEach(vid => {
      if (!videoIds.includes(vid)) videoIds.push(vid);
      addedForSong = true;
    });
    if (!addedForSong) skippedSongs.push(it.title);
  });

  if (videoIds.length === 0) {
    ui.alert('お知らせ', '該当する有効なYouTube URLが見つかりませんでした。', ui.ButtonSet.OK);
    return;
  }

  try {
    const pl = YouTube.Playlists.insert({
      snippet: { title: playlistTitle, description: `${settings.roundName} 選曲投稿システムより自動生成` },
      status: { privacyStatus: 'unlisted' }
    }, 'snippet,status');
    let ok = 0;
    videoIds.forEach(vid => {
      try {
        YouTube.PlaylistItems.insert({ snippet: { playlistId: pl.id, resourceId: { kind: 'youtube#video', videoId: vid } } }, 'snippet');
        ok++;
      } catch (e) { console.error(e); }
    });
    const shareUrl = `https://www.youtube.com/playlist?list=${pl.id}`;
    const sub = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.SUBMISSIONS);
    if (sub) sub.getRange('A1').setNote(`最新YouTube再生リスト(${label}):\n${shareUrl}`);

    let doneMsg = `追加成功: ${ok} / ${videoIds.length} 本\n\n共有URL:\n${shareUrl}\n\n（※SubmissionsのA1セルのメモにも保存しました）`;
    if (skippedSongs.length > 0) {
      doneMsg += `\n\n⚠️ 単一動画URLが取得できずスキップした曲（再生リストURL等・${skippedSongs.length}曲）：\n・` + skippedSongs.slice(0, 10).join('\n・') + (skippedSongs.length > 10 ? '\nほか' : '');
    }
    ui.alert('作成完了', doneMsg, ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('エラー', 'YouTube再生リストの作成に失敗しました。\n' + e.toString(), ui.ButtonSet.OK);
  }
}

// ==========================================
// ヘルパー関数
// ==========================================
function normalizeText_(str) {
  return String(str || '').normalize('NFKC').replace(/[\s\u3000]+/g, '').toLowerCase();
}

function getNextSongNumber_(songRows) {
  let max = 0;
  for (let i = 1; i < songRows.length; i++) {
    const m = String(songRows[i][0] || '').match(/^S(\d+)$/);
    if (m) max = Math.max(max, parseInt(m[1], 10));
  }
  return max + 1;
}

function formatDuration_(input) {
  if (!input) return '';
  let s = String(input).replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0));
  let h = 0, m = 0, sec = 0;
  if (s.includes(':')) {
    const parts = s.replace(/[^0-9:]/g, '').split(':');
    if (parts.length >= 3) { h = parseInt(parts[0], 10) || 0; m = parseInt(parts[1], 10) || 0; sec = parseInt(parts[2], 10) || 0; }
    else if (parts.length === 2) { m = parseInt(parts[0], 10) || 0; sec = parseInt(parts[1], 10) || 0; }
  } else {
    const mH = s.match(/([0-9]+)\s*時間/); if (mH) h = parseInt(mH[1], 10);
    const mM = s.match(/([0-9]+)\s*分/); if (mM) m = parseInt(mM[1], 10);
    const mS = s.match(/([0-9]+)\s*秒/); if (mS) sec = parseInt(mS[1], 10);
    if (!mH && !mM && !mS) {
      const mNum = s.match(/^[^0-9]*([0-9]+)[^0-9]*$/);
      if (mNum) m = parseInt(mNum[1], 10);
    }
  }
  if (sec >= 60) { m += Math.floor(sec / 60); sec %= 60; }
  if (m >= 60) { h += Math.floor(m / 60); m %= 60; }
  if (h === 0 && m === 0 && sec === 0) return '';
  const pad = n => String(n).padStart(2, '0');
  return `${pad(h)}:${pad(m)}:${pad(sec)}`;
}

function extractYouTubeId_(url) {
  if (!url) return '';
  const m = String(url).match(/(?:youtu\.be\/|youtube\.com\/(?:embed\/|v\/|watch\?v=|watch\?.+&v=))([a-zA-Z0-9_-]{11})/);
  return m ? m[1] : '';
}

function extractAllYouTubeIdsFromText_(text) {
  if (!text) return [];
  const ids = [];
  const re = /(?:youtu\.be\/|youtube\.com\/(?:embed\/|v\/|watch\?v=|watch\?[^\s"']*?&v=))([a-zA-Z0-9_-]{11})/g;
  let m;
  while ((m = re.exec(String(text))) !== null) {
    if (!ids.includes(m[1])) ids.push(m[1]);
  }
  return ids;
}

function durationToSeconds_(input) {
  const formatted = formatDuration_(input);
  if (!formatted) return 0;
  const parts = formatted.split(':').map(n => parseInt(n, 10) || 0);
  if (parts.length !== 3) return 0;
  return parts[0] * 3600 + parts[1] * 60 + parts[2];
}

function formatSecondsShort_(sec) {
  const total = Math.max(0, Math.round(Number(sec) || 0));
  if (total === 0) return '';
  const h = Math.floor(total / 3600);
  const m = Math.floor((total % 3600) / 60);
  const s = total % 60;
  const pad = n => String(n).padStart(2, '0');
  return h > 0 ? `${h}:${pad(m)}:${pad(s)}` : `${pad(m)}:${pad(s)}`;
}

function parseIso8601Duration_(iso) {
  const m = String(iso || '').match(/^PT(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?$/i);
  if (!m) return 0;
  return (parseInt(m[1], 10) || 0) * 3600 + (parseInt(m[2], 10) || 0) * 60 + (parseInt(m[3], 10) || 0);
}

function extractAllYouTubeVideos_(html) {
  if (!html) return [];
  const src = String(html);
  const list = [];
  const seen = new Set();
  const re = /youtube\.com\/embed\/([a-zA-Z0-9_-]{11})[^"'<>]*["'][^>]*>\s*<\/iframe>(?:\s*<\/div>)?([^<]{1,80})?/gi;
  let m;
  while ((m = re.exec(src)) !== null) {
    const id = m[1];
    if (seen.has(id)) continue;
    seen.add(id);
    const rawLabel = m[2] ? decodeHtmlEntities_(m[2]).replace(/[\s\t\r\n]+/g, ' ').trim() : '';
    const label = (rawLabel && rawLabel.length <= 60 && !/[{};]/.test(rawLabel)) ? rawLabel : '';
    list.push({ id, url: `https://www.youtube.com/watch?v=${id}`, label });
  }
  // iframe直後マッチで拾えなかった埋め込みURLもフォールバック回収
  const fallbackRe = /youtube\.com\/embed\/([a-zA-Z0-9_-]{11})/gi;
  while ((m = fallbackRe.exec(src)) !== null) {
    const id = m[1];
    if (seen.has(id)) continue;
    seen.add(id);
    list.push({ id, url: `https://www.youtube.com/watch?v=${id}`, label: '' });
  }
  return list;
}

function fetchYouTubeVideosMeta_(videoIds) {
  const map = {};
  if (!Array.isArray(videoIds) || videoIds.length === 0) return map;
  if (typeof YouTube === 'undefined' || !YouTube.Videos) return map;
  try {
    const res = YouTube.Videos.list('contentDetails,snippet', { id: videoIds.slice(0, 50).join(',') });
    const items = (res && Array.isArray(res.items)) ? res.items : [];
    items.forEach(item => {
      if (!item || !item.id) return;
      map[item.id] = {
        durationSec: item.contentDetails ? parseIso8601Duration_(item.contentDetails.duration) : 0,
        title: (item.snippet && item.snippet.title) ? String(item.snippet.title).trim() : ''
      };
    });
  } catch (e) {
    console.error('YouTubeメタ情報取得スキップ:', e);
  }
  return map;
}

function evaluateYouTubeCheck_(enriched, songDurationStr) {
  if (!Array.isArray(enriched) || enriched.length === 0) {
    return { videoCount: 0, isSampleLikely: false, reason: '' };
  }

  const songSec = durationToSeconds_(songDurationStr);
  const firstSec = enriched[0].durationSec || 0;
  const knownSecs = enriched.map(v => v.durationSec).filter(n => n > 0);
  const totalSec = knownSecs.reduce((a, b) => a + b, 0);
  const sampleKeywordRe = /(?:サンプル|試聴|抜粋|ダイジェスト|\bsample\b|\bpreview\b|\bshort\s*ver)/i;
  const titleLooksSample = enriched.some(v => sampleKeywordRe.test(v.videoTitle || ''));

  let isSampleLikely = false;
  let reason = '';

  if (enriched.length === 1) {
    if (songSec >= 90 && firstSec > 0 && firstSec < songSec * 0.65 && (songSec - firstSec) >= 45) {
      isSampleLikely = true;
      reason = 'duration_short';
    } else if (titleLooksSample) {
      isSampleLikely = true;
      reason = 'title_keyword';
    }
  } else {
    if (songSec >= 90 && knownSecs.length === enriched.length && totalSec > 0 && totalSec < songSec * 0.60 && (songSec - totalSec) >= 60) {
      isSampleLikely = true;
      reason = 'multi_duration_short';
    } else if (titleLooksSample) {
      isSampleLikely = true;
      reason = 'title_keyword';
    }
  }

  return {
    videoCount: enriched.length,
    isSampleLikely,
    reason,
    songDurationSec: songSec,
    songDurationLabel: formatSecondsShort_(songSec),
    firstVideoDurationSec: firstSec,
    firstVideoDurationLabel: formatSecondsShort_(firstSec),
    totalVideoDurationSec: totalSec,
    totalVideoDurationLabel: formatSecondsShort_(totalSec)
  };
}

function analyzeScrapedYouTube_(rawVideos, songDurationStr) {
  const videos = Array.isArray(rawVideos) ? rawVideos : [];
  if (videos.length === 0) {
    return {
      youtubeUrl: '',
      extraYoutubeVideos: [],
      youtubeCheck: { videoCount: 0, isSampleLikely: false, reason: '' }
    };
  }

  const metaMap = fetchYouTubeVideosMeta_(videos.map(v => v.id));
  const enriched = videos.map(v => {
    const meta = metaMap[v.id] || {};
    const durationSec = meta.durationSec || 0;
    return {
      id: v.id,
      url: v.url,
      label: v.label || meta.title || '',
      videoTitle: meta.title || '',
      durationSec,
      durationLabel: formatSecondsShort_(durationSec)
    };
  });

  const youtubeCheck = evaluateYouTubeCheck_(enriched, songDurationStr);

  return {
    youtubeUrl: enriched[0].url,
    extraYoutubeVideos: enriched.slice(1).map(v => ({
      url: v.url,
      label: v.label,
      durationSec: v.durationSec,
      durationLabel: v.durationLabel
    })),
    youtubeCheck
  };
}

function handleCheckYoutube_(body) {
  const songs = Array.isArray(body.songs) ? body.songs : [];
  if (songs.length === 0) return { success: true, results: [] };

  const allIds = [];
  const perSongIds = songs.map(s => {
    const ids = [];
    const mainId = extractYouTubeId_(s.youtubeUrl || '');
    if (mainId) ids.push(mainId);
    extractAllYouTubeIdsFromText_(s.remarks || '').forEach(id => {
      if (!ids.includes(id)) ids.push(id);
    });
    ids.forEach(id => { if (!allIds.includes(id)) allIds.push(id); });
    return ids;
  });

  const metaMap = fetchYouTubeVideosMeta_(allIds);
  const results = songs.map((s, idx) => {
    const enriched = perSongIds[idx].map(id => {
      const meta = metaMap[id] || {};
      return {
        id,
        videoTitle: meta.title || '',
        durationSec: meta.durationSec || 0
      };
    });
    return {
      index: idx,
      title: String(s.title || '').trim(),
      youtubeCheck: evaluateYouTubeCheck_(enriched, s.duration || '')
    };
  });

  return { success: true, results };
}

function extractPrice_(str) {
  if (!str) return '';
  const cleaned = String(str).replace(/,/g, '').match(/(\d+)/);
  return cleaned ? cleaned[1] : '';
}

function fetchHtml_(url, charset) {
  const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  const code = response.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error(`ページの取得に失敗しました (HTTP ${code}): ${url}`);
  }
  return charset ? response.getContentText(charset) : response.getContentText();
}

function decodeHtmlEntities_(str) {
  if (!str) return '';
  return String(str)
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&#(\d+);/g, (_, dec) => String.fromCharCode(Number(dec)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
}

function extractInfo_(text, regex) {
  const match = String(text || '').match(regex);
  if (!match) return '';
  return decodeHtmlEntities_((match[1] || match[0] || '').replace(/<[^>]+>/g, ''))
    .replace(/[\s\t\n]+/g, ' ').trim();
}

function extractMultiline_(htmlChunk) {
  if (!htmlChunk) return '';
  return decodeHtmlEntities_(
    String(htmlChunk)
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<\/(?:dt|dd|dl|tr|li|p)>/gi, '\n')
      .replace(/<[^>]+>/g, '')
  ).split('\n').map(s => s.trim()).filter(Boolean).join('\n');
}

// ==========================================
// 6出版社URLスクレイピング
// ==========================================
function handleScrape_(url) {
  let info = null;
  if (url.includes('fostermusic.jp')) info = scrapeFosterMusic_(url);
  else if (url.includes('gakufu.co.jp') || url.includes('rocketmusic')) info = scrapeRocketMusic_(url);
  else if (url.includes('winds-score.com')) info = scrapeWindsScore_(url);
  else if (url.includes('brain-shop.net')) info = scrapeBrain_(url);
  else if (url.includes('ymm.co.jp')) info = scrapeYamaha_(url);
  else if (url.includes('cafua.shop') || url.includes('cafua')) info = scrapeCafua_(url);
  else return { success: false, error: '未対応の出版社サイトです（ブレーン / フォスター / ロケット / ウィンズスコア / ヤマハ / CAFUA に対応）' };

  const fields = ['title', 'composer', 'arranger', 'publisher', 'salesType', 'estimatedPrice', 'grade', 'duration', 'formation', 'youtubeUrl'];
  fields.forEach(f => { info[f] = info[f] || ''; });
  const rawVideos = Array.isArray(info._youtubeVideos)
    ? info._youtubeVideos
    : (info.youtubeUrl ? [{ id: extractYouTubeId_(info.youtubeUrl), url: info.youtubeUrl, label: '' }].filter(v => v.id) : []);
  delete info._youtubeVideos;

  const ytAnalysis = analyzeScrapedYouTube_(rawVideos, info.duration);
  if (ytAnalysis.youtubeUrl) info.youtubeUrl = ytAnalysis.youtubeUrl;
  info.extraYoutubeVideos = ytAnalysis.extraYoutubeVideos;
  info.youtubeCheck = ytAnalysis.youtubeCheck;
  info.publisherUrl = url;
  return { success: true, data: info };
}

function scrapeFosterMusic_(url) {
  const html = fetchHtml_(url);
  let ogTitle = extractInfo_(html, /<meta property="og:title" content="([^"]+)"/).replace(/\s*-\s*フォスターミュージック株式会社/g, '');
  const parts = ogTitle.split('：').map(s => s.trim());
  const title = (parts[0] || '').replace(/（[^）]+）/g, '').replace(/\[[^\]]+\]/g, '').trim();
  const composerOg = parts[1] ? parts[1].replace(/\[[^\]]+\]/g, '').trim() : '';

  const descMatch = html.match(/<div class="ec-productRole__description">([\s\S]*?)<\/div>/);
  const desc = descMatch ? descMatch[1] : html;
  const getProp = kw => {
    const m = desc.match(new RegExp(`${kw}[：:]\\s*([\\s\\S]*?)(?:<br|<\\/dd|\\n|$)`));
    return m ? decodeHtmlEntities_(m[1].replace(/<[^>]+>/g, '')).trim() : '';
  };

  const tab1Match = html.match(/<dt>出版社\s*\/\s*品番<\/dt><dd>([\s\S]*?)<\/dd>/);
  const publisher = tab1Match
    ? decodeHtmlEntities_(tab1Match[1].replace(/<[^>]+>/g, '')).split('/')[0].trim()
    : (extractInfo_(desc, /<h5>([\s\S]*?)<\/h5>/).split('／')[0].trim() || 'フォスターミュージック');

  const price = extractPrice_(extractInfo_(html, /class="ec-price__price"[^>]*>([\s\S]*?)<\/span>/));
  const salesType = /レンタル/.test(ogTitle) ? 'レンタル' : '購入';
  const instMatch = html.match(/<h4[^>]*>楽器編成<\/h4>[\s\S]*?<div class="dl_table">([\s\S]*?)<\/div>/);
  const formation = instMatch ? extractMultiline_(instMatch[1]) : getProp('編成');
  const ytVideos = extractAllYouTubeVideos_(html);

  return {
    title, composer: getProp('(?:作曲|作曲者)') || composerOg, arranger: getProp('(?:編曲|編曲者)'),
    publisher, salesType, estimatedPrice: price,
    grade: getProp('グレード'), duration: getProp('演奏時間'), formation,
    youtubeUrl: ytVideos.length > 0 ? ytVideos[0].url : '',
    _youtubeVideos: ytVideos
  };
}

function scrapeRocketMusic_(url) {
  const html = fetchHtml_(url);
  const rawTitle = extractInfo_(html, /<h1 class="ProductMeta__Title[^>]*>([^<]+)<\/h1>/) || extractInfo_(html, /<h1 class="product_title">([^<]+)<\/h1>/);
  const instMatch = html.match(/<td>編成<\/td>\s*<td>([\s\S]*?)<\/td>/);
  const formation = instMatch ? extractMultiline_(instMatch[1]) : (extractInfo_(html, /<td>編成概要<\/td>\s*<td>([\s\S]*?)<\/td>/) || '吹奏楽');
  const publisher = extractInfo_(html, /<span>出版社<\/span>\s*<span>([^<]+)<\/span>/) || 'ロケットミュージック';
  const priceMatch = html.match(/"price"\s*:\s*([0-9]+(?:\.[0-9]+)?)/);
  const price = priceMatch ? String(Math.round(Number(priceMatch[1]))) : extractPrice_(extractInfo_(html, /ProductMeta__Price[^>]*>([^<]+)</));
  const salesType = /レンタル/.test(rawTitle) ? 'レンタル' : '購入';
  const ytVideos = extractAllYouTubeVideos_(html);

  return {
    title: rawTitle,
    composer: extractInfo_(html, /<td>作曲者<\/td>\s*<td>([\s\S]*?)<\/td>/) || extractInfo_(html, /(?:作曲|作曲者)[：|:]([^<]+)/),
    arranger: extractInfo_(html, /<td>編曲者<\/td>\s*<td>([\s\S]*?)<\/td>/) || extractInfo_(html, /(?:編曲|編曲者)[：|:]([^<]+)/),
    publisher, salesType, estimatedPrice: price,
    grade: extractInfo_(html, /<td>グレード<\/td>\s*<td>([\s\S]*?)<\/td>/) || extractInfo_(html, /<span>グレード<\/span>\s*<span>([^<]+)<\/span>/),
    duration: extractInfo_(html, /<td>演奏時間<\/td>\s*<td>([\s\S]*?)<\/td>/) || extractInfo_(html, /<span>演奏時間<\/span>\s*<span>([^<]+)<\/span>/),
    formation,
    youtubeUrl: ytVideos.length > 0 ? ytVideos[0].url : '',
    _youtubeVideos: ytVideos
  };
}

function scrapeWindsScore_(url) {
  const html = fetchHtml_(url);
  const title = extractInfo_(html, /<h1[^>]*product-single__title[^>]*>([\s\S]*?)<\/h1>/);
  const publisher = extractInfo_(html, /<th>メーカー名<\/th>\s*<td>([\s\S]*?)<\/td>/) || 'ウィンズスコア';
  const price = extractPrice_(extractInfo_(html, /data-product-price[^>]*>([\s\S]*?)<\/span>/));
  const salesType = /レンタル/.test(title) ? 'レンタル' : '購入';
  const instMatch = html.match(/編成表[\s\S]*?<div[^>]*class="collapsible-content__inner[^>]*>([\s\S]*?)<\/div>/);
  const formation = instMatch ? extractMultiline_(instMatch[1]) : (extractInfo_(html, /<th>商品仕様<\/th>\s*<td>([\s\S]*?)<\/td>/) || extractInfo_(html, /<th>編成<\/th>\s*<td>([\s\S]*?)<\/td>/) || '吹奏楽');
  const ytVideos = extractAllYouTubeVideos_(html);

  return {
    title,
    composer: extractInfo_(html, /<th>作曲<\/th>\s*<td>([\s\S]*?)<\/td>/) || extractInfo_(html, /(?:作曲者|作曲)[：|:](.*?)(?=<br|編曲|年|グレード)/),
    arranger: extractInfo_(html, /<th>編曲<\/th>\s*<td>([\s\S]*?)<\/td>/) || extractInfo_(html, /(?:編曲者|編曲)[：|:](.*?)(?=<br|グレード|演奏時間)/),
    publisher, salesType, estimatedPrice: price,
    grade: (extractInfo_(html, /<th>難易度<\/th>\s*<td>([\s\S]*?)<\/td>/) || extractInfo_(html, /<th>グレード<\/th>\s*<td>([\s\S]*?)<\/td>/)).replace('グレード', '').trim(),
    duration: extractInfo_(html, /<th>演奏時間<\/th>\s*<td>([\s\S]*?)<\/td>/) || extractInfo_(html, /演奏時間[：|:](.*?)(?=<br|キー)/),
    formation,
    youtubeUrl: ytVideos.length > 0 ? ytVideos[0].url : '',
    _youtubeVideos: ytVideos
  };
}

function scrapeBrain_(url) {
  const html = fetchHtml_(url).replace(/<!--[\s\S]*?-->/g, '');
  const titleMatch = html.match(/<h1 class="h1 block-goods-name--text[^>]*>([\s\S]*?)<\/h1>/);
  const rawTitle = titleMatch ? decodeHtmlEntities_(titleMatch[1].replace(/<[^>]+>/g, '')).trim() : '';
  const title = rawTitle.replace(/【[^】]+】/g, '').split('／')[0].trim();
  const price = extractPrice_(extractInfo_(html, /class="block-goods-price--price[^>]*>([\s\S]*?)<span/));
  const ytVideos = extractAllYouTubeVideos_(html);

  // 1) 詳細情報を新形式 → 旧形式の順で独立判定
  let composer = '', arranger = '', publisher = '', formRaw = '', grade = '', duration = '', detailFormation = '';
  const newDetail = html.match(/<h2 class="h__itemtitle[^>]*>楽曲詳細情報<\/h2>[\s\S]*?<dl class="dl__item">([\s\S]*?)<\/dl>/);
  if (newDetail) {
    const db = newDetail[1];
    composer = extractInfo_(db, /<dt>作曲者?<\/dt>[\s\S]*?<dd>([\s\S]*?)<\/dd>/);
    arranger = extractInfo_(db, /<dt>編曲者?<\/dt>[\s\S]*?<dd>([\s\S]*?)<\/dd>/);
    duration = extractInfo_(db, /<dt>演奏時間<\/dt>[\s\S]*?<dd>([\s\S]*?)<\/dd>/);
    grade = extractInfo_(db, /<dt>グレード<\/dt>[\s\S]*?<dd>([\s\S]*?)<\/dd>/);
    detailFormation = extractInfo_(db, /<dt>編成<\/dt>[\s\S]*?<dd>([\s\S]*?)<\/dd>/);
    publisher = extractInfo_(db, /<dt>出版社<\/dt>[\s\S]*?<dd>([\s\S]*?)<\/dd>/);
    formRaw = extractInfo_(db, /<dt>販売形態<\/dt>[\s\S]*?<dd>([\s\S]*?)<\/dd>/);
  } else {
    const oldDetail = html.match(/ensou_title[^>]*>♪詳細情報♪<\/div>(?:<\/h3>)?[\s\S]*?<div class="main">([\s\S]*?)<\/div>/);
    if (oldDetail) {
      const db = oldDetail[1];
      composer = extractInfo_(db, /作曲者?：([^<\n]+)/);
      arranger = extractInfo_(db, /編曲者?：([^<\n]+)/);
      duration = extractInfo_(db, /演奏時間：([^<\n]+)/).replace('(約)', '').trim();
      grade = extractInfo_(db, /グレード：([^<\n]+)/);
      detailFormation = extractInfo_(db, /編成：([^<\n]+)/);
      publisher = extractInfo_(db, /出版社：([^<\n]+)/);
      formRaw = extractInfo_(db, /販売形態：([^<\n]+)/);
    }
  }

  if (!publisher) {
    publisher = extractInfo_(html, /id="spec_attr1">([^<]+)</) || 'ブレーン';
  }

  // 2) 楽器編成を新形式(<section>) → 旧形式(▼楽器編成▼, h3有無どちらも対応) → 詳細欄 の順で取得
  let formation = '';
  const newInst = html.match(/<h2 class="h__itemtitle[^>]*>楽器編成<\/h2>([\s\S]*?)<\/section>/);
  const oldInst = html.match(/ensou_title[^>]*>▼楽器編成▼<\/div>(?:<\/h3>)?[\s\S]*?<div class="main">([\s\S]*?)<\/div>/);
  if (newInst) {
    formation = extractMultiline_(newInst[1]);
  } else if (oldInst) {
    formation = extractMultiline_(oldInst[1]);
  } else {
    formation = detailFormation;
  }

  return {
    title,
    composer,
    arranger,
    publisher,
    salesType: /レンタル/.test(formRaw + rawTitle) ? 'レンタル' : '購入',
    estimatedPrice: price,
    grade,
    duration,
    formation,
    youtubeUrl: ytVideos.length > 0 ? ytVideos[0].url : '',
    _youtubeVideos: ytVideos
  };
}

function scrapeYamaha_(url) {
  const html = fetchHtml_(url, 'UTF-8');
  const title = extractInfo_(html, /<meta property="og:title" content="【?([^"]+?)】?"\s*\/?>/) || extractInfo_(html, /<h1>([\s\S]*?)<\/h1>/);
  const descMatch = html.match(/<span itemprop="description">([\s\S]*?)<\/span>/);
  const desc = descMatch ? descMatch[1] : '';
  const trackMatch = html.match(/<div class="track_table">([\s\S]*?)<\/table>/);
  const track = trackMatch ? trackMatch[1] : '';
  const fm = desc.match(/【(?:楽器)?編成】<br>([\s\S]*?)(?:<br>\s*<br>|<br>\s*※|<\/p>)/);
  const price = extractPrice_(extractInfo_(html, /<meta name="twitter:data1" content="([^"]+)"/));
  const ytVideos = extractAllYouTubeVideos_(html);

  return {
    title,
    composer: extractInfo_(track, /作曲[：:]\s*<a[^>]*>([^<]+)<\/a>/) || extractInfo_(track, /作曲[：:]\s*([^<]+)<br/) || extractInfo_(desc, /●?作曲[：:]\s*([^<]+)<br/),
    arranger: extractInfo_(track, /編曲[：:]\s*<a[^>]*>([^<]+)<\/a>/) || extractInfo_(track, /編曲[：:]\s*([^<]+)<br/) || extractInfo_(desc, /●?編曲[：:]\s*([^<]+)<br/),
    publisher: 'ヤマハミュージック',
    salesType: /レンタル/.test(title) ? 'レンタル' : '購入',
    estimatedPrice: price,
    grade: extractInfo_(desc, /●?(?:難易度|グレード)\s*[：:]\s*([^<]+)<br/),
    duration: extractInfo_(desc, /●?演奏時間\s*[：:]\s*(?:約)?([^<]+)<br/).replace('約', '').trim(),
    formation: fm ? extractMultiline_(fm[1]) : '',
    youtubeUrl: ytVideos.length > 0 ? ytVideos[0].url : '',
    _youtubeVideos: ytVideos
  };
}

function scrapeCafua_(url) {
  const html = fetchHtml_(url, 'EUC-JP');
  let rawTitle = extractInfo_(html, /<div class="p-cart-form__name">([\s\S]*?)<\/div>/) || extractInfo_(html, /<div class="p-product-body__name">([\s\S]*?)<\/div>/);
  const isRental = /レンタル/.test(rawTitle);
  rawTitle = rawTitle.replace(/【[^】]+】/g, '').trim();
  let title = rawTitle, composerOg = '';
  if (rawTitle.includes('（')) {
    const parts = rawTitle.split('（');
    title = parts[0].trim();
    composerOg = parts[1].replace('）', '').trim();
  }
  const descMatch = html.match(/<div class="p-short-description"[^>]*>([\s\S]*?)<\/div>/);
  const descHtml = descMatch ? descMatch[1] : '';
  const descText = extractInfo_(descHtml, /([\s\S]+)/);
  const bodyMatch = html.match(/<div class="p-product-body__description">([\s\S]*?)<\/div>/);
  const body = bodyMatch ? bodyMatch[1] : '';
  let formation = '吹奏楽';
  if (body.includes('【編成】')) {
    const fm = body.match(/【編成】(?:<br\s*\/?>)+([\s\S]*?)(?:(?:<br\s*\/?>\s*){2,}|<div|<p)/);
    if (fm) formation = extractMultiline_(fm[1]);
  }
  const price = extractPrice_(extractInfo_(html, /<meta property="product:price:amount" content="([^"]+)"/));
  const ytVideos = extractAllYouTubeVideos_(html);

  return {
    title,
    composer: extractInfo_(descHtml, /([^<\n]+?)[\s　]*作曲/) || composerOg,
    arranger: '',
    publisher: 'CAFUAレコード',
    salesType: isRental ? 'レンタル' : '購入',
    estimatedPrice: price,
    grade: extractInfo_(descText, /グレード[\s　]*([0-9.]+)/),
    duration: extractInfo_(descText, /演奏時間[\s　]*(?:約)?([0-9:]+)/),
    formation,
    youtubeUrl: ytVideos.length > 0 ? ytVideos[0].url : '',
    _youtubeVideos: ytVideos
  };
}
