import React, { useState, useEffect, useRef, useLayoutEffect } from 'react';
import { createClient } from '@supabase/supabase-js';
import * as XLSX from 'xlsx';
import certBadmintonBg from './assets/cert-badminton-bg.png';
import portalQr from './assets/portal-qr.jpg'; // ポータル（進行状況・対戦表）へのQRコード。リーグ戦表の印刷の右下に載せる

const getEnv = (key) => {
  try { return import.meta.env[key]; } catch (e) { return null; }
};
const supabaseUrl = getEnv('VITE_SUPABASE_URL') || 'YOUR_SUPABASE_URL';
const supabaseKey = getEnv('VITE_SUPABASE_ANON_KEY') || 'YOUR_SUPABASE_ANON_KEY';
const isSupabaseConfigured = supabaseUrl !== 'YOUR_SUPABASE_URL';

const supabaseClient = isSupabaseConfigured ? createClient(supabaseUrl, supabaseKey) : null;

// 本番DB／テストDBの切替。テストDBは同じSupabaseプロジェクト内の「*_test」テーブルを使う。
// 切替はこのブラウザ（localStorage）だけに効き、他の端末や公開サイトの利用者は本番DBのまま。
// 管理者の認証（admin_session・パスワード）は常に本番側のテーブルを使う
const DB_MODE_STORAGE_KEY = 'bts_db_mode';
const TEST_DB_TABLES = ['entries', 'matches', 'settings'];
const TEST_DB_SUFFIX = '_test';
const readIsTestDb = () => {
  try { return localStorage.getItem(DB_MODE_STORAGE_KEY) === 'test'; } catch (e) { return false; }
};
const isTestDb = isSupabaseConfigured && readIsTestDb();
// DBへの書き込み（登録・更新・削除）が失敗したときに画面へ知らせるための仕組み。
// 書き込みの結果を一括で監視するため、各呼び出し箇所でエラーを確認し忘れても、失敗が気づかれないままにならない。
// 通知先（画面側のハンドラ）はアプリ起動時に登録する
let dbWriteErrorHandler = null;
// 書き込みが成功したことの通知先。他の端末へ「更新した」と知らせて、すぐ取り直してもらうために使う
let dbWriteSuccessHandler = null;
// 試合・エントリー・設定への書き込みの状況。pending＝まだ終わっていない書き込み／version＝書き込みを始めた回数。
// DBの状態を確かめる前に自分の書き込みが終わるのを待つためと、書き込みと入れ違いになった古い取得結果を見分けるために使う
const dbWrites = Object.fromEntries(['matches', 'entries', 'settings'].map(table => [table, { pending: new Set(), version: 0 }]));
const beginDbWrite = (table) => {
  const state = dbWrites[table];
  if (!state) return () => {};
  let markDone;
  const pending = new Promise(resolve => { markDone = resolve; });
  state.pending.add(pending);
  state.version += 1;
  return () => { state.pending.delete(pending); markDone(); };
};
const waitForMatchWrites = () => Promise.allSettled([...dbWrites.matches.pending]);
// 取得を始めるときに呼び、結果が届いたときに、返り値の関数を呼ぶ。取得の前後に書き込みがあった（結果が古いおそれがある）ならtrue
const startReadGuard = (table) => {
  const state = dbWrites[table];
  const version = state.version;
  const wasPending = state.pending.size > 0;
  return () => wasPending || state.pending.size > 0 || state.version !== version;
};
const DB_WRITE_METHODS = ['insert', 'update', 'upsert', 'delete'];
const observeDbWrite = (builder, table, method) => {
  const originalThen = builder.then.bind(builder);
  const notify = (error) => {
    if (!dbWriteErrorHandler) return;
    // admin_sessionはログイン処理側で独自に扱う。エントリーIDの重複（23505）は採番のやり直しで解決する想定の失敗
    if (table === 'admin_session') return;
    if (table === 'entries' && method === 'insert' && error && error.code === '23505') return;
    dbWriteErrorHandler({ table, method, code: error && error.code, message: (error && error.message) || '' });
  };
  builder.then = (onFulfilled, onRejected) => {
    const markDone = beginDbWrite(table);
    return originalThen(
      (result) => {
        markDone();
        if (result && result.error) notify(result.error);
        else if (dbWriteSuccessHandler && table !== 'admin_session') dbWriteSuccessHandler(table);
        return onFulfilled ? onFulfilled(result) : result;
      },
      (err) => {
        markDone();
        notify(err);
        if (onRejected) return onRejected(err);
        throw err;
      }
    );
  };
  return builder;
};
const supabase = supabaseClient && {
  from: (table) => {
    const query = supabaseClient.from(isTestDb && TEST_DB_TABLES.includes(table) ? table + TEST_DB_SUFFIX : table);
    const wrapper = { select: (...args) => query.select(...args) };
    DB_WRITE_METHODS.forEach(method => { wrapper[method] = (...args) => observeDbWrite(query[method](...args), table, method); });
    return wrapper;
  }
};
// テストDB用テーブルの作成SQL（Supabaseの SQL Editor で一度だけ実行する）
const TEST_DB_SETUP_SQL = TEST_DB_TABLES.map(t => `CREATE TABLE IF NOT EXISTS ${t}${TEST_DB_SUFFIX} (LIKE ${t} INCLUDING ALL);`).concat([
  'INSERT INTO settings_test SELECT * FROM settings WHERE id = 1 ON CONFLICT DO NOTHING;'
], TEST_DB_TABLES.map(t => `ALTER TABLE ${t}${TEST_DB_SUFFIX} ENABLE ROW LEVEL SECURITY;`), TEST_DB_TABLES.map(t => `CREATE POLICY "allow all" ON ${t}${TEST_DB_SUFFIX} FOR ALL TO anon USING (true) WITH CHECK (true);`), [
  'GRANT ALL ON entries_test, matches_test, settings_test TO anon, authenticated;'
]).join('\n');

// 標準的なシード配置：ブラケットの枠1〜nに入るシード番号（1番と2番は別の半分、3・4番は別の4分の1…）
const standardSeedOrder = (n) => {
  let order = [1, 2];
  while (order.length < n) {
    const size = order.length * 2;
    order = order.flatMap(seed => [seed, size + 1 - seed]);
  }
  return order.slice(0, n);
};
// 2つの枠が、初めて同じ試合で当たる回戦（1=1回戦 … 最終回戦=決勝）
const meetRoundOfSlots = (a, b) => 32 - Math.clz32((a - 1) ^ (b - 1));
// 組ごとの成績を比べる（成績の良い順）。グループによって組数（試合数）が違うため、勝ち数ではなく率で比べる：
// 勝率→1試合あたりの得失点差→1試合あたりの総得点
const performanceOf = (stat) => {
  const played = stat.wins + stat.losses;
  return played > 0
    ? { rate: stat.wins / played, diff: stat.pointDiff / played, points: stat.pointsFor / played }
    : { rate: 0, diff: 0, points: 0 };
};
const comparePerformance = (a, b) => {
  const pa = performanceOf(a), pb = performanceOf(b);
  return pb.rate - pa.rate || pb.diff - pa.diff || pb.points - pa.points;
};

// 各グループ上位2組が進出する決勝トーナメント（5〜8グループ＝16枠）の配置を、予選の成績順に決める。
// groups: [{ key, winnerSeed, runnerSeed }]（winnerSeed＝1位の成績順に基づくシード番号。runnerSeed＝2位の成績順に基づく
// 理想のシード番号。2位がいなければnull）。シード番号が小さい組ほど、1回戦を免除される（相手のいない枠に入る）。
// 1位のシード番号は固定し、2位に割り当てるシード番号を入れ替えて、「同じグループの2組が準決勝より前に当たらない」
// 配置の中で、成績順に最も近いものを選ぶ（同じ条件なら、より後の回戦まで当たらないものを優先する）。
// 返り値：[{ key, rank(0=1位,1=2位), slot }]
const planSeededSlots = (groups, slotCount) => {
  const order = standardSeedOrder(slotCount);
  const slotOfSeed = {};
  order.forEach((seed, idx) => { slotOfSeed[seed] = idx + 1; });
  const semifinalRound = Math.max(1, Math.log2(slotCount) - 1); // 準決勝の回戦番号
  const withRunner = groups.filter(g => g.runnerSeed != null);
  const seedPool = withRunner.map(g => g.runnerSeed).sort((a, b) => a - b);
  let best = null;
  const assigned = new Array(withRunner.length);
  const used = new Array(seedPool.length).fill(false);
  const search = (idx) => {
    if (idx === withRunner.length) {
      let minRound = Infinity;
      let distance = 0;
      withRunner.forEach((g, k) => {
        minRound = Math.min(minRound, meetRoundOfSlots(slotOfSeed[g.winnerSeed], slotOfSeed[assigned[k]]));
        distance += Math.abs(assigned[k] - g.runnerSeed);
      });
      // 準決勝以降なら同等（tier）とし、その中で成績順に近いもの（distance）、次に、より後の回戦まで当たらないものを選ぶ
      const tier = Math.min(minRound, semifinalRound);
      if (!best || tier > best.tier || (tier === best.tier && (distance < best.distance || (distance === best.distance && minRound > best.minRound)))) {
        best = { tier, minRound, distance, seeds: assigned.slice() };
      }
      return;
    }
    for (let p = 0; p < seedPool.length; p++) {
      if (used[p]) continue;
      used[p] = true; assigned[idx] = seedPool[p];
      search(idx + 1);
      used[p] = false;
    }
  };
  search(0);
  const plan = groups.map(g => ({ key: g.key, rank: 0, slot: slotOfSeed[g.winnerSeed] }));
  withRunner.forEach((g, k) => plan.push({ key: g.key, rank: 1, slot: slotOfSeed[best.seeds[k]] }));
  return plan;
};

// 決勝トーナメントの進出条件。値は、各グループから進出する組数（上位N位まで）
const ADVANCEMENT_OPTIONS = [
  { value: 'top1', label: '各グループ 1位のみ進出', perGroup: 1 },
  { value: 'top2', label: '各グループ 2位まで進出（1位・2位）', perGroup: 2 },
  { value: 'top3', label: '各グループ 3位まで進出（1位〜3位）', perGroup: 3 }
];
const ADVANCEMENT_DEFAULT = 'top2';
const normalizeAdvancement = (value) => (ADVANCEMENT_OPTIONS.some(o => o.value === value) ? value : ADVANCEMENT_DEFAULT);
// 決勝トーナメントの枠数の上限（これを超える進出組数は、現在は扱えない）
const TOURNAMENT_MAX_SLOTS = 16;
// 進出条件は、settings.advancementcondition の1列に保存する。部ごとの指定が無いときは、従来どおり
// 'top1'・'top2'・'top3' の文字列のまま。部ごとの指定があるときだけ、JSON文字列（標準の条件と、部ごとの条件）にする
// （古い画面は、JSON文字列を「1位のみ」ではないものとして読み、2位までとして動くだけで、壊れない）
const serializeAdvancement = (config) => {
  const byClass = {};
  Object.entries(config.advancementByClass || {}).forEach(([cls, v]) => {
    if (ADVANCEMENT_OPTIONS.some(o => o.value === v) && (config.classes || []).includes(cls)) byClass[cls] = v;
  });
  const base = normalizeAdvancement(config.advancementCondition);
  return Object.keys(byClass).length === 0 ? base : JSON.stringify({ default: base, byClass });
};
const parseAdvancement = (raw) => {
  const text = String(raw || '').trim();
  if (text.startsWith('{')) {
    try {
      const obj = JSON.parse(text);
      return { advancementCondition: normalizeAdvancement(obj.default), advancementByClass: obj.byClass && typeof obj.byClass === 'object' ? obj.byClass : {} };
    } catch (e) { /* 読み取れない場合は標準の条件にする */ }
  }
  return { advancementCondition: normalizeAdvancement(text), advancementByClass: {} };
};

// その部の進出条件（部ごとの指定があればそれ、無ければ標準の条件）
const advancementOf = (config, cls) => normalizeAdvancement((config.advancementByClass || {})[cls] || config.advancementCondition);
const advancementLabel = (value) => (ADVANCEMENT_OPTIONS.find(o => o.value === value) || { label: value }).label;

// 標準的なシード配置で、各グループ3位まで進出する場合の配置を、予選の成績順に決める。
// teams: [{ key(グループ), rank(0=1位,1=2位,2=3位), seed(成績順に基づく理想のシード番号) }]
// 1位は理想のシード番号のまま固定し、2位・3位の層は、層ごとにシード番号の割り当てを入れ替えて探索する。
// 同じグループの組どうしが当たる最初の回戦が、準決勝以降なら同等とし、その中で成績順に近いものを選ぶ
// （1グループだけの場合など、避けられない場合は、できるだけ後の回戦にする）。返り値：[{ key, rank, slot }]
const planSeededLayers = (teams, slotCount) => {
  const order = standardSeedOrder(slotCount);
  const slotOfSeed = {};
  order.forEach((seed, idx) => { slotOfSeed[seed] = idx + 1; });
  const semifinalRound = Math.max(1, Math.log2(slotCount) - 1);
  const layers = [...new Set(teams.map(t => t.rank))].sort((a, b) => a - b);
  const fixedTeams = teams.filter(t => t.rank === 0);
  const movableLayers = layers.filter(r => r !== 0).map(r => teams.filter(t => t.rank === r));
  const groupKeys = [...new Set(teams.map(t => t.key))];
  const assignment = new Map();
  fixedTeams.forEach(t => assignment.set(t, t.seed));
  let best = null;
  const evaluate = () => {
    let minRound = Infinity;
    let distance = 0;
    groupKeys.forEach(k => {
      const members = teams.filter(t => t.key === k);
      for (let i = 0; i < members.length; i++) {
        for (let j = i + 1; j < members.length; j++) {
          minRound = Math.min(minRound, meetRoundOfSlots(slotOfSeed[assignment.get(members[i])], slotOfSeed[assignment.get(members[j])]));
        }
      }
    });
    teams.forEach(t => { distance += Math.abs(assignment.get(t) - t.seed); });
    const tier = Math.min(minRound, semifinalRound);
    if (!best || tier > best.tier || (tier === best.tier && (distance < best.distance || (distance === best.distance && minRound > best.minRound)))) {
      best = { tier, minRound, distance, snapshot: new Map(assignment) };
    }
  };
  const permuteLayer = (li) => {
    if (li === movableLayers.length) { evaluate(); return; }
    const layerTeams = movableLayers[li];
    const pool = layerTeams.map(t => t.seed).sort((a, b) => a - b);
    const used = new Array(pool.length).fill(false);
    const rec = (idx) => {
      if (idx === layerTeams.length) { permuteLayer(li + 1); return; }
      for (let p = 0; p < pool.length; p++) {
        if (used[p]) continue;
        used[p] = true;
        assignment.set(layerTeams[idx], pool[p]);
        rec(idx + 1);
        used[p] = false;
      }
    };
    rec(0);
  };
  permuteLayer(0);
  return teams.map(t => ({ key: t.key, rank: t.rank, slot: slotOfSeed[best.snapshot.get(t)] }));
};

// 参加者向けの画面で、氏名をそのまま表示しないための伏せ字。名（下の名前）の先頭の1文字を「○」に置き換える
// （例：山田太郎→山田○郎、山田葵→山田○）。姓は、ご本人が自分のエントリーを見分けられるよう、そのまま表示する。
// 姓・名を別々に持っていない古いデータ（氏名1本だけ）は、名の位置が分からないため、最後の1文字を伏せる
const maskNameForPublic = (lastName, firstName, fullName) => {
  if (firstName) {
    const chars = [...String(firstName)];
    chars[0] = '○';
    return `${lastName || ''}${chars.join('')}`;
  }
  const chars = [...String(fullName || '')];
  if (chars.length === 0) return '';
  chars[chars.length - 1] = '○';
  return chars.join('');
};

// 確定した審判（matches.locked_referee）をDBに保存するために必要な列を追加するSQL（Supabaseで一度だけ実行する）
const LOCKED_REFEREE_COLUMN_SQL = [
  'ALTER TABLE IF EXISTS matches ADD COLUMN IF NOT EXISTS locked_referee jsonb;',
  'ALTER TABLE IF EXISTS matches_test ADD COLUMN IF NOT EXISTS locked_referee jsonb;'
].join('\n');
// DBの列が無い（SQL未実行）ことによるエラーかどうかを判定する
const isMissingColumnError = (error, column) => !!error && (error.code === '42703' || error.code === 'PGRST204' || new RegExp(column).test(error.message || ''));

// 「当日の進行状況・対戦表」の閲覧パスワードを保存する列（settings.viewer_password）を追加するSQL。Supabaseで一度だけ実行する
const VIEWER_PASSWORD_COLUMN_SQL = [
  'ALTER TABLE settings ADD COLUMN IF NOT EXISTS viewer_password text;',
  'ALTER TABLE IF EXISTS settings_test ADD COLUMN IF NOT EXISTS viewer_password text;'
].join('\n');
const VIEWER_PASSWORD_MIN_LENGTH = 4;
const VIEWER_UNLOCK_STORAGE_KEY = 'bts_viewer_unlock';
// 全角の英数字なども、半角と同じに扱う（スマホで全角のまま入力されても一致させるため）
const normalizeViewerPassword = (text) => String(text || '').normalize('NFKC').trim();

// 設定（settings）の取得項目。管理者パスワードのハッシュ（admin_password_hash）など、画面で使わない列は
// 含めない（select('*')だと、全来訪者の画面へハッシュまで届いてしまうため）
const SETTINGS_COLUMNS = [
  'id', 'title', 'date', 'timeopen', 'timereception', 'timestart', 'venue', 'entrystartdate', 'deadline',
  'notes', 'announcement', 'contactphone', 'orgname', 'chiefname', 'sealimageurl', 'certtemplate', 'certfont',
  'sponsors', 'classes', 'courts', 'maincourts', 'fees', 'advancementcondition', 'avgmatchduration',
  'lunchbreakstart', 'lunchbreakend', 'adminidletimeoutminutes', 'matchrules'
].join(',');

// 設定の項目。column＝DBの列／keys＝画面で使うときの名前／label＝案内に使う名前
const SETTINGS_FIELDS = [
  { column: 'title', keys: ['title'], label: '大会名' },
  { column: 'date', keys: ['date'], label: '開催日' },
  { column: 'timeopen', keys: ['timeOpen'], label: '開館時間' },
  { column: 'timereception', keys: ['timeReception'], label: '受付開始' },
  { column: 'timestart', keys: ['timeStart'], label: '試合開始' },
  { column: 'venue', keys: ['venue'], label: '会場' },
  { column: 'entrystartdate', keys: ['entryStartDate'], label: 'エントリー受付開始日' },
  { column: 'deadline', keys: ['deadline'], label: '申込締切' },
  { column: 'notes', keys: ['notes'], label: '注意事項' },
  { column: 'announcement', keys: ['announcement'], label: 'お知らせ' },
  { column: 'contactphone', keys: ['contactPhone'], label: '問い合わせ先電話番号' },
  { column: 'orgname', keys: ['orgName'], label: '表彰状の主催者名' },
  { column: 'chiefname', keys: ['chiefName'], label: '表彰状の代表者名' },
  { column: 'sealimageurl', keys: ['sealImageUrl'], label: '印鑑画像' },
  { column: 'certtemplate', keys: ['certTemplate'], label: '表彰状のデザイン' },
  { column: 'certfont', keys: ['certFont'], label: '表彰状の書体' },
  { column: 'sponsors', keys: ['sponsors'], label: '協賛企業' },
  { column: 'classes', keys: ['classes'], label: '出場クラス' },
  { column: 'courts', keys: ['courts'], label: 'コート数' },
  { column: 'maincourts', keys: ['mainCourts'], label: 'クラス別メインコート' },
  { column: 'fees', keys: ['fees'], label: '参加費の区分' },
  { column: 'advancementcondition', keys: ['advancementCondition', 'advancementByClass'], label: '決勝トーナメント進出条件' },
  { column: 'avgmatchduration', keys: ['avgGameDuration'], label: '1ゲームの平均所要時間' },
  { column: 'lunchbreakstart', keys: ['lunchBreakStart'], label: '昼休みの開始' },
  { column: 'lunchbreakend', keys: ['lunchBreakEnd'], label: '昼休みの終了' },
  { column: 'adminidletimeoutminutes', keys: ['adminIdleTimeoutMinutes'], label: '自動ログオフまでの時間' },
  { column: 'matchrules', keys: ['matchRules'], label: '試合ルール' }
];
// 中身が同じなら同じ文字列になるようにする（DBから読むと、項目の並び順が変わることがあるため）
const stableStringify = (value) => JSON.stringify(value, (key, v) => (
  v && typeof v === 'object' && !Array.isArray(v) ? Object.fromEntries(Object.keys(v).sort().map(k => [k, v[k]])) : v
));
const isSameSetting = (a, b, field) => field.keys.every(k => stableStringify(a[k] ?? null) === stableStringify(b[k] ?? null));
const getChangedSettings = (a, b) => SETTINGS_FIELDS.filter(field => !isSameSetting(a, b, field));
// fieldsの項目だけをsourceから取り、残りはbaseのままの設定を返す
const pickSettings = (base, source, fields) => {
  const next = { ...base };
  fields.forEach(field => field.keys.forEach(k => { next[k] = source[k]; }));
  return next;
};
const settingsRowToConfig = (data) => ({
  title: data.title,
  date: data.date,
  timeOpen: data.timeopen,
  timeReception: data.timereception,
  timeStart: data.timestart,
  venue: data.venue,
  entryStartDate: data.entrystartdate || '',
  deadline: data.deadline,
  notes: data.notes,
  announcement: data.announcement || '',
  contactPhone: data.contactphone || '',
  orgName: data.orgname || '紀北町体育協会',
  chiefName: data.chiefname || '',
  sealImageUrl: data.sealimageurl || '',
  certTemplate: data.certtemplate || 'simple',
  certFont: data.certfont || 'gothic',
  sponsors: data.sponsors || [],
  classes: data.classes || ['1部', '2部', '3部', '4部'],
  courts: data.courts || 8,
  mainCourts: data.maincourts || {},
  fees: data.fees || { '一般': 4000, '高校生まで': 2000 },
  ...parseAdvancement(data.advancementcondition),
  avgGameDuration: data.avgmatchduration || 15,
  lunchBreakStart: data.lunchbreakstart || '',
  lunchBreakEnd: data.lunchbreakend || '',
  adminIdleTimeoutMinutes: data.adminidletimeoutminutes ?? DEFAULT_ADMIN_IDLE_TIMEOUT_MINUTES, // 0は「ログオフしない」
  matchRules: data.matchrules || {}
});
const configToSettingsRow = (config) => Object.fromEntries(SETTINGS_FIELDS.map(field => [
  field.column, field.column === 'advancementcondition' ? serializeAdvancement(config) : config[field.keys[0]]
]));

// 参加者向け画面（管理者ログイン前）で取得するエントリーの項目。連絡先・メール・パスワード・参加費区分は
// 参加者向け画面では使わないため含めない（管理者ログイン後だけ全項目を取得する）
const ENTRY_PUBLIC_COLUMNS = [
  'id', 'cls', 'club',
  'p1name', 'p1lastname', 'p1firstname', 'p1lastfurigana', 'p1firstfurigana', 'p1club',
  'p2name', 'p2lastname', 'p2firstname', 'p2lastfurigana', 'p2firstfurigana', 'p2club',
  'checkedin', 'group', 'tournamentposition', 'club_rank', 'tie_rank'
].join(',');
const mapEntryRow = (d) => ({
  id: d.id,
  cls: d.cls,
  contact: d.contact ?? '',
  email: d.email || '',
  club: d.club || '',
  p1Name: d.p1name,
  p1LastName: d.p1lastname || '',
  p1FirstName: d.p1firstname || '',
  p1LastFurigana: d.p1lastfurigana || '',
  p1FirstFurigana: d.p1firstfurigana || '',
  p1Club: d.p1club,
  p1Fee: d.p1fee,
  p2Name: d.p2name,
  p2LastName: d.p2lastname || '',
  p2FirstName: d.p2firstname || '',
  p2LastFurigana: d.p2lastfurigana || '',
  p2FirstFurigana: d.p2firstfurigana || '',
  p2Club: d.p2club,
  p2Fee: d.p2fee,
  feeCategory: d.p1fee || '一般',
  password: d.password ?? '',
  checkedIn: d.checkedin,
  group: d.group,
  tournamentPosition: d.tournamentposition,
  clubRank: d.club_rank,
  tieRank: d.tie_rank ?? null
});

// 管理者パスワード。設定画面で変更するまでは初期パスワードで認証する。
// 変更後はsettings.admin_password_hashにPBKDF2（SHA-256・ソルト付き）のハッシュだけを保存し、
// パスワード自体は保存しない。初期パスワードはソース内に平文で残るため、必ず変更して使うこと
const ADMIN_DEFAULT_PASSWORD = 'admin2026';
const ADMIN_PASSWORD_MIN_LENGTH = 8;
const PBKDF2_ITERATIONS = 100000;
const bytesToB64 = (buf) => btoa(String.fromCharCode(...new Uint8Array(buf)));
const b64ToBytes = (b64) => Uint8Array.from(atob(b64), c => c.charCodeAt(0));
const pbkdf2Bits = async (password, salt, iterations) => {
  const key = await crypto.subtle.importKey('raw', new TextEncoder().encode(password), 'PBKDF2', false, ['deriveBits']);
  return crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt, iterations }, key, 256);
};
const hashAdminPassword = async (password) => {
  const salt = crypto.getRandomValues(new Uint8Array(16));
  const bits = await pbkdf2Bits(password, salt, PBKDF2_ITERATIONS);
  return `pbkdf2$${PBKDF2_ITERATIONS}$${bytesToB64(salt)}$${bytesToB64(bits)}`;
};
// storedHashが空（未設定）なら初期パスワードと比較する
const verifyAdminPassword = async (password, storedHash) => {
  if (!storedHash) return password === ADMIN_DEFAULT_PASSWORD;
  const [scheme, iter, saltB64, hashB64] = storedHash.split('$');
  if (scheme !== 'pbkdf2') return false;
  const bits = new Uint8Array(await pbkdf2Bits(password, b64ToBytes(saltB64), parseInt(iter, 10)));
  const expected = b64ToBytes(hashB64);
  if (bits.length !== expected.length) return false;
  let diff = 0;
  for (let i = 0; i < bits.length; i++) diff |= bits[i] ^ expected[i];
  return diff === 0;
};
// 保存済みハッシュを取得する。列が未作成（SQL未実行）の場合のみ「未設定」として空文字を返し、
// 通信エラー等ではthrowする（エラー時に初期パスワードで通ってしまうのを防ぐ）
// （権限のエラーなども列名を含むことがあるため、列が無いことを示すものだけを対象にする）
const isMissingHashColumnError = (error) => !!error && (error.code === '42703' || error.code === 'PGRST204');
const fetchAdminPasswordHash = async () => {
  if (!isSupabaseConfigured) return '';
  const { data, error } = await supabaseClient.from('settings').select('admin_password_hash').eq('id', 1).maybeSingle();
  if (error) {
    if (isMissingHashColumnError(error)) return '';
    throw error;
  }
  // 設定の行を読めない場合を「未設定」とみなすと、変更済みでも初期パスワードで入れてしまうため、エラーにする
  if (!data) throw new Error('設定の行（id=1）を読み取れません');
  return data.admin_password_hash || '';
};

// 管理者ログインの排他制御・自動ログオフに関する定数
const SETTINGS_RETRY_MS = 5000; // 起動時に大会の設定を読み込めなかったときの、再試行の間隔
const ADMIN_HEARTBEAT_MS = 15000; // ロックを維持するための生存確認間隔
// 参加費の標準の区分。名前の変更・削除はできない（エントリーに区分が未設定の場合の既定値や、金額が見つからない場合の
// 既定の金額の判定に使うため）。ほかの区分（例：親子ペア）は、マスタ設定で追加・削除できる
const FIXED_FEE_CATEGORIES = ['一般', '高校生まで'];
const ADMIN_MAX_SESSIONS = 2; // 同時にログインできる管理者の台数（admin_sessionテーブルの id=1..台数 の行を、1台ずつの枠として使う）
const ADMIN_SESSION_SLOT_IDS = Array.from({ length: ADMIN_MAX_SESSIONS }, (_, i) => i + 1);
const ADMIN_SESSION_SLOT_SQL = `INSERT INTO admin_session (id, token, updated_at) VALUES ${ADMIN_SESSION_SLOT_IDS.slice(1).map(id => `(${id}, NULL, now())`).join(', ')} ON CONFLICT (id) DO NOTHING;`;
const ADMIN_SESSION_STALE_MS = 60000; // この時間ハートビートが途絶えたら「異常終了（クラッシュ等）」とみなしロックを解放可能にする
// トップ画面に表示する大会事務局の連絡先（メール・Instagram）。マスタ設定の項目ではなく固定表示
// 表彰状の全体の印刷（「印刷 / PDF保存」）を、今回の大会ではロックする。解除するときはfalseにする。
// ロックするのは、代わりの印刷（ベース印刷・本印刷）があるバドミントン記念柄だけ
const LOCK_CERT_FULL_PRINT = true;

const CONTACT_EMAIL = 'kihoku.bad.2026.kba@gmail.com';
const CONTACT_INSTAGRAM = 'kihoku_bad_2026_kba';
const DEFAULT_ADMIN_IDLE_TIMEOUT_MINUTES = 10; // 無操作で自動ログオフするまでの時間の既定値（分）。マスタ設定で変更可能

// Excelインポート時、列見出しの表記ゆれ（別の言い回し・全角半角・区切り記号の有無等）を
// 吸収するための別名リスト。normalizeHeaderText()で正規化した上でこの別名（同じく正規化済み）
// のいずれかに一致すれば、その項目の列とみなす（列の並び順は問わない）
const ENTRY_IMPORT_FIELD_ALIASES = {
  cls: ['クラス', 'Class', '種目', '部門', '出場クラス'],
  club: ['所属クラブ', 'クラブ', '所属', 'Club', '所属チーム', 'チーム'],
  clubRank: ['クラブ内順位', '順位', 'クラブ順位', 'クラブ内ランク', 'Rank'],
  p1LastName: ['選手1_姓', '選手1姓', '選手1の姓', '氏名1_姓', '氏名1姓', '姓1', 'Player1LastName', '選手1姓名'],
  p1FirstName: ['選手1_名', '選手1名', '選手1の名', '氏名1_名', '氏名1名', '名1', 'Player1FirstName'],
  p1LastFurigana: ['選手1_姓ふりがな', '選手1姓ふりがな', '姓ふりがな1', 'せい1', 'Player1LastFurigana'],
  p1FirstFurigana: ['選手1_名ふりがな', '選手1名ふりがな', '名ふりがな1', 'めい1', 'Player1FirstFurigana'],
  p2LastName: ['選手2_姓', '選手2姓', '選手2の姓', '氏名2_姓', '氏名2姓', '姓2', 'Player2LastName'],
  p2FirstName: ['選手2_名', '選手2名', '選手2の名', '氏名2_名', '氏名2名', '名2', 'Player2FirstName'],
  p2LastFurigana: ['選手2_姓ふりがな', '選手2姓ふりがな', '姓ふりがな2', 'せい2', 'Player2LastFurigana'],
  p2FirstFurigana: ['選手2_名ふりがな', '選手2名ふりがな', '名ふりがな2', 'めい2', 'Player2FirstFurigana'],
  feeCategory: ['区分', '参加区分', 'Fee', 'Category', '料金区分'],
  contact: ['連絡先', '電話', '電話番号', '携帯', '携帯番号', 'Tel', 'Phone', 'TEL'],
  email: ['メール', 'Email', 'E-mail', 'メールアドレス', 'Mail']
};

// 列見出し比較用の正規化：前後の空白除去・小文字化・全角英数を半角化し、
// 区切りに使われがちな記号（アンダースコア・中黒・スペース・スラッシュ等）を取り除く
const normalizeHeaderText = (s) => String(s ?? '')
  .trim()
  .toLowerCase()
  .replace(/[Ａ-Ｚａ-ｚ０-９]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0))
  .replace(/[_\-\s／/・.]+/g, '');

// アップロードされたExcelの実際の見出し行（headerRow）から、各項目名（ENTRY_IMPORT_FIELD_ALIASESの
// キー）がどの実列に対応するかを判定し、{ 項目名: 実際の見出し文字列 } のマップを返す
const resolveImportColumnMap = (headerRow) => {
  const normalizedHeaders = headerRow.map(h => ({ raw: h, normalized: normalizeHeaderText(h) }));
  const map = {};
  Object.entries(ENTRY_IMPORT_FIELD_ALIASES).forEach(([field, aliases]) => {
    const normalizedAliases = aliases.map(normalizeHeaderText);
    const found = normalizedHeaders.find(h => h.normalized && normalizedAliases.includes(h.normalized));
    if (found) map[field] = found.raw;
  });
  return map;
};

// 「列の対応確認」画面に表示する項目ラベルと、必須項目の一覧。
// ID・パスワード・受付済はシステム側で自動採番・管理する項目のため、インポート項目には
// 含めない（インポートは常に新規追加として扱う。既存エントリーの更新・受付処理は
// それぞれ編集画面・受付処理画面から行う）。
// Excelエクスポートもこの列構成・順序に統一し、インポート・エクスポートの形式を一致させる
const ENTRY_IMPORT_FIELD_LABELS = {
  cls: 'クラス', club: '所属クラブ', clubRank: 'クラブ内順位',
  p1LastName: '選手1_姓', p1FirstName: '選手1_名', p1LastFurigana: '選手1_姓ふりがな', p1FirstFurigana: '選手1_名ふりがな',
  p2LastName: '選手2_姓', p2FirstName: '選手2_名', p2LastFurigana: '選手2_姓ふりがな', p2FirstFurigana: '選手2_名ふりがな',
  feeCategory: '区分', contact: '連絡先', email: 'メール'
};
const ENTRY_IMPORT_REQUIRED_FIELDS = ['cls', 'p1LastName', 'p1FirstName', 'p2LastName', 'p2FirstName'];
const ENTRY_EXCEL_COLUMNS = Object.values(ENTRY_IMPORT_FIELD_LABELS);

// クラス別メインコートの色分け表示に使う配色。クラス数が多い場合は先頭から巡回して使い回す
const CLASS_COURT_COLORS = [
  { name: 'emerald', ring: 'ring-emerald-500', border: 'border-emerald-500', bg: 'bg-emerald-500', soft: 'bg-emerald-500/10', text: 'text-emerald-700', chipBg: 'bg-emerald-100', chipText: 'text-emerald-800' },
  { name: 'sky', ring: 'ring-sky-500', border: 'border-sky-500', bg: 'bg-sky-500', soft: 'bg-sky-500/10', text: 'text-sky-700', chipBg: 'bg-sky-100', chipText: 'text-sky-800' },
  { name: 'amber', ring: 'ring-amber-500', border: 'border-amber-500', bg: 'bg-amber-500', soft: 'bg-amber-500/10', text: 'text-amber-700', chipBg: 'bg-amber-100', chipText: 'text-amber-800' },
  { name: 'violet', ring: 'ring-violet-500', border: 'border-violet-500', bg: 'bg-violet-500', soft: 'bg-violet-500/10', text: 'text-violet-700', chipBg: 'bg-violet-100', chipText: 'text-violet-800' },
  { name: 'rose', ring: 'ring-rose-500', border: 'border-rose-500', bg: 'bg-rose-500', soft: 'bg-rose-500/10', text: 'text-rose-700', chipBg: 'bg-rose-100', chipText: 'text-rose-800' },
  { name: 'teal', ring: 'ring-teal-500', border: 'border-teal-500', bg: 'bg-teal-500', soft: 'bg-teal-500/10', text: 'text-teal-700', chipBg: 'bg-teal-100', chipText: 'text-teal-800' },
];
const getClassCourtColor = (classList, cls) => {
  const idx = Math.max(0, classList.indexOf(cls));
  return CLASS_COURT_COLORS[idx % CLASS_COURT_COLORS.length];
};

// 試合ルール（ゲーム数・ゲーム別点数・デュース・MAX点数）の既定値。
// クラス×ラウンド（予選/決勝）ごとにマスタ設定で上書きできる
const DEFAULT_LEAGUE_MATCH_RULE = { gamesToWin: 1, games: [{ points: 15, maxPoints: 15, deuce: false }] };
const DEFAULT_TOURNAMENT_MATCH_RULE = {
  gamesToWin: 2,
  games: [
    { points: 21, maxPoints: 30, deuce: true },
    { points: 21, maxPoints: 30, deuce: true },
    { points: 21, maxPoints: 30, deuce: true }
  ]
};

function IconUser() { return <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M19 21v-2a4 4 0 0 0-4-4H9a4 4 0 0 0-4 4v2"/><circle cx="12" cy="7" r="4"/></svg>; }
function IconTrophy() { return <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M6 9H4.5a2.5 2.5 0 0 1 0-5H6"/><path d="M18 9h1.5a2.5 2.5 0 0 0 0-5H18"/><path d="M4 22h16"/><path d="M10 14.66V17c0 .55-.47.98-.97 1.21C7.85 18.75 7 20.24 7 22"/><path d="M14 14.66V17c0 .55.47.98.97 1.21C16.15 18.75 17 20.24 17 22"/><path d="M18 2H6v7a6 6 0 0 0 12 0V2Z"/></svg>; }
function IconSettings() { return <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 0 1 0 2.83 2 2 0 0 1-2.83 0l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 0 1-2 2 2 2 0 0 1-2-2v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 0 1-2.83 0 2 2 0 0 1 0-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 0 1-2-2 2 2 0 0 1 2-2h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 0 1 0-2.83 2 2 0 0 1 2.83 0l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 0 1 2-2 2 2 0 0 1 2 2v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 0 1 2.83 0 2 2 0 0 1 0 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 0 1 2 2 2 2 0 0 1-2 2h-.09a1.65 1.65 0 0 0-1.51 1z"/></svg>; }
function IconCheckCircle() { return <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><polyline points="22 4 12 14.01 9 11.01"/></svg>; }
function IconSmartphone() { return <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><rect x="5" y="2" width="14" height="20" rx="2" ry="2"/><line x1="12" y1="18" x2="12.01" y2="18"/></svg>; }
function IconSearch() { return <svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>; }
function IconMail({ size = 16 }) { return <svg xmlns="http://www.w3.org/2000/svg" width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><rect x="2" y="4" width="20" height="16" rx="2"/><path d="m22 7-10 6L2 7"/></svg>; }
function IconInstagram() { return <svg xmlns="http://www.w3.org/2000/svg" width="52" height="52" viewBox="0 0 48 48"><defs><radialGradient id="igGrad" cx="30%" cy="107%" r="150%"><stop offset="0" stopColor="#fdf497"/><stop offset="0.05" stopColor="#fdf497"/><stop offset="0.45" stopColor="#fd5949"/><stop offset="0.6" stopColor="#d6249f"/><stop offset="0.9" stopColor="#285AEB"/></radialGradient></defs><rect x="2" y="2" width="44" height="44" rx="12" fill="url(#igGrad)"/><rect x="10.5" y="10.5" width="27" height="27" rx="8" fill="none" stroke="#fff" strokeWidth="3"/><circle cx="24" cy="24" r="6.5" fill="none" stroke="#fff" strokeWidth="3"/><circle cx="32" cy="16" r="2" fill="#fff"/></svg>; }
function IconPhone() { return <svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07 19.5 19.5 0 0 1-6-6 19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72c.127.96.361 1.903.7 2.81a2 2 0 0 1-.45 2.11L8.09 9.91a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45c.907.339 1.85.573 2.81.7A2 2 0 0 1 22 16.92z"/></svg>; }
function IconMatch() { return <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/></svg>; }
function IconRefresh() { return <svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21.5 2v6h-6"/><path d="M21.34 15.57a10 10 0 1 1-.57-8.38l5.67-5.67"/></svg>; }
function IconUndo() { return <svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><polyline points="9 14 4 9 9 4"/><path d="M20 20v-7a4 4 0 0 0-4-4H4"/></svg>; }
function IconTrash() { return <svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><polyline points="3 6 5 6 21 6"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/><line x1="10" y1="11" x2="10" y2="17"/><line x1="14" y1="11" x2="14" y2="17"/></svg>; }
function IconPlus() { return <svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>; }
function IconClock() { return <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/></svg>; }
function IconDatabase() { return <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><ellipse cx="12" cy="5" rx="9" ry="3"/><path d="M21 12c0 1.66-4 3-9 3s-9-1.34-9-3"/><path d="M3 5v14c0 1.66 4 3 9 3s9-1.34 9-3V5"/></svg>; }

// 出場クラス名（例:「1部ダブルス」「1部D」）を、クラス編集フォームで扱う
// 「クラス名（1部）」＋「シングル/ダブルス」の組に分解する。末尾がどの
// 表記にも一致しない場合は、そのまま全体をクラス名としてダブルス扱いにする
const parseClassSuffix = (str) => {
  if (str.endsWith('ダブルス')) return { base: str.slice(0, -4), type: 'ダブルス' };
  if (str.endsWith('シングルス')) return { base: str.slice(0, -5), type: 'シングルス' };
  if (str.endsWith('D')) return { base: str.slice(0, -1), type: 'ダブルス' };
  if (str.endsWith('S')) return { base: str.slice(0, -1), type: 'シングルス' };
  return { base: str, type: 'ダブルス' };
};

// 市外局番の桁数が分かる固定電話などの区切り（この地域と近隣・主な局番）。長い市外局番を先に調べる
const LANDLINE_PATTERNS = [
  { prefix: /^(0120|0570)/, sizes: [4, 3, 3] },
  { prefix: /^(059[4-9]|073[5-9])/, sizes: [4, 2, 4] },
  { prefix: /^(059|073|052)/, sizes: [3, 3, 4] },
  { prefix: /^(03|06)/, sizes: [2, 4, 4] }
];
const splitDigits = (digits, sizes) => {
  const parts = [];
  let rest = digits;
  sizes.forEach(size => {
    if (rest) parts.push(rest.slice(0, size));
    rest = rest.slice(size);
  });
  return parts.join('-');
};
// 電話番号の入力補助：スマホのテンキー（type="tel"）では機種によって「-」が入力しづらいことがあるため、数字だけ
// 入力すれば自動でハイフンを挿入する。全角の数字・記号は半角にする。既に「-」が含まれていても区切り直すため、
// 貼り付け・部分編集にも対応する
// ・携帯電話・IP電話（050・070・080・090）：入力の途中から 3-4-4桁 に区切る（0800は 4-3-4桁）
// ・固定電話：市外局番の桁数が分かるものだけ、10桁そろったときに区切る。分からないものは、誤った区切りにならないよう、
//   入力されたハイフンのままにする
const formatPhoneNumber = (str) => {
  const text = String(str ?? '').normalize('NFKC').replace(/[‐‑‒–—―−ー]/g, '-').replace(/[^\d-]/g, '');
  const digits = text.replace(/-/g, '');
  if (/^0800/.test(digits)) return splitDigits(digits.slice(0, 11), [4, 3, 4]);
  if (/^0[5789]0/.test(digits)) return splitDigits(digits.slice(0, 11), [3, 4, 4]);
  const pattern = digits.length === 10 ? LANDLINE_PATTERNS.find(p => p.prefix.test(digits)) : null;
  if (pattern) return splitDigits(digits, pattern.sizes);
  return text.slice(0, 13);
};

const formatHHMM = (str) => {
  if (!str) return '08:50';
  const parts = str.split(':');
  if (parts.length < 2) return '08:50';
  return `${parts[0].padStart(2, '0')}:${parts[1].padStart(2, '0')}`;
};

// 「令和8年12月6日(日)」「11月27日(金)」形式の和暦表示文字列と<input type="date">の相互変換
const WEEKDAYS_JP = ['日', '月', '火', '水', '木', '金', '土'];
const REIWA_OFFSET = 2018; // 令和1年 = 西暦2019年

// 日付の文字列を解釈する。和暦「令和8年12月6日」、西暦「2026年12月6日」「2026-12-06」「2026/12/6」、
// 年のない「11月27日(金)」に対応（全角数字も可）。存在しない日付（2月30日など）や読み取れない文字列はnullを返す。
// 年がない場合は、基準日（大会日）の年とみなし、基準日より後になるときは前年とする
// （受付開始日・申込締切は、大会日より前にあるため。大会が1月で締切が12月のときに翌年と誤解しないための補正）
const parseFlexibleDate = (str, referenceDate) => {
  const text = String(str || '').replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0)).trim();
  if (!text) return null;
  const make = (y, m, d) => {
    const date = new Date(y, m - 1, d);
    return (date.getFullYear() === y && date.getMonth() === m - 1 && date.getDate() === d) ? date : null;
  };
  let m = text.match(/令和\s*(\d+|元)\s*年\s*(\d+)\s*月\s*(\d+)\s*日/);
  if (m) return make((m[1] === '元' ? 1 : parseInt(m[1], 10)) + REIWA_OFFSET, parseInt(m[2], 10), parseInt(m[3], 10));
  m = text.match(/(\d{4})\s*年\s*(\d+)\s*月\s*(\d+)\s*日/) || text.match(/(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (m) return make(parseInt(m[1], 10), parseInt(m[2], 10), parseInt(m[3], 10));
  m = text.match(/(\d+)\s*月\s*(\d+)\s*日/);
  if (m) {
    const ref = referenceDate || new Date();
    let date = make(ref.getFullYear(), parseInt(m[1], 10), parseInt(m[2], 10));
    if (date && referenceDate && date > referenceDate) date = make(ref.getFullYear() - 1, parseInt(m[1], 10), parseInt(m[2], 10));
    return date;
  }
  return null;
};

const parseJapaneseFullDate = (str) => parseFlexibleDate(str);

const formatJapaneseFullDate = (date) => {
  if (!date || isNaN(date.getTime())) return '';
  return `令和${date.getFullYear() - REIWA_OFFSET}年${date.getMonth() + 1}月${date.getDate()}日(${WEEKDAYS_JP[date.getDay()]})`;
};

const formatJapaneseMonthDay = (date) => {
  if (!date || isNaN(date.getTime())) return '';
  return `${date.getMonth() + 1}月${date.getDate()}日(${WEEKDAYS_JP[date.getDay()]})`;
};

const dateToInputValue = (date) => {
  if (!date || isNaN(date.getTime())) return '';
  return `${date.getFullYear()}-${(date.getMonth() + 1).toString().padStart(2, '0')}-${date.getDate().toString().padStart(2, '0')}`;
};

const inputValueToDate = (value) => {
  if (!value) return null;
  const [y, m, d] = value.split('-').map(Number);
  const date = new Date(y, m - 1, d);
  return isNaN(date.getTime()) ? null : date;
};

// 大会日・受付開始日・申込締切を日付として解釈する。年のない受付開始日・申込締切は、大会日を基準に年を決める
// （受付開始日は申込締切より前、申込締切は大会日より前）。読み取れない場合はnull
const getEntryPeriod = (config) => {
  const eventDate = parseFlexibleDate(config.date);
  const deadline = parseFlexibleDate(config.deadline, eventDate);
  const start = parseFlexibleDate(config.entryStartDate, deadline || eventDate);
  return { eventDate, start, deadline };
};

// 受付開始日・申込締切の表示用文字列。大会日と同じ年なら「11月27日(金)」、違う年なら年も付ける。読み取れなければ入力のまま
const formatPeriodDate = (str, config) => {
  const { eventDate } = getEntryPeriod(config);
  const date = parseFlexibleDate(str, eventDate);
  if (!date) return str || '';
  return eventDate && date.getFullYear() === eventDate.getFullYear() ? formatJapaneseMonthDay(date) : formatJapaneseFullDate(date);
};

// 日付の設定に問題があれば、管理者への警告文の一覧を返す（問題が無ければ空）。読み取れない日付は、
// 受付期間の制限が効かない（いつでも受付・修正できる）状態になるため、特に注意が必要
const getEntryPeriodWarnings = (config) => {
  const warnings = [];
  const { eventDate, start, deadline } = getEntryPeriod(config);
  if (!eventDate) warnings.push('大会日を日付として読み取れません。');
  if (config.entryStartDate && !start) warnings.push('エントリー受付開始日を日付として読み取れないため、開始日の制限が効きません。日付を選び直してください。');
  if (!deadline) warnings.push(config.deadline ? '申込締切を日付として読み取れないため、受付期間の制限が効かず、期限後も登録内容の修正・取消ができてしまいます。日付を選び直してください。' : '申込締切が未設定のため、受付期間の制限が効きません。');
  if (eventDate && deadline && deadline > eventDate) warnings.push('申込締切が大会日より後になっています。');
  if (start && deadline && start > deadline) warnings.push('エントリー受付開始日が申込締切より後になっています。');
  return warnings;
};

// 現在日時がエントリー受付期間内（受付開始日〜申込締切日の23:59まで）かどうかを判定する
const checkEntryPeriod = (config) => {
  const now = new Date();
  const { start, deadline } = getEntryPeriod(config);
  if (start && now < start) {
    return { ok: false, message: `エントリー受付はまだ開始していません。受付開始日は${formatPeriodDate(config.entryStartDate, config)}です。` };
  }
  if (deadline) {
    const deadlineEnd = new Date(deadline.getFullYear(), deadline.getMonth(), deadline.getDate(), 23, 59, 59, 999);
    if (now > deadlineEnd) {
      return { ok: false, message: `エントリーの受付は終了しました（申込締切: ${formatPeriodDate(config.deadline, config)}）。` };
    }
  }
  return { ok: true };
};

// 申込締切を過ぎているかどうかを判定する（登録内容の修正・取消の受付終了判定に使う）
const isEntryDeadlinePassed = (config) => {
  const { deadline } = getEntryPeriod(config);
  if (!deadline) return false;
  const deadlineEnd = new Date(deadline.getFullYear(), deadline.getMonth(), deadline.getDate(), 23, 59, 59, 999);
  return new Date() > deadlineEnd;
};

const ENTRY_DEADLINE_PASSED_MESSAGE = (config) => `申込締切（${formatPeriodDate(config.deadline, config)}）を過ぎたため、登録内容の修正・取消はできません。内容の変更が必要な場合は、大会本部までご連絡ください。`;

// シミュレーション用：残りの試合を、指定した面数のコートへ順に入れて、すべて終わるまでの時間（分）を求める。
// tasks: [{ duration: 所要時間（分）, needs: [先に終わる必要がある試合], teams: [出場する組のID], depth: 勝ち上がりで後に続く回戦数 }]
// コートが空くたびに、始められる試合（前の試合が終わり、出場する組が試合中でないもの）を入れる。
// 後に長く続く試合と、残りの試合が多い組の試合を優先する。
// options.referees：審判を務められる組 [{ id, cls }]。渡すと、各試合に審判を2組つけ、その試合の間は試合に出られないものとする。
//   審判は、空いている組のうち、同じクラス→他のクラスの順、その中では残りの試合が無い組を優先して選ぶ（空いている組が
//   いなければ、本部スタッフが務めるものとして数えない）
// options.refereeChain：予選の審判を「同じコートで直前に試合をした2組」に固定する。次の試合には、その2組が出ない試合を
//   優先して入れる（その2組が試合に出る場合や、他のコートで試合中の場合は、代わりの組を上の選び方で選ぶ）
function runCourtSchedule(tasks, courtCount, options = {}) {
  if (courtCount < 1) return 0;
  const refereeChain = !!options.refereeChain;
  const refereePool = options.referees || null;
  const state = tasks.map(task => ({ ...task, task, started: false }));
  const done = new Set();
  const busyTeams = new Set();
  const lastTeams = Array.from({ length: courtCount }, () => []); // コートごとの、直前に試合をした組（次の試合の審判）
  let running = [];
  let time = 0;
  while (done.size < tasks.length) {
    for (let court = 0; court < courtCount; court++) {
      if (running.some(r => r.court === court)) continue;
      const referees = refereeChain ? lastTeams[court].filter(id => !busyTeams.has(id)) : [];
      // まだ始めていない試合の時間を、組ごとに合計する
      const load = new Map();
      state.forEach(t => { if (!t.started) (t.teams || []).forEach(id => load.set(id, (load.get(id) || 0) + t.duration)); });
      let best = null;
      let bestKey = null;
      state.forEach(t => {
        if (t.started || !(t.needs || []).every(n => done.has(n)) || (t.teams || []).some(id => busyTeams.has(id))) return;
        const loads = (t.teams || []).map(id => load.get(id) || 0);
        const freeOfReferees = (t.teams || []).some(id => referees.includes(id)) ? 0 : 1;
        const key = [freeOfReferees, (t.depth || 0) * t.duration, Math.max(0, ...loads), loads.reduce((a, b) => a + b, 0), t.duration];
        const diff = bestKey ? key.findIndex((v, i) => v !== bestKey[i]) : -1;
        if (!bestKey || (diff >= 0 && key[diff] > bestKey[diff])) { best = t; bestKey = key; }
      });
      if (!best) continue;
      best.started = true;
      const playing = best.teams || [];
      playing.forEach(id => busyTeams.add(id));
      const refereeIds = referees.filter(id => !playing.includes(id));
      if (refereePool) {
        const free = refereePool
          .filter(r => !busyTeams.has(r.id) && !refereeIds.includes(r.id))
          .sort((a, b) => (a.cls !== best.cls) - (b.cls !== best.cls) || ((load.get(a.id) || 0) > 0) - ((load.get(b.id) || 0) > 0) || a.id.localeCompare(b.id));
        while (refereeIds.length < 2 && free.length > 0) refereeIds.push(free.shift().id);
      }
      refereeIds.forEach(id => busyTeams.add(id));
      running.push({ ...best, court, refereeIds, end: time + best.duration });
    }
    if (running.length === 0) break;
    time = Math.min(...running.map(t => t.end));
    running.filter(t => t.end <= time + 1e-9).forEach(t => {
      done.add(t.task);
      (t.teams || []).forEach(id => busyTeams.delete(id));
      t.refereeIds.forEach(id => busyTeams.delete(id));
      lastTeams[t.court] = t.teams || [];
    });
    running = running.filter(t => t.end > time + 1e-9);
  }
  return time;
}

// 勝ち抜き戦の残りの試合を作る。次の回戦の試合は、その組み合わせを決める2試合が終わるまで始められない。
// list: [{ teamCount: 出場組数, completed: 終わった試合数（3位決定戦を除く）, thirdPlacePending: 未実施の3位決定戦があるか,
//          duration: 1試合の所要時間（分） }]
// options.partnerReferees：1回戦の審判は、2試合ずつ組になった相方の1回戦の2組が務めるため、相方どうしは同時に試合できない
// （2回戦以降の審判は、もう試合の無い敗退した組が務めるため、試合の進み方には影響しない）
function buildTournamentTasks(list, options = {}) {
  const tasks = [];
  list.forEach(({ teamCount, completed, thirdPlacePending, duration }, classIndex) => {
    if (teamCount < 2) return;
    let size = 2;
    while (size < teamCount) size *= 2;
    // 回戦ごとの試合を作る。1回戦は不戦勝の枠を除いた試合数、2回戦以降は枠数の半分ずつ
    const levels = [];
    const levelCount = Math.log2(size);
    for (let level = 0; level < levelCount; level++) {
      const matchCount = level === 0 ? teamCount - size / 2 : size / Math.pow(2, level + 1);
      levels.push(Array.from({ length: matchCount }, () => ({ duration, needs: [], depth: levelCount - level })));
    }
    for (let level = 1; level < levelCount; level++) {
      levels[level - 1].forEach((match, i) => {
        // 1回戦の試合は、不戦勝の組と当たるよう、2回戦の試合へ均等に割り振る
        const next = level === 1 ? i % levels[1].length : Math.floor(i / 2);
        levels[level][next].needs.push(match);
      });
    }
    if (options.partnerReferees) {
      for (let i = 0; i + 1 < levels[0].length; i += 2) {
        const pairKey = `1回戦-${classIndex}-${i}`;
        levels[0][i].teams = [pairKey];
        levels[0][i + 1].teams = [pairKey];
      }
    }
    const classTasks = levels.flat();
    if (thirdPlacePending && levelCount >= 2) classTasks.push({ duration, needs: [...levels[levelCount - 2]], depth: 1 });
    // 終わった試合（手前の回戦から順）は取り除き、残った試合の「先に必要な試合」からも外す
    const finished = new Set(levels.flat().slice(0, completed));
    classTasks.forEach(task => {
      if (finished.has(task)) return;
      task.needs = task.needs.filter(n => !finished.has(n));
      tasks.push(task);
    });
  });
  return tasks;
}

// 決勝トーナメントの試合結果を確定・修正・取り消すときの、組の枠と、後の対戦カードの変更内容を求める。
// 試合ID（T-クラス名-枠A-枠B）の枠を基準にするため、同じ結果を何度保存しても、勝者が余分に進まない。
// previousResult＝変更前の確定結果（未確定ならnull）／nextResult＝変更後の結果（取り消すならnull）
// positionOf＝組の現在の枠を返す関数（以前の保存で、勝ち上がりだけが失敗していないかを調べるために使う）
// 返り値：blockedBy＝後の試合が進行しているため変更できない場合の、その試合／positions＝組の枠の変更／
// removeMatchIds＝削除する対戦カード／teamChanges＝出場組を入れ替える対戦カード
function planTournamentResultChange({ match, matches, slotCount, previousResult, nextResult, positionOf }) {
  const plan = { blockedBy: null, positions: [], removeMatchIds: [], teamChanges: [] };
  // 3位決定戦は勝ち上がり先が無いため、枠も対戦カードも変わらない
  if (!match || match.matchType !== 'tournament' || match.id === `T3-${match.cls}`) return plan;
  const found = String(match.id).match(/-(\d+)-(\d+)$/);
  if (!found) return plan;
  const slotA = Number(found[1]);
  const slotB = Number(found[2]);
  const levelOf = (slot) => Math.floor(slot / 100);
  const indexOf = (slot) => slot - levelOf(slot) * 100 - 1;
  const nextSlotOf = (slot) => (levelOf(slot) + 1) * 100 + Math.floor(indexOf(slot) / 2) + 1;
  const totalLevels = Math.log2(slotCount);
  const level = levelOf(slotA);
  const same = (a, b) => a != null && b != null && String(a) === String(b);
  const previousWinner = previousResult ? previousResult.winnerId : null;
  const newWinner = nextResult ? nextResult.winnerId : null;
  if (previousWinner == null && newWinner == null) return plan;
  // 勝者の進む枠（決勝は次の枠が無いため、自分の枠のまま）
  const winnerSlot = (winnerId) => (level + 1 < totalLevels ? nextSlotOf(slotA) : (same(winnerId, match.team1Id) ? slotA : slotB));
  if (same(previousWinner, newWinner)) {
    // 勝者が変わらない修正（点数だけの修正など）は、何も変えない。ただし、以前の保存が途中で失敗して、
    // 組の枠や後の対戦カードが結果と食い違っている場合は、結果に合わせて直す
    if (positionOf) {
      const loserId = same(newWinner, match.team1Id) ? match.team2Id : match.team1Id;
      const has = (m, id) => same(m.team1Id, id) || same(m.team2Id, id);
      const isStarted = (m) => m.status !== 'waiting' || m.courtNumber != null;
      const levelOfMatch = (m) => { const part = String(m.id).match(/-(\d+)-(\d+)$/); return part ? levelOf(Number(part[1])) : -1; };
      const classCards = matches.filter(m => m.cls === match.cls && m.matchType === 'tournament' && m.id !== match.id);
      const laterCards = classCards.filter(m => m.id !== `T3-${match.cls}` && levelOfMatch(m) > level);
      // 出場組が逆になっている、後の対戦カード（次の回戦に敗者がいる／準決勝なら、3位決定戦に勝者がいる）
      const wrongNext = laterCards.find(m => levelOfMatch(m) === level + 1 && has(m, loserId) && !has(m, newWinner));
      const wrongThird = level === totalLevels - 2
        ? classCards.find(m => m.id === `T3-${match.cls}` && has(m, newWinner) && !has(m, loserId))
        : undefined;
      const wrongStarted = [wrongNext, wrongThird].find(m => m && isStarted(m));
      if (wrongStarted) return { ...plan, blockedBy: wrongStarted };
      const change = (m, fromId, toId) => ({
        matchId: m.id,
        team1Id: same(m.team1Id, fromId) ? toId : m.team1Id,
        team2Id: same(m.team2Id, fromId) ? toId : m.team2Id
      });
      if (wrongNext) plan.teamChanges.push(change(wrongNext, loserId, newWinner));
      if (wrongThird) plan.teamChanges.push(change(wrongThird, newWinner, loserId));
      // 勝者がこの試合の枠に残っている、または枠が無いのに後の試合に出ていない（決勝の勝者は、自分の枠にいるのが正しい）
      const winnerPosition = positionOf(newWinner);
      const isWinnerBehind = level + 1 >= totalLevels
        ? winnerPosition !== winnerSlot(newWinner)
        : winnerPosition === slotA || winnerPosition === slotB ||
          (winnerPosition == null && !laterCards.some(m => has(m, newWinner) && m.status === 'completed'));
      if (isWinnerBehind) plan.positions.push({ id: newWinner, position: winnerSlot(newWinner) });
      if (positionOf(loserId) != null) plan.positions.push({ id: loserId, position: null });
    }
    return plan;
  }

  if (previousWinner == null) {
    const loserId = same(newWinner, match.team1Id) ? match.team2Id : match.team1Id;
    plan.positions = [{ id: newWinner, position: winnerSlot(newWinner) }, { id: loserId, position: null }];
    return plan;
  }

  // 確定済みの勝敗を変える・取り消す場合は、この試合の組が出ている後の対戦カード（準決勝は3位決定戦も）を調べる
  const includes = (m, id) => same(m.team1Id, id) || same(m.team2Id, id);
  const includesOwnTeam = (m) => includes(m, match.team1Id) || includes(m, match.team2Id);
  const downstream = [];
  for (let slot = nextSlotOf(slotA); levelOf(slot) < totalLevels; slot = nextSlotOf(slot)) {
    const sibling = levelOf(slot) * 100 + (indexOf(slot) % 2 === 0 ? indexOf(slot) + 2 : indexOf(slot));
    const matchId = `T-${match.cls}-${Math.min(slot, sibling)}-${Math.max(slot, sibling)}`;
    const next = matches.find(m => m.id === matchId);
    if (next && includesOwnTeam(next)) downstream.push({ slot, match: next });
  }
  const thirdPlace = level === totalLevels - 2
    ? matches.find(m => m.id === `T3-${match.cls}` && includesOwnTeam(m))
    : undefined;
  const affected = [...downstream.map(d => d.match), ...(thirdPlace ? [thirdPlace] : [])];
  const started = affected.find(m => m.status !== 'waiting' || m.courtNumber != null);
  if (started) return { ...plan, blockedBy: started };

  if (newWinner == null) {
    // 取り消し：2組をこの試合の枠へ戻し、勝敗をもとに作った後の対戦カードは削除する
    plan.removeMatchIds = affected.map(m => m.id);
    plan.positions = [{ id: match.team1Id, position: slotA }, { id: match.team2Id, position: slotB }];
    return plan;
  }

  // 勝者の入れ替え：後の対戦カードは試合番号を変えずに、出場組だけを入れ替える
  const swap = (m, fromId, toId) => ({
    matchId: m.id,
    team1Id: same(m.team1Id, fromId) ? toId : m.team1Id,
    team2Id: same(m.team2Id, fromId) ? toId : m.team2Id
  });
  downstream.forEach(d => plan.teamChanges.push(swap(d.match, previousWinner, newWinner)));
  if (thirdPlace) plan.teamChanges.push(swap(thirdPlace, newWinner, previousWinner));
  plan.positions = [
    { id: previousWinner, position: null },
    { id: newWinner, position: downstream.length > 0 ? downstream[0].slot : winnerSlot(newWinner) }
  ];
  return plan;
}

// 出場クラスの設定を保存するときに、改名とみなす組み合わせ［旧名, 新名］を求める。
// 同じ並び順の項目のうち、旧名が新しい一覧に無く、新名が元の一覧に無いものだけを改名とする。
// クラスが減った場合は並び順がずれるため、改名とはみなさない
function planClassRename(oldClasses, newClasses) {
  if (newClasses.length < oldClasses.length) return [];
  return oldClasses
    .map((oldName, i) => [oldName, newClasses[i]])
    .filter(([oldName, newName]) => newName && newName !== oldName && !newClasses.includes(oldName) && !oldClasses.includes(newName));
}

// 数値の入力欄。そのまま使える値（isValid）は入力した時点で反映し、使えない値の補正は、欄を離れたとき（またはEnter）に行う。
// 1文字ごとに補正すると、「25」と打つ途中の「2」が最小値に補正され、続きの「5」が付いて「215」になってしまう
function NumberDraftInput({ value, onCommit, isValid, min = 1, ...props }) {
  const [draft, setDraft] = useState(null); // 入力中の文字（入力中でなければnull）
  const commit = () => {
    if (draft === null) return;
    const n = parseInt(draft, 10);
    setDraft(null);
    // 空欄など数値でない場合は、元の値に戻す
    if (Number.isFinite(n)) onCommit(Math.max(min, n));
  };
  return (
    <input
      type="number"
      min={min}
      step="1"
      {...props}
      value={draft === null ? value : draft}
      onChange={e => {
        setDraft(e.target.value);
        const n = parseInt(e.target.value, 10);
        // 欄を離れずに「設定を保存」を押しても（タブレットなど）、入力した値が保存されるようにする
        if (Number.isFinite(n) && n >= min && isValid(n)) onCommit(n);
      }}
      onBlur={commit}
      onKeyDown={e => { if (e.key === 'Enter') e.currentTarget.blur(); }}
      onFocus={e => e.target.select()}
    />
  );
}

// 日付の入力欄。年を手入力している途中（「0002年」「0202年」など）の値は反映せず、年がそろってから反映する。
// 途中の値を反映すると「令和-1816年」のような日付になり、入力欄も空に戻ってしまう
const MIN_INPUT_YEAR = 2019; // 令和元年
const MAX_INPUT_YEAR = 2100;
function DateDraftInput({ value, onCommit, ...props }) {
  const [draft, setDraft] = useState(null); // 入力中の値（入力中でなければnull）
  return (
    <input
      type="date"
      {...props}
      value={draft === null ? value : draft}
      onChange={e => {
        const next = e.target.value;
        setDraft(next);
        const year = parseInt(next.slice(0, next.indexOf('-')), 10);
        if (next === '') {
          // 日付を消したとき。入力の途中（年・月・日がそろっていない）で空になった場合は、まだ反映しない
          if (!e.target.validity.badInput) onCommit('');
        } else if (year >= MIN_INPUT_YEAR && year <= MAX_INPUT_YEAR) {
          onCommit(next);
        }
      }}
      onBlur={() => setDraft(null)}
    />
  );
}

export default function App() {
  const [currentTab, setCurrentTab] = useState('home'); 
  const [dashTab, setDashTab] = useState('matches');
  const [adminTab, setAdminTab] = useState('settings');
  const [selectedClass, setSelectedClass] = useState('4部');
  const [dialog, setDialog] = useState(null);
  const [callAnnouncement, setCallAnnouncement] = useState(null); // コールボタン押下時のアナウンス文言ダイアログ { match, courtNum }
  const [loading, setLoading] = useState(true);
  // 起動時に大会の設定を読み込めず、再試行している。読み込めるまでは、初期値のまま操作・保存されないよう画面を開かない
  const [settingsLoadFailed, setSettingsLoadFailed] = useState(false);

  const [config, setConfig] = useState({
    title: '2026年 紀北町体育協会長杯 バドミントン大会',
    date: '令和8年12月6日(日)',
    timeOpen: '8:00',
    timeReception: '8:15',
    timeStart: '8:50',
    venue: '紀北町東長島スポーツ公園体育館',
    entryStartDate: '',
    deadline: '11月27日(金)',
    notes: '参加者は当日の8時40分までに受付を済ませる。当日ゴミは各自持ち帰り。昼食等は各自持参。',
    announcement: '',
    contactPhone: '',
    orgName: '紀北町体育協会',
    chiefName: '',
    sealImageUrl: '',
    certTemplate: 'simple',
    certFont: 'gothic',
    sponsors: [],
    classes: ['1部', '2部', '3部', '4部'],
    courts: 8,
    mainCourts: {}, // { [クラス名]: [コート番号, ...] }。クラス間でコート番号が重複しないように運用する「原則の担当コート」（強制ではなく表示上のガイド）
    fees: { '一般': 4000, '高校生まで': 2000 },
    advancementCondition: 'top2',
    advancementByClass: {}, // 部ごとの進出条件（{ [クラス名]: 'top1' | 'top2' | 'top3' }）。指定が無い部は、advancementConditionに従う
    avgGameDuration: 15, // 1ゲームの平均所要時間（分）。DBの列名は avgmatchduration
    lunchBreakStart: '',
    lunchBreakEnd: '',
    adminIdleTimeoutMinutes: DEFAULT_ADMIN_IDLE_TIMEOUT_MINUTES,
    matchRules: {} // { [クラス名]: { league: {gamesToWin, games:[{points,maxPoints,deuce}]}, tournament: {...} } }。未設定のクラス/ラウンドは既定値を使用
  });
  // 設定画面で編集中の値。configは保存済みの（実際に効いている）設定で、編集中の値は「設定を保存」するまで効かせない
  const [settingsDraft, setSettingsDraft] = useState(config);
  const settingsDraftRef = useRef(settingsDraft); // 定期取得など、古い画面の処理からも最新の編集中の値を読めるようにする
  settingsDraftRef.current = settingsDraft;
  const settingsBaseRef = useRef(null); // 編集を始めたときの（読み込んだ時点の）設定。これと違う項目が「編集中」
  // 出場クラスは「クラス名（例:1部）」＋「シングル/ダブルス」の行の並びとして編集する。
  // 実データ（config.classes）は従来通り「1部ダブルス」のような結合済み文字列の配列のまま
  // 保持し、この行データは編集フォーム専用の表示用ステートとして別途持つ
  const [classRows, setClassRows] = useState(config.classes.map(parseClassSuffix));
  // クラス編集行（base名＋シングル/ダブルス）が変わるたびに、実データである
  // config.classes（「1部ダブルス」のような結合済み文字列の配列）を作り直す
  const applyClassRows = (rows) => {
    setClassRows(rows);
    setSettingsDraft(prev => ({ ...prev, classes: rows.map(r => `${r.base.trim()}${r.type}`) }));
  };
  const updateClassRow = (idx, field, value) => {
    applyClassRows(classRows.map((r, i) => i === idx ? { ...r, [field]: value } : r));
  };
  const addClassRow = () => {
    applyClassRows([...classRows, { base: '', type: 'ダブルス' }]);
  };
  const removeClassRow = (idx) => {
    applyClassRows(classRows.filter((_, i) => i !== idx));
  };

  // クラス別メインコート：あるコートを1クラスのチェックボックスでON/OFFする。
  // 「クラス間でコートが重複しない」運用を保つため、ONにした際は他クラスの
  // 同じコート番号を自動的に外す（チェックボックスの表示だけで排他制御する）
  const toggleMainCourt = (cls, courtNum) => {
    setSettingsDraft(prev => {
      const mainCourts = { ...(prev.mainCourts || {}) };
      Object.keys(mainCourts).forEach(c => {
        if (c !== cls) mainCourts[c] = (mainCourts[c] || []).filter(n => n !== courtNum);
      });
      const current = mainCourts[cls] || [];
      mainCourts[cls] = current.includes(courtNum)
        ? current.filter(n => n !== courtNum)
        : [...current, courtNum].sort((a, b) => a - b);
      return { ...prev, mainCourts };
    });
  };

  // 各クラスの受付組数に比例して、コートを大まかに自動配分する（あくまで初期値の目安で、後から手動調整できる）
  const autoAssignMainCourts = () => {
    const classes = settingsDraft.classes;
    const totalCourts = settingsDraft.courts;
    if (classes.length === 0 || totalCourts < 1) return;
    const counts = classes.map(cls => entries.filter(e => e.cls === cls).length || 1);
    const total = counts.reduce((a, b) => a + b, 0);
    let allocations = counts.map(c => Math.floor((c / total) * totalCourts));
    let assigned = allocations.reduce((a, b) => a + b, 0);
    const orderDesc = counts.map((_, i) => i).sort((a, b) => counts[b] - counts[a]);
    let oi = 0;
    while (assigned < totalCourts) { allocations[orderDesc[oi % orderDesc.length]]++; assigned++; oi++; }
    while (assigned > totalCourts) {
      const shrinkIdx = [...orderDesc].reverse().find(i => allocations[i] > 0);
      if (shrinkIdx === undefined) break;
      allocations[shrinkIdx]--; assigned--;
    }
    let courtNum = 1;
    const mainCourts = {};
    classes.forEach((cls, i) => {
      mainCourts[cls] = [];
      for (let k = 0; k < allocations[i] && courtNum <= totalCourts; k++) { mainCourts[cls].push(courtNum); courtNum++; }
    });
    setSettingsDraft(prev => ({ ...prev, mainCourts }));
  };
  // 協賛企業のカンマ区切り入力欄は、config側の配列（split/trim/filter済み）を
  // そのままvalueに戻すと、入力途中の半角カンマや末尾の空要素が確定前に消えてしまい
  // 入力しづらくなるため、入力中の生のテキストを別途保持しておく
  const [sponsorsText, setSponsorsText] = useState(config.sponsors.join(','));

  const [entries, setEntries] = useState([]);
  const [matches, setMatches] = useState([]);
  const [isAdminLoggedIn, setIsAdminLoggedIn] = useState(false);
  const [adminPassword, setAdminPassword] = useState('');
  const adminSessionTokenRef = useRef(null); // このタブが保持している管理者セッションのロックトークン
  const adminSessionSlotRef = useRef(null); // このタブが使っている管理者セッションの枠（admin_sessionの行id）
  const adminLastActivityRef = useRef(Date.now()); // 自動ログオフ判定用の最終操作時刻
  const adminLoggedInRef = useRef(false); // fetchEntriesが全項目／公開項目のどちらを取得するか判定するための参照（定期取得のクロージャから最新値を読むためref）
  const wasAdminLoggedInRef = useRef(false);
  const entriesFullRef = useRef(false); // 画面のエントリーに、連絡先・パスワードなどの全項目が含まれているか（ログイン直後の取得に失敗すると含まれない）
  const matchesFetchSeqRef = useRef(0); // 試合取得の追い越し防止
  const refetchTimersRef = useRef({}); // 古いおそれがある取得結果を捨てたときの、取り直しの予約
  const emptyReadCountRef = useRef({ entries: 0, matches: 0 }); // 続けて0件が返ってきた回数（全件削除と、一時的な不調を見分けるため）
  const entriesRef = useRef([]);
  const entriesFetchSeqRef = useRef(0); // エントリー取得の追い越し防止（古い取得結果で新しい結果を上書きしない）
  const presenceChannelRef = useRef(null); // アクセス中の端末数を数えるRealtime Presenceのチャンネル
  // 「当日の進行状況・対戦表」の閲覧パスワード
  const [dashboardAccess, setDashboardAccess] = useState('checking'); // 参加者側：'checking'｜'locked'（入力が必要）｜'open'
  const [viewerPasswordInput, setViewerPasswordInput] = useState(''); // 参加者側：入力中のパスワード
  const [viewerPasswordError, setViewerPasswordError] = useState('');
  const [viewerPasswordCurrent, setViewerPasswordCurrent] = useState(null); // 管理者側：現在のパスワード（null＝未取得、''＝未設定）
  const [viewerPasswordNew, setViewerPasswordNew] = useState(''); // 管理者側：設定する新しいパスワード
  const [viewerPasswordShown, setViewerPasswordShown] = useState(false);
  const [newFeeName, setNewFeeName] = useState(''); // マスタ設定：追加する参加費の区分名
  const [newFeePrice, setNewFeePrice] = useState(''); // マスタ設定：追加する参加費の金額
  const [dbWriteError, setDbWriteError] = useState(null); // 直近のDB書き込み失敗（画面上部に警告を表示する）
  const [connectionLost, setConnectionLost] = useState(false); // 定期取得が続けて失敗している（サーバーと通信できない）
  const readFailureCountRef = useRef(0);
  const lastResyncRef = useRef(0);
  const lockedSyncRef = useRef({}); // 試合ID → DBと同期済みの確定審判（JSON文字列）。差分だけを書き込むために保持する
  const movingMatchIdsRef = useRef(new Map()); // コートへ置けるかを確かめている途中の試合ID → 件数（その間は、確定審判を書き込まない）
  const lockedColumnRef = useRef(false); // DBに確定審判の列があることを、取得したデータで確認できたか
  // 試合を待機に戻すときに、一緒に消す記録。別々に書き込むと、片方だけ失敗したときや、他の端末が試合中にした直後に残るため、
  // 待機に戻す書き込みと同時に消す（列が無いDBでは、書き込み全体が失敗しないよう確定審判は含めない）
  const getWaitingClearColumns = () => ({ in_progress_at: null, manual_referee: null, ...(lockedColumnRef.current ? { locked_referee: null } : {}) });
  const lockedSyncDisabledRef = useRef(false); // DBに保存用の列が無い場合に書き込みを止める
  const matchesRef = useRef([]);
  const broadcastTablesRef = useRef(new Set()); // 他の端末へ「更新した」と知らせる予定のテーブル
  const broadcastTimerRef = useRef(null);
  const pollTickRef = useRef(0);
  const [onlineCount, setOnlineCount] = useState(null); // アクセス中の端末数（接続できていない間はnull）
  const [onlineAdminCount, setOnlineAdminCount] = useState(0);
  const entryImportFileInputRef = useRef(null); // エントリー管理のExcelインポート用（非表示のfile input）
  const [drawClass, setDrawClass] = useState('4部');
  const [drawType, setDrawType] = useState('league');
  const [certTestClass, setCertTestClass] = useState(''); // 表彰状テスト（決勝結果ダミー作成）で対象にするクラス
  // ドロー編成（予選リーグ）で、グループ列を何番目まで表示するか（クラス別）。未設定時はA〜Cを表示。
  // 「＋グループを追加」で増やし、末尾の空グループの「✕」で減らせる（組が入っているグループより手前には減らせない）
  const [visibleEmptyGroupCount, setVisibleEmptyGroupCount] = useState({});
  const [entryForm, setEntryForm] = useState({ club: '', p1Name: '', p1LastName: '', p1FirstName: '', p1LastFurigana: '', p1FirstFurigana: '', p1Club: '', p2Name: '', p2LastName: '', p2FirstName: '', p2LastFurigana: '', p2FirstFurigana: '', p2Club: '', feeCategory: '一般', cls: '4部', contact: '', email: '', clubRank: '' });
  // ふりがな欄（姓・名それぞれ）をユーザーが直接編集したら、以後は自動補完で上書きしない
  const furiganaDirtyRef = useRef({ p1LastName: false, p1FirstName: false, p2LastName: false, p2FirstName: false });
  // IME変換中は変換確定後の文字列（漢字）ではなく、変換前のひらがな読みを捕まえておく必要があるため、
  // compositionupdate中の「まだひらがなのみ」の状態を随時保持しておくバッファ
  const compositionReadingRef = useRef({ p1LastName: '', p1FirstName: '', p2LastName: '', p2FirstName: '' });
  const [editLogin, setEditLogin] = useState({ id: '', password: '' });
  const [editMode, setEditMode] = useState(false);
  // エントリー確認（名前・所属の曖昧検索）用
  const [entrySearchName, setEntrySearchName] = useState('');
  const [entrySearchClub, setEntrySearchClub] = useState('');
  const [currentEditId, setCurrentEditId] = useState(null);

  const [receptionClassFilter, setReceptionClassFilter] = useState('all');
  const [receptionSearchQuery, setReceptionSearchQuery] = useState('');
  const [receptionUncheckedOnly, setReceptionUncheckedOnly] = useState(false); // 受付処理：未受付の組だけを表示する
  // 受付処理画面を開いた時点の受付状態を固定しておき、その後チェックを入れても
  // 表示順が変動しないようにする（画面を離れて再度開いた時にだけ並び順を更新する）
  const [receptionSortSnapshot, setReceptionSortSnapshot] = useState({});
  const [scoreModal, setScoreModal] = useState(null);
  const [paperScoreMode, setPaperScoreMode] = useState(false); // ドロー編成（予選リーグ）：紙の記録からスコアを入力する表を表示する
  const [printMatchId, setPrintMatchId] = useState(null); // スコアシート印刷対象の試合ID
  const [certPrintMode, setCertPrintMode] = useState(null); // 表彰状の印刷中の種類：'all'（全体）／'base'（クラス名・入賞名・選手名・所属名を抜いたベース）／'overlay'（抜いた項目だけ）／'custom'（個別に選んで印刷）。nullは印刷していない
  // 表彰状の「個別印刷」：クラス・順位・組を選び、名前等を手で直して1件だけ印刷する。
  // 印刷の種類（layout）は 'overlay'（名前等のみ）／'all'（全体）。画面を閉じても入力内容は残す
  const [customCertOpen, setCustomCertOpen] = useState(false);
  // cls＝組を選ぶためのクラス／clsLabel＝表彰状に印刷するクラス名（手で直せる）
  const [customCert, setCustomCert] = useState({ cls: '', clsLabel: '', rankLabel: '優勝', teamId: '', p1Name: '', p2Name: '', club: '', copies: 2, layout: 'overlay' });
  const [printBlankSheetCount, setPrintBlankSheetCount] = useState(null); // 白紙スコアシートの印刷トリガー（1件固定）。nullは非表示
  const [printDrawSheet, setPrintDrawSheet] = useState(null); // リーグ戦表／トーナメント表のA4印刷対象 { type: 'league'|'tournament', cls }。nullは非表示

  const [testGenCounts, setTestGenCounts] = useState({});

  const [simCurrentTime, setSimCurrentTime] = useState('08:50'); // 基準時間の手動の値（初期値は試合開始時刻。入力で変更する）
  const [simTimeMode, setSimTimeMode] = useState('manual'); // 基準時間の決め方：'manual'（手動）／'auto'（現在の時刻に自動で更新）
  const [simAutoTime, setSimAutoTime] = useState('08:50'); // 自動の場合の基準時間（現在の時刻）
  // シミュレーションで、1ゲームの時間を実績からの計算値に置き換えている場合の値（nullはマスタの設定値を使う）
  const [simCalculatedGame, setSimCalculatedGame] = useState(null); // { minutes, matchCount, gameCount }
  const [simLeagueRefereeFixed, setSimLeagueRefereeFixed] = useState(false); // シミュレーション：予選の審判を直前の試合の2組に固定して計算する
  // シミュレーション：予選を別会場で行う部（その部の予選は、この会場のコートを使わないものとして計算する）。
  // 大会ごとに決まる条件なので、画面を開き直しても残るよう、このブラウザに保存する
  const [simOffsiteLeagueClasses, setSimOffsiteLeagueClasses] = useState(() => {
    try { const v = JSON.parse(localStorage.getItem('bts_sim_offsite_league') || '[]'); return Array.isArray(v) ? v : []; } catch (e) { return []; }
  });
  const toggleSimOffsiteLeagueClass = (cls, checked) => {
    setSimOffsiteLeagueClasses(prev => {
      const next = checked ? [...new Set([...prev, cls])] : prev.filter(c => c !== cls);
      try { localStorage.setItem('bts_sim_offsite_league', JSON.stringify(next)); } catch (e) { /* 保存できなくても計算には使える */ }
      return next;
    });
  };
  const [simCourtMode, setSimCourtMode] = useState('shared'); // シミュレーションのコートの使い方：'shared'（共用）／'fixed'（クラス別メインコートに固定）

  const [lastCourtReferees, setLastCourtReferees] = useState({});
  // 試合が実際にコートへ割り当てられた瞬間の審判割り当てを固定する（{ [matchId]: 審判情報 }）
  const [lockedReferees, setLockedReferees] = useState({});
  // 完了済みの試合が乗っているコートへ新しい試合を配置すると、元の完了済み試合はコートから外れる。
  // その新しい試合をコート解除した際に元の完了済み試合を復元できるよう、退避元を記録しておく（{ [courtNum]: matchId }）
  const [displacedCourtMatch, setDisplacedCourtMatch] = useState({});

  // ----------------------------------------------------------------
  // 共通ヘルパー関数群
  // ----------------------------------------------------------------
  const getTeamNameWithClub = (teamId) => {
    const ent = entries.find(e => String(e.id) === String(teamId));
    if (!ent) return '未定';
    const clubStr = ent.club ? ` (${ent.club})` : '';
    return `${ent.p1Name}・${ent.p2Name}${clubStr}`;
  };


  // コールボタン押下時に読み上げる文言を組み立てる。選手・審判ともに
  // 「氏名（ふりがな）さん」の形式にすることで、そのまま場内放送で読み上げられるようにする
  const buildCallAnnouncementText = (m, courtNum) => {
    const ref = getRefereeForMatch(m);
    const playerPhrase = (ent, key) => {
      const name = ent[`${key}Name`];
      const furigana = `${ent[`${key}LastFurigana`] || ''}${ent[`${key}FirstFurigana`] || ''}`;
      return furigana ? `${name}（${furigana}）さん` : `${name}さん`;
    };
    const teamLine = (teamId) => {
      const ent = entries.find(e => String(e.id) === String(teamId));
      if (!ent) return '未定';
      const clubPrefix = ent.club ? `${ent.club}、` : '';
      return `${clubPrefix}${playerPhrase(ent, 'p1')}・${playerPhrase(ent, 'p2')}`;
    };
    const refLine = (refName, refTeamId) => {
      const ent = refTeamId != null ? entries.find(e => String(e.id) === String(refTeamId)) : null;
      return ent ? teamLine(refTeamId) : refName;
    };
    const groupLabel = m.matchType === 'tournament' ? m.group : `${m.group}グループ`;
    const matchNoLabel = typeof m.matchNo === 'number' ? `第${m.matchNo}試合` : '';

    return [
      '試合コールします。',
      '',
      `第${courtNum}コート、${m.cls}、${groupLabel}、${matchNoLabel}。`,
      '',
      `${teamLine(m.team1Id)}。`,
      '',
      `${teamLine(m.team2Id)}。`,
      '',
      `主審・副審、${refLine(ref.main, ref.mainId)}。`,
      '',
      `線審、${refLine(ref.line, ref.lineId)}。`,
      '',
      '審判のペアは、事務局へ、',
      '',
      `選手、線審の皆さん、第${courtNum}コートへお願いします。`
    ].join('\n');
  };

  // ----------------------------------------------------------------
  // 試合ルール（ゲーム別点数・デュース・MAX点数）関連の共通関数
  // ----------------------------------------------------------------

  // クラス×ラウンド（予選/決勝）の試合ルールを返す。マスタ未設定なら既定値にフォールバックする
  const getMatchRule = (cls, matchType, source = config) => {
    const fallback = matchType === 'tournament' ? DEFAULT_TOURNAMENT_MATCH_RULE : DEFAULT_LEAGUE_MATCH_RULE;
    const rule = source.matchRules && source.matchRules[cls] && source.matchRules[cls][matchType];
    if (!rule || !Array.isArray(rule.games) || rule.games.length === 0 || !rule.gamesToWin) return fallback;
    return rule;
  };

  // 指定ゲーム（0始まり）のルール（点数・MAX点数・デュース）を返す
  const getGameRule = (matchRule, gameIndex) => {
    if (!matchRule || !Array.isArray(matchRule.games) || matchRule.games.length === 0) {
      return DEFAULT_TOURNAMENT_MATCH_RULE.games[0];
    }
    return matchRule.games[gameIndex] || matchRule.games[matchRule.games.length - 1];
  };

  // そのゲームの勝敗が確定しているか（MAX点数到達を優先し、デュース有無に応じた通常判定はその次）
  const isGameComplete = (score1, score2, gameRule) => {
    if (score1 === '' || score2 === '' || score1 === null || score2 === null || score1 === undefined || score2 === undefined) return false;
    const s1 = Number(score1), s2 = Number(score2);
    if (!Number.isFinite(s1) || !Number.isFinite(s2) || s1 < 0 || s2 < 0) return false;
    const { points, maxPoints, deuce } = gameRule;
    const max = Math.max(s1, s2);
    const diff = Math.abs(s1 - s2);
    if (max >= maxPoints) return s1 !== s2; // MAX点数到達：同点は未確定（保存不可）、それ以外は高得点側の勝ち
    if (max < points) return false; // まだ目標点数に誰も到達していない
    if (!deuce) return true; // デュース無：目標点数に先に到達した時点で終了
    return diff >= 2; // デュース有：2点差が必要（MAX点数未到達の間）
  };

  // そのゲームの得点が、ルール上ありうる終わり方か（入力の誤りを見つけるため、保存するときだけ使う。
  // 保存済みの結果の勝敗の判定には、従来どおりisGameCompleteを使う）
  const isPossibleGameScore = (score1, score2, gameRule) => {
    const s1 = Number(score1), s2 = Number(score2);
    if (!Number.isInteger(s1) || !Number.isInteger(s2) || s1 < 0 || s2 < 0 || s1 === s2) return false;
    const win = Math.max(s1, s2), lose = Math.min(s1, s2);
    const { points, maxPoints, deuce } = gameRule;
    if (!deuce || maxPoints <= points) return win === points; // 目標点数に先に到達した時点で終わる
    if (win === points) return lose <= points - 2; // デュースにならずに終わる
    if (win > maxPoints || win < points) return false;
    return win - lose === 2 || (win === maxPoints && win - lose === 1); // デュース：2点差か、MAX点数に到達した時点で終わる
  };

  // そのゲームの勝者（1 or 2）。未確定ならnull
  const getGameWinner = (score1, score2, gameRule) => {
    if (!isGameComplete(score1, score2, gameRule)) return null;
    return Number(score1) > Number(score2) ? 1 : 2;
  };

  // 試合に紐づくゲームスコア（gameScores）から、team1/team2それぞれの獲得ゲーム数を数える
  const getGameWins = (match) => {
    if (!match) return { team1: 0, team2: 0 };
    const matchRule = match.matchRule || getMatchRule(match.cls, match.matchType);
    const gameScores = Array.isArray(match.gameScores) ? match.gameScores : [];
    let team1 = 0, team2 = 0;
    gameScores.forEach((g, i) => {
      if (!g) return;
      const gameRule = getGameRule(matchRule, i);
      const winner = getGameWinner(g.team1, g.team2, gameRule);
      if (winner === 1) team1++;
      else if (winner === 2) team2++;
    });
    return { team1, team2 };
  };

  // 試合の勝者・敗者を求める（棄権による不戦勝はforfeitWinnerIdを優先する）。未確定ならnull。
  // gameScoresが無い旧データ（1ゲーム制の頃の記録）は、従来どおりteam1Score/team2Scoreの比較にフォールバックする
  const getMatchResult = (m) => {
    if (!m) return null;
    if (m.forfeitWinnerId) {
      const winnerId = m.forfeitWinnerId;
      const loserId = String(m.team1Id) === String(winnerId) ? m.team2Id : m.team1Id;
      return { winnerId, loserId, isForfeit: true };
    }
    if (!Array.isArray(m.gameScores) || m.gameScores.length === 0) {
      if (m.team1Score === null || m.team1Score === undefined || m.team2Score === null || m.team2Score === undefined) return null;
      const winnerId = m.team1Score >= m.team2Score ? m.team1Id : m.team2Id;
      const loserId = m.team1Score >= m.team2Score ? m.team2Id : m.team1Id;
      return { winnerId, loserId, isForfeit: false };
    }
    const matchRule = m.matchRule || getMatchRule(m.cls, m.matchType);
    const { team1, team2 } = getGameWins(m);
    const gamesToWin = matchRule.gamesToWin || 1;
    const maxGames = gamesToWin * 2 - 1;
    if (matchRule.forceAllGames && maxGames > 1) {
      // 先取が決まっても最後まで消化する設定の場合、最終ゲームのスコアが確定するまで勝敗を確定しない
      const lastGame = Array.isArray(m.gameScores) ? m.gameScores[maxGames - 1] : null;
      if (!lastGame || !getGameWinner(lastGame.team1, lastGame.team2, getGameRule(matchRule, maxGames - 1))) return null;
      if (team1 > team2) return { winnerId: m.team1Id, loserId: m.team2Id, isForfeit: false };
      if (team2 > team1) return { winnerId: m.team2Id, loserId: m.team1Id, isForfeit: false };
      return null;
    }
    if (team1 >= gamesToWin) return { winnerId: m.team1Id, loserId: m.team2Id, isForfeit: false };
    if (team2 >= gamesToWin) return { winnerId: m.team2Id, loserId: m.team1Id, isForfeit: false };
    return null;
  };

  // スコア入力済み、または棄権による不戦勝が記録済みなら「結果が確定した試合」とみなす
  const isMatchScored = (m) => !!getMatchResult(m);

  // 試合の全ゲームの得点を合計する（順位表の得失点差用）。旧データ（gameScoresが無い）は
  // team1Score/team2Scoreをそのまま使う。棄権試合は実際に試合をしていないため0点扱い
  const getTotalPoints = (match) => {
    if (!match || match.forfeitWinnerId) return { team1: 0, team2: 0 };
    if (!Array.isArray(match.gameScores) || match.gameScores.length === 0) {
      return { team1: match.team1Score || 0, team2: match.team2Score || 0 };
    }
    return match.gameScores.reduce((acc, g) => {
      if (g && g.team1 !== '' && g.team2 !== '' && g.team1 != null && g.team2 != null) {
        acc.team1 += Number(g.team1) || 0;
        acc.team2 += Number(g.team2) || 0;
      }
      return acc;
    }, { team1: 0, team2: 0 });
  };

  // 画面表示用のスコア文字列（「21-18, 19-21, 21-17」のようにゲームごとに表示。
  // 旧データはこれまでどおり「X - Y」の単一ゲーム表示にフォールバックする）
  const getScoreDisplayText = (match) => {
    if (!match) return '';
    if (match.forfeitWinnerId) return '不戦勝・不戦敗';
    if (!Array.isArray(match.gameScores) || match.gameScores.length === 0) {
      if (match.team1Score === null || match.team1Score === undefined || match.team2Score === null || match.team2Score === undefined) return '';
      return `${match.team1Score} - ${match.team2Score}`;
    }
    return match.gameScores
      .filter(g => g && g.team1 !== '' && g.team2 !== '' && g.team1 != null && g.team2 != null)
      .map(g => `${g.team1}-${g.team2}`)
      .join(', ');
  };

  // teamId側から見たスコア文字列（対戦表など、自分/相手の順で表示したい場面で使用）
  const getScoreDisplayTextForTeam = (match, teamId) => {
    if (!match) return '';
    if (match.forfeitWinnerId) {
      return String(match.forfeitWinnerId) === String(teamId) ? '不戦勝' : '不戦敗';
    }
    const isTeam1 = String(match.team1Id) === String(teamId);
    if (!Array.isArray(match.gameScores) || match.gameScores.length === 0) {
      if (match.team1Score === null || match.team1Score === undefined || match.team2Score === null || match.team2Score === undefined) return '';
      return isTeam1 ? `${match.team1Score} - ${match.team2Score}` : `${match.team2Score} - ${match.team1Score}`;
    }
    return match.gameScores
      .filter(g => g && g.team1 !== '' && g.team2 !== '' && g.team1 != null && g.team2 != null)
      .map(g => isTeam1 ? `${g.team1}-${g.team2}` : `${g.team2}-${g.team1}`)
      .join(', ');
  };

  // 予選リーグ表など、スコアの詳細ではなくゲーム勝敗数（例：2-1）だけを表示したい箇所で使う
  const getGameWinLossText = (match, teamId) => {
    if (!match) return '';
    if (match.forfeitWinnerId) {
      return String(match.forfeitWinnerId) === String(teamId) ? '不戦勝' : '不戦敗';
    }
    const isTeam1 = String(match.team1Id) === String(teamId);
    if (!Array.isArray(match.gameScores) || match.gameScores.length === 0) {
      // レガシーデータ（ゲーム別データが無い旧形式）は1ゲームの試合として扱う
      if (match.team1Score === null || match.team1Score === undefined || match.team2Score === null || match.team2Score === undefined) return '';
      const team1Won = match.team1Score >= match.team2Score;
      const won = isTeam1 ? team1Won : !team1Won;
      return won ? '1-0' : '0-1';
    }
    const wins = getGameWins(match);
    return isTeam1 ? `${wins.team1}-${wins.team2}` : `${wins.team2}-${wins.team1}`;
  };

  // 参加者向けの試合ルール告知文を、マスタ設定の値から自動生成する（固定文言・固定点数は書かない）
  const getParticipantAnnouncement = (matchRule) => {
    if (!matchRule || !Array.isArray(matchRule.games) || matchRule.games.length === 0) return '';
    const gamesToWin = matchRule.gamesToWin || 1;
    const maxGames = gamesToWin * 2 - 1;
    const setLabel = gamesToWin <= 1 ? '1ゲームのみ' : (matchRule.forceAllGames ? `${maxGames}ゲーム（先取なし・全消化）` : `${gamesToWin}セット先取`);
    if (gamesToWin <= 1) {
      const g = matchRule.games[0];
      return `${setLabel}・${g.points}点・デュース${g.deuce ? 'あり' : 'なし'}・MAX${g.maxPoints}点`;
    }
    const lines = matchRule.games.slice(0, maxGames).map((g, i) => `第${i + 1}ゲーム：${g.points}点・デュース${g.deuce ? 'あり' : 'なし'}・MAX${g.maxPoints}点`);
    return `${setLabel}\n${lines.join('\n')}`;
  };

  // スコア入力中のgameScores配列から、今どのゲームまで入力欄を表示すべきかを求める。
  // 直前のゲームが確定するまで次のゲームは表示せず、勝敗が決した時点でそれ以上は表示しない
  // （forceAllGamesが設定されている場合は、勝敗が決していても最終ゲームまで表示し続ける）
  const getVisibleGameCount = (matchRule, gameScoresSoFar) => {
    const gamesToWin = matchRule.gamesToWin || 1;
    const maxGames = gamesToWin * 2 - 1;
    let team1Wins = 0, team2Wins = 0;
    for (let i = 0; i < maxGames; i++) {
      if (!matchRule.forceAllGames && (team1Wins >= gamesToWin || team2Wins >= gamesToWin)) return i;
      const g = gameScoresSoFar[i];
      if (!g || g.team1 === '' || g.team2 === '' || g.team1 == null || g.team2 == null) return i + 1;
      const gameRule = getGameRule(matchRule, i);
      const winner = getGameWinner(g.team1, g.team2, gameRule);
      if (winner === 1) team1Wins++;
      else if (winner === 2) team2Wins++;
      else return i + 1; // このゲームがまだ未確定なら、ここで表示を止める
    }
    return maxGames;
  };

  // 大会全体を通した試合番号の次の採番値。matchOrderのようにクラス単位でリセットせず、
  // コール（呼び出し）・スコア記入時に一意な通し番号として使えるようにする
  const getNextMatchNo = (matchList) => {
    return matchList.reduce((max, m) => (typeof m.matchNo === 'number' && m.matchNo > max ? m.matchNo : max), 0) + 1;
  };

  // 「試合受付」（in_progress開始）から「スコア入力」（completed）までの所要時間（分）。
  // 棄権（不戦勝・不戦敗）は実際に試合が行われていないため対象外とし、
  // どちらかの時刻が未記録の場合もnullを返す
  const getMatchDurationMinutes = (m) => {
    if (!m || m.forfeitWinnerId || !m.inProgressAt || !m.completedAt) return null;
    const start = new Date(m.inProgressAt).getTime();
    const end = new Date(m.completedAt).getTime();
    if (!Number.isFinite(start) || !Number.isFinite(end) || end <= start) return null;
    return (end - start) / 60000;
  };

  // 実際に行ったゲーム数（スコアが入っているゲーム。点数の記録が無い旧データは1ゲーム）
  const getPlayedGameCount = (m) => {
    const games = (Array.isArray(m.gameScores) ? m.gameScores : []).filter(g =>
      g && g.team1 !== '' && g.team2 !== '' && g.team1 != null && g.team2 != null && (Number(g.team1) > 0 || Number(g.team2) > 0)).length;
    if (games > 0) return games;
    return m.team1Score != null && m.team2Score != null ? 1 : 0;
  };

  // 実績からの1ゲームの平均所要時間（分）。所要時間が分かる試合の、合計時間÷合計ゲーム数
  const getGameDurationStats = (list) => {
    let minutes = 0, gameCount = 0, matchCount = 0;
    list.forEach(m => {
      const duration = getMatchDurationMinutes(m);
      const games = getPlayedGameCount(m);
      if (duration === null || games === 0) return;
      minutes += duration; gameCount += games; matchCount++;
    });
    return { average: gameCount > 0 ? minutes / gameCount : null, matchCount, gameCount };
  };

  // 試合ルールから見込むゲーム数。最後まで行う形式は全ゲーム数、先取の形式は最少と最多の平均（2セット先取なら2.5）
  const getExpectedGameCount = (matchRule) => {
    const gamesToWin = (matchRule && matchRule.gamesToWin) || 1;
    const maxGames = gamesToWin * 2 - 1;
    return matchRule && matchRule.forceAllGames ? maxGames : (gamesToWin + maxGames) / 2;
  };

  const getPairFee = (ent) => {
    if (!ent) return 0;
    const cat = ent.feeCategory || ent.p1Fee || '一般';
    return config.fees[cat] ?? (cat === '高校生まで' ? 2000 : 4000);
  };

  const getActiveMatchForCourt = (courtNum) => {
    const courtMatches = matches.filter(m => Number(m.courtNumber) === Number(courtNum));
    if (courtMatches.length === 0) return null;

    const active = courtMatches.find(m => m.status === 'calling' || m.status === 'recepted' || m.status === 'in_progress');
    if (active) return active;

    const completedList = courtMatches.filter(m => m.status === 'completed');
    if (completedList.length > 0) {
      return completedList[completedList.length - 1];
    }

    return null;
  };

  // 同じコートに2つ以上の（終了していない）試合があり、コートのカードに表示されていない試合。通信の失敗などで残った場合の備え
  const getHiddenCourtMatches = () => matches.filter(m => {
    if (m.courtNumber === null || !['calling', 'recepted', 'in_progress'].includes(m.status)) return false;
    const shown = getActiveMatchForCourt(m.courtNumber);
    return !!shown && shown.id !== m.id;
  });

  // ignoreMatchIdは、コート間を移動しようとしている試合自身（現在のコートでの占有を、移動先の判定に持ち込まないため）
  const getAllOccupiedRefereeIds = (currentCourtNum, extraOccupiedIds, ignoreMatchId = null) => {
    const occupied = new Set(extraOccupiedIds || []);

    Object.keys(lastCourtReferees).forEach(cNum => {
      if (Number(cNum) !== Number(currentCourtNum)) {
        // そのコートに、まだ完了していない試合が実際に配置されている場合のみ、
        // 直近の勝者・敗者を「次の審判として予約済み」とみなして除外する。
        // 既にそのコートの試合が終わって次が何も配置されていない（空き、または最後の試合が試合済のまま）なら、
        // その2組は他のコート（決勝など）の審判として使って問題ない
        const hasPendingMatchOnCourt = matches.some(x => x.id !== ignoreMatchId && Number(x.courtNumber) === Number(cNum) && x.status !== 'completed');
        if (!hasPendingMatchOnCourt) return;
        const ref = lastCourtReferees[cNum];
        if (ref && ref.mainId) occupied.add(String(ref.mainId));
        if (ref && ref.lineId) occupied.add(String(ref.lineId));
      }
    });

    matches.forEach(m => {
      if (m.id === ignoreMatchId) return;
      if (m.courtNumber !== null && Number(m.courtNumber) !== Number(currentCourtNum) && (m.status === 'calling' || m.status === 'recepted' || m.status === 'in_progress')) {
        if (m.team1Id) occupied.add(String(m.team1Id));
        if (m.team2Id) occupied.add(String(m.team2Id));
      }
    });

    // 他コートで進行中の試合に既にロック済みの審判も、二重に割り当てないよう除外する
    matches.forEach(m => {
      if (m.id === ignoreMatchId) return;
      if (m.courtNumber !== null && Number(m.courtNumber) !== Number(currentCourtNum) && m.status !== 'completed' && lockedReferees[m.id]) {
        const ref = lockedReferees[m.id];
        if (ref.mainId) occupied.add(String(ref.mainId));
        if (ref.lineId) occupied.add(String(ref.lineId));
      }
    });

    return occupied;
  };

  // 棄権した（不戦敗になった試合がある）組。会場にいない・試合ができない可能性があるため、自動では審判に割り当てない
  const getWithdrawnIds = () => new Set(matches
    .filter(x => x.forfeitWinnerId)
    .map(x => getMatchResult(x))
    .filter(result => result && result.loserId != null)
    .map(result => String(result.loserId)));

  // 他のコートで、今まさに試合中（コール前を含む）か審判中の組。直前の試合の勝者・敗者をそのまま審判にしてよいかの判定に使う。
  // （getAllOccupiedRefereeIdsは「審判の予定」も含むため、代わりの審判を探すときにだけ使う）
  const getBusyIdsOnOtherCourts = (currentCourtNum, extraOccupiedIds, ignoreMatchId = null) => {
    const busy = new Set(extraOccupiedIds || []);
    matches.forEach(x => {
      if (x.id === ignoreMatchId || x.courtNumber === null || Number(x.courtNumber) === Number(currentCourtNum)) return;
      if (x.status !== 'calling' && x.status !== 'recepted' && x.status !== 'in_progress') return;
      const ref = lockedReferees[x.id] || {};
      const manual = x.manualReferee || {};
      [x.team1Id, x.team2Id, ref.mainId, ref.lineId, manual.mainId, manual.lineId].forEach(id => { if (id && id !== 'STAFF') busy.add(String(id)); });
    });
    return busy;
  };

  const STAFF_REFEREE_LABEL = "本部スタッフへ審判を依頼";

  // 優先対戦リストで「1,2部を除く」にチェックしたとき、
  // ・1部・2部の待機中の試合をリストに出さない
  // ・1部・2部以外の試合の審判候補（自動・手動とも）から1部・2部の組を外す（1・2部の予選を別会場で行う間、本会場にいない組を審判に充てないため）
  // 再読み込みで外れないよう、この端末に保存しておく
  const [excludeUpperClasses, setExcludeUpperClassesState] = useState(() => {
    try { return localStorage.getItem('bts_exclude_upper_classes') === '1'; } catch (e) { return false; }
  });
  const setExcludeUpperClasses = (checked) => {
    setExcludeUpperClassesState(checked);
    try { localStorage.setItem('bts_exclude_upper_classes', checked ? '1' : '0'); } catch (e) { /* 保存できなくても動作は続ける */ }
  };
  const isUpperClass = (cls) => /^[12]部/.test(String(cls || '').normalize('NFKC'));
  // この組を、この試合の審判候補から外すかどうか（1部・2部の試合では、同じクラスの組が審判をするため外さない）
  const isExcludedAsRefereeFor = (entry, m) => !!entry && !!m && excludeUpperClasses && isUpperClass(entry.cls) && !isUpperClass(m.cls);

  // 決勝トーナメントの「審判を担当できる敗退ペア」のプールを返す。
  // 予選敗退（決勝トーナメントに進出できなかった）ペアは大会終了後に帰ってしまうことが
  // 想定されるため対象に含めない。決勝トーナメントで実際に負けたペアだけを、ラウンドを
  // 問わず大会全体から集め、直前に敗退したペアほど会場に残っている可能性が高いため
  // 優先する（＝決勝の審判は、結果的に直前に負けた準決勝敗者2ペアが最優先で選ばれる）
  const getTournamentEliminatedPool = (cls) => {
    const eliminated = [];
    matches.forEach(x => {
      if (x.cls !== cls || x.matchType !== 'tournament' || x.status !== 'completed') return;
      const result = getMatchResult(x);
      if (result && result.loserId != null) {
        eliminated.push({ id: String(result.loserId), completedAt: x.completedAt || '' });
      }
    });
    eliminated.sort((a, b) => (b.completedAt || '').localeCompare(a.completedAt || ''));
    const seenIds = new Set();
    const orderedIds = [];
    eliminated.forEach(e => { if (!seenIds.has(e.id)) { seenIds.add(e.id); orderedIds.push(e.id); } });
    return orderedIds.map(id => entries.find(e => String(e.id) === id)).filter(Boolean);
  };

  // 決勝トーナメントの試合ID（"T-クラス名-枠A-枠B"）から枠番号を取り出す。
  // 枠番号は「ラウンド番号×100＋連番」で採番されているため、100で割った商がラウンド番号になる
  const getTournamentMatchSlots = (matchId) => {
    const found = String(matchId).match(/-(\d+)-(\d+)$/);
    if (!found) return null;
    return [parseInt(found[1], 10), parseInt(found[2], 10)];
  };

  // 決勝トーナメント1回戦は、開始時点ではまだ誰も決勝トーナメントで敗退していないため
  // 上の敗退ペアプールが必ず空になる。この段階だけの特別ルールとして、1回戦を2試合ずつ
  // 組（①②、③④…）にして、相方の試合に出場する2ペアを審判候補にする。相方の試合が
  // 既にコートに配置されて進行中の場合はoccupied判定で自動的に除外され、本部スタッフに
  // フォールバックする（＝実際に機能するのは、相方の試合がまだ始まっていない場合のみ）
  const getRound1PartnerMatch = (cls, matchId) => {
    const slots = getTournamentMatchSlots(matchId);
    if (!slots || slots[0] > 100) return null;
    const pairIndex = Math.floor((slots[0] - 1) / 2);
    const partnerIndex = pairIndex % 2 === 0 ? pairIndex + 1 : pairIndex - 1;
    const partnerId = `T-${cls}-${partnerIndex * 2 + 1}-${partnerIndex * 2 + 2}`;
    return matches.find(x => x.id === partnerId) || null;
  };

  // optionsは、コート間を移動する試合の審判を、移動先のコートで決め直すときに使う：
  // ignoreLocked＝以前のコートで確定した審判を使わない／ignoreMatchId＝その試合自身の現在のコートでの占有を除いて判定する
  const getRefereeForMatch = (m, extraOccupiedIds, lastRefMapOverride, options = {}) => {
    if (!m) return { main: '未定', mainId: null, line: '未定', lineId: null, substitutionNotes: [] };
    const lastRefMap = lastRefMapOverride || lastCourtReferees;

    if (m.matchType !== 'league' && m.matchType !== 'tournament') {
      return { main: "本部調整 / 敗者審判", mainId: null, line: "本部調整 / 敗者審判", lineId: null, substitutionNotes: [] };
    }

    const label = (e) => getTeamNameWithClub(e.id) + (e.cls !== m.cls ? `（${e.cls}から応援）` : '');

    // 管理者が「審判変更」画面で手動指定した審判は、自動計算・ロックより最優先で使う。
    // IDだけ保持し、表示名は毎回entriesから解決するため、クラブ名変更等にも追従する。
    // 手動指定は管理者の判断を尊重し、代役探索やoccupied判定は行わない
    if (m.manualReferee) {
      const resolveManual = (id) => {
        if (!id || id === 'STAFF') return { text: STAFF_REFEREE_LABEL, id: null };
        const e = entries.find(x => String(x.id) === String(id));
        return e ? { text: label(e), id: e.id } : { text: STAFF_REFEREE_LABEL, id: null };
      };
      const mainResolved = resolveManual(m.manualReferee.mainId);
      const lineResolved = resolveManual(m.manualReferee.lineId);
      return { main: mainResolved.text, mainId: mainResolved.id, line: lineResolved.text, lineId: lineResolved.id, substitutionNotes: [], isManual: true };
    }

    // 実際にコートへ割り当てられた瞬間に確定した審判は、以後の状態変化で再計算・変動させない
    // ただし表示名は、エントリー管理で氏名・所属が変更された場合に追従できるよう、IDから毎回解決し直す
    if (lockedReferees[m.id] && !options.ignoreLocked) {
      const locked = lockedReferees[m.id];
      const relabel = (id, text) => {
        const e = id ? entries.find(x => String(x.id) === String(id)) : null;
        return e ? label(e) : text;
      };
      return { ...locked, main: relabel(locked.mainId, locked.main), line: relabel(locked.lineId, locked.line) };
    }

    // 自分自身の次戦と連戦になり審判を続けられないペアがいれば差し替える。
    // 候補は「同クラス（グループは問わない）→他クラス」の順で、今まさに他で使われていない組を探し、
    // それでも見つからなければ本部スタッフに依頼する
    // （「他に次戦の予定がある」だけでは対象から外さない＝ラウンドロビンでは常にほぼ全員に次戦があるため）
    const occupiedRefIds = getAllOccupiedRefereeIds(m.courtNumber, extraOccupiedIds, options.ignoreMatchId || null);
    const withdrawnIds = getWithdrawnIds();

    // 自分自身にまだ消化していない試合（この後控えている試合）があるかどうか。
    // 決勝トーナメント終盤など、既に敗退して試合が残っていない組が他にいる場面では、
    // そちらを優先的に審判に充てたいため（完全には除外しない＝予選ラウンドロビンでは
    // ほぼ全員に次戦があり、除外すると候補がいなくなってしまうため）
    const hasPendingMatchOfOwn = (entryId) => matches.some(x =>
      x.cls === m.cls && x.id !== m.id && x.status !== 'completed' &&
      (String(x.team1Id) === entryId || String(x.team2Id) === entryId)
    );

    const findCandidates = (excludeIds) => {
      const classRank = (e) => (e.cls !== m.cls ? 1 : 0);
      return entries
        .filter(e => e.checkedIn && !withdrawnIds.has(String(e.id)) && !excludeIds.has(String(e.id)) && !occupiedRefIds.has(String(e.id)) && !isExcludedAsRefereeFor(e, m))
        .sort((a, b) =>
          classRank(a) - classRank(b) ||
          Number(hasPendingMatchOfOwn(String(a.id))) - Number(hasPendingMatchOfOwn(String(b.id))) ||
          String(a.id).localeCompare(String(b.id))
        );
    };

    // 決勝トーナメントは、予選リーグ（勝者・敗者が次の審判を務める）とは別の方式にする：
    // ラウンドを問わず「決勝トーナメントで既に敗退した」ペアの中から、直前に敗退した順に
    // 審判を割り当てる（＝決勝の審判は自然と直前の準決勝敗者2ペアになる）。予選敗退ペアは
    // 帰ってしまう想定のため対象外とし、この下の一般ロジック（予選敗退ペアも含めた同クラスの
    // 空いているペア→他クラス→本部スタッフ）にはフォールバックしない
    if (m.matchType === 'tournament') {
      const t1Raw = String(m.team1Id);
      const t2Raw = String(m.team2Id);
      let pool = getTournamentEliminatedPool(m.cls)
        .filter(e => !withdrawnIds.has(String(e.id)) && !occupiedRefIds.has(String(e.id)) && String(e.id) !== t1Raw && String(e.id) !== t2Raw);

      // 決勝トーナメント1回戦は、上のプールが必ず空になる（まだ誰も決勝トーナメントで
      // 敗退していないため）。この場合に限り、2試合ずつ組になる「相方の1回戦」の両ペアを
      // 審判候補として補う。相方の試合が既に始まっている・終わっている場合は補わず、
      // 本部スタッフにフォールバックする
      if (pool.length < 2) {
        const partnerMatch = getRound1PartnerMatch(m.cls, m.id);
        // 相方の試合が始まった後は、勝った組がまだ勝ち残っているため、候補にしない（負けた組は、上の敗退ペアに含まれる）
        if (partnerMatch && partnerMatch.status === 'waiting') {
          const partnerCandidates = [partnerMatch.team1Id, partnerMatch.team2Id]
            .map(id => entries.find(e => String(e.id) === String(id)))
            .filter(Boolean)
            .filter(e => !withdrawnIds.has(String(e.id)) && !occupiedRefIds.has(String(e.id)) && String(e.id) !== t1Raw && String(e.id) !== t2Raw &&
              !pool.some(p => String(p.id) === String(e.id)))
            .sort((a, b) => String(a.id).localeCompare(String(b.id)));
          pool = [...pool, ...partnerCandidates];
        }
      }

      if (pool.length >= 2) {
        return { main: label(pool[0]), mainId: pool[0].id, line: label(pool[1]), lineId: pool[1].id, substitutionNotes: [] };
      } else if (pool.length === 1) {
        return { main: label(pool[0]), mainId: pool[0].id, line: STAFF_REFEREE_LABEL, lineId: null, substitutionNotes: [`線審の担当が見つからないため、${STAFF_REFEREE_LABEL}してください`] };
      }
      return {
        main: STAFF_REFEREE_LABEL, mainId: null, line: STAFF_REFEREE_LABEL, lineId: null,
        substitutionNotes: [`審判を担当できる敗退ペアがいないため、${STAFF_REFEREE_LABEL}してください`]
      };
    }

    const courtCompletedMatches = m.matchType === 'league'
      ? matches.filter(x => Number(x.courtNumber) === Number(m.courtNumber) && x.status === 'completed')
      : [];

    if (m.courtNumber !== null && courtCompletedMatches.length > 0 && lastRefMap[m.courtNumber]) {
      const lastRef = lastRefMap[m.courtNumber];

      let mainId = lastRef.mainId;
      let lineId = lastRef.lineId;
      // 直前試合の審判名もIDから解決し直し、氏名変更に追従させる
      const nameOf = (id, fallback) => {
        const e = id ? entries.find(x => String(x.id) === String(id)) : null;
        return e ? getTeamNameWithClub(e.id) : fallback;
      };
      let mainText = nameOf(mainId, lastRef.main);
      let lineText = nameOf(lineId, lastRef.line);

      const t1 = m.status !== 'completed' ? String(m.team1Id) : null;
      const t2 = m.status !== 'completed' ? String(m.team2Id) : null;
      const substitutionNotes = [];
      // 終わった試合の審判（過去の記録）を求めるときは、現在の状況では判定しない
      const busyIds = m.status !== 'completed'
        ? getBusyIdsOnOtherCourts(m.courtNumber, extraOccupiedIds, options.ignoreMatchId || m.id)
        : new Set();

      // 直前の試合の勝者・敗者が、この試合の審判を務められない理由（務められるならnull）
      const getUnavailableReason = (roleId) => {
        if (String(roleId) === t1 || String(roleId) === t2) return '直後に連戦になるため';
        if (busyIds.has(String(roleId))) return '他のコートで試合中または審判中のため';
        if (m.status !== 'completed' && withdrawnIds.has(String(roleId))) return '棄権しているため';
        if (m.status !== 'completed' && isExcludedAsRefereeFor(entries.find(x => String(x.id) === String(roleId)), m)) return '「1,2部を除く」にしているため';
        return null;
      };

      const resolveRole = (roleId, roleText, roleLabel, otherRoleId) => {
        if (!roleId) return { id: roleId, text: roleText };
        const unavailableReason = getUnavailableReason(roleId);
        if (!unavailableReason) {
          return { id: roleId, text: roleText };
        }
        const excludeIds = new Set([t1, t2, otherRoleId ? String(otherRoleId) : null].filter(Boolean));
        const candidates = findCandidates(excludeIds);
        if (candidates.length > 0) {
          const sub = candidates[0];
          const newText = label(sub);
          // 同クラス内（他グループ含む）への交代は原則の範囲内として無警告。他クラスへの応援依頼のみ通知する
          if (sub.cls !== m.cls) {
            substitutionNotes.push(`${roleLabel}は本来${roleText}ですが、${unavailableReason}${newText}に交代しました`);
          }
          return { id: sub.id, text: newText };
        }
        substitutionNotes.push(`${roleLabel}(${roleText})の代役が見つからないため、${STAFF_REFEREE_LABEL}してください`);
        return { id: null, text: STAFF_REFEREE_LABEL };
      };

      // 線審→主審の優先順位で解決する（先に解決した側の交代先を、後に解決する側の候補から除外するため）
      const lineResolved = resolveRole(lineId, lineText, '線審', mainId);
      lineId = lineResolved.id; lineText = lineResolved.text;
      const mainResolved = resolveRole(mainId, mainText, '主審', lineId);
      mainId = mainResolved.id; mainText = mainResolved.text;

      return { main: mainText, mainId, line: lineText, lineId, substitutionNotes };
    }

    const t1 = String(m.team1Id);
    const t2 = String(m.team2Id);
    let candidates = findCandidates(new Set([t1, t2]));

    // 審判候補の同クラス2組が実は互いの対戦カード（未消化）だった場合、審判に固定すると
    // その2組自身の試合が進行不能になってしまう…と思いきや、これは「クラスの総組数が4組」という
    // 静的な条件だけでほぼ常に成り立ってしまい、ラウンドロビン序盤（他に消化すべき待機試合が
    // まだ大量に残っている段階）でも毎回発動して不要に他クラスへ応援を求めてしまっていた。
    // 本当に問題になるのは「この試合を除くと、クラス内に残る待機試合がこの2組の対戦カードだけ」
    // という、他に手の打ちようが無い最終局面に限られる
    if (candidates.length >= 2) {
      const sameClassCandidates = candidates.filter(c => c.cls === m.cls);
      if (sameClassCandidates.length === 2) {
        const pairIds = [String(sameClassCandidates[0].id), String(sameClassCandidates[1].id)].sort().join('-');
        const otherWaitingClassMatches = matches.filter(x =>
          x.cls === m.cls && x.matchType === 'league' && x.status === 'waiting' && x.id !== m.id
        );
        const isOnlyRemainingOption = otherWaitingClassMatches.length === 1 &&
          [String(otherWaitingClassMatches[0].team1Id), String(otherWaitingClassMatches[0].team2Id)].sort().join('-') === pairIds;
        if (isOnlyRemainingOption) {
          const widened = findCandidates(new Set([t1, t2, ...pairIds.split('-')]));
          if (widened.length >= 2) {
            candidates = widened;
          }
        }
      }
    }

    // 同クラス内（グループは問わない）への依頼は原則の範囲内として無警告。他クラスへ応援を依頼した場合のみ通知する
    const offPrincipleNote = (e, roleLabel) => e.cls !== m.cls
      ? `${roleLabel}は同クラスに空きペアがいないため、${label(e)}（他クラス）に依頼しました`
      : null;

    if (candidates.length >= 2) {
       const notes = [offPrincipleNote(candidates[0], '主審'), offPrincipleNote(candidates[1], '線審')].filter(Boolean);
       return { main: label(candidates[0]), mainId: candidates[0].id, line: label(candidates[1]), lineId: candidates[1].id, substitutionNotes: notes };
    } else if (candidates.length === 1) {
       const notes = [offPrincipleNote(candidates[0], '主審'), `線審の担当が見つからないため、${STAFF_REFEREE_LABEL}してください`].filter(Boolean);
       return { main: label(candidates[0]), mainId: candidates[0].id, line: STAFF_REFEREE_LABEL, lineId: null, substitutionNotes: notes };
    } else {
       return { main: STAFF_REFEREE_LABEL, mainId: null, line: STAFF_REFEREE_LABEL, lineId: null, substitutionNotes: [`主審・線審とも担当が見つからないため、${STAFF_REFEREE_LABEL}してください`] };
    }
  };

  // ignoreMatchIdは、コート間を移動しようとしている試合自身（その試合が今いるコートでの使用を、移動先の判定に含めない）
  const getBusyTeamDetails = (ignoreMatchId = null) => {
    const busyMap = new Map();

    matches.forEach(m => {
      if (m.id === ignoreMatchId) return;
      if (m.courtNumber !== null && (m.status === 'calling' || m.status === 'recepted' || m.status === 'in_progress')) {
        if (m.team1Id) busyMap.set(String(m.team1Id), { court: m.courtNumber, role: '試合進行中' });
        if (m.team2Id) busyMap.set(String(m.team2Id), { court: m.courtNumber, role: '試合進行中' });
      }
    });

    for (let c = 1; c <= config.courts; c++) {
      const activeMatch = getActiveMatchForCourt(c);
      // 次の試合が実際にそのコートへ割り当てられるまでは、前試合の勝者・敗者を審判として拘束しない
      // （そうしないと、次戦が未割当なだけで該当ペアが他コートへの配置対象からブロックされ続けてしまう）
      if (activeMatch && activeMatch.id !== ignoreMatchId && activeMatch.status !== 'completed') {
        const ref = getRefereeForMatch(activeMatch);
        if (ref.mainId && !busyMap.has(String(ref.mainId))) {
          busyMap.set(String(ref.mainId), { court: c, role: '審判担当中' });
        }
        if (ref.lineId && ref.lineId !== ref.mainId && !busyMap.has(String(ref.lineId))) {
          busyMap.set(String(ref.lineId), { court: c, role: '審判担当中' });
        }
      }
    }

    return busyMap;
  };

  const getBusyTeamIds = () => {
    const busyMap = getBusyTeamDetails();
    return new Set(busyMap.keys());
  };

  // 「審判変更」画面向け：自動ロジックの候補プール（予選敗退ペアは対象外、等）に縛られず、
  // チェックイン済みの全ペアを対象に手動選択候補を返す。予選敗退でも会場に残っているペアを
  // 管理者が状況を見て手動で選べるようにするための一覧で、🟢同クラス・空き／🟡他クラス・空き／
  // 🔴現在使用中（選択不可・理由表示）の3段階に分類する
  const getAllRefereeCandidates = (m) => {
    const busyMap = getBusyTeamDetails();
    const withdrawnIds = getWithdrawnIds();
    const t1 = String(m.team1Id);
    const t2 = String(m.team2Id);
    return entries
      .filter(e => e.checkedIn && String(e.id) !== t1 && String(e.id) !== t2 && !isExcludedAsRefereeFor(e, m))
      .map(e => {
        const busy = busyMap.get(String(e.id));
        if (busy) {
          return { entry: e, tier: 'red', reason: `第${busy.court}コートで${busy.role === '試合進行中' ? '試合中' : '審判担当中'}` };
        }
        if (withdrawnIds.has(String(e.id))) {
          return { entry: e, tier: 'yellow', reason: `棄権した試合があります（${e.cls}）` };
        }
        if (e.cls === m.cls) {
          return { entry: e, tier: 'green', reason: '同クラス・現在空き' };
        }
        return { entry: e, tier: 'yellow', reason: `他クラス（${e.cls}）・現在空き` };
      })
      .sort((a, b) => {
        const order = { green: 0, yellow: 1, red: 2 };
        return order[a.tier] - order[b.tier] || String(a.entry.id).localeCompare(String(b.entry.id));
      });
  };

  // まだ次の試合が割り当てられていないコートの「予測上の次審判」を情報表示用に返す（ブロックはしない）
  const getPredictedRefereeDetails = () => {
    const predictedMap = new Map();

    for (let c = 1; c <= config.courts; c++) {
      const activeMatch = getActiveMatchForCourt(c);
      // 「この完了試合を誰が審判したか」ではなく「この完了試合の勝者・敗者が次に誰を審判するか」を知りたいので、
      // getRefereeForMatch（＝その試合自身の審判＝1つ前の試合の勝敗）には頼らず、この試合自身の勝敗から直接求める。
      // 同コート継続（勝者・敗者が次を審判する）方式は予選リーグのみの仕組みのため、決勝トーナメントの
      // 完了試合からは予測しない（決勝トーナメントは「大会全体での敗退順」で審判を割り当てるため、
      // 同じコートの次の試合を担当するとは限らない）
      const result = activeMatch && activeMatch.status === 'completed' && activeMatch.matchType === 'league' ? getMatchResult(activeMatch) : null;
      if (result) {
        const { winnerId, loserId } = result;
        if (winnerId && !predictedMap.has(String(winnerId))) {
          predictedMap.set(String(winnerId), { court: c });
        }
        if (loserId && !predictedMap.has(String(loserId))) {
          predictedMap.set(String(loserId), { court: c });
        }
      }
    }

    return predictedMap;
  };

  // 試合結果が入力され、まだ次の試合が配置されていないコートを、結果が入力された順（古い順）に返す
  const getFreeCourtQueue = () => {
    const queue = [];
    for (let c = 1; c <= config.courts; c++) {
      const am = getActiveMatchForCourt(c);
      // 終了時刻が記録されていない試合（以前の版で記録した棄権など）は、最も古いものとして扱う
      if (am && am.status === 'completed') {
        queue.push({ court: c, cls: am.cls, completedAt: am.completedAt || '' });
      }
    }
    return queue.sort((a, b) => a.completedAt.localeCompare(b.completedAt));
  };

  const getSortedWaitingMatches = () => getWaitingMatchPlan().list;
  const getListedWaitingMatches = () => getSortedWaitingMatches().filter(m => !(excludeUpperClasses && isUpperClass(m.cls)));

  // 優先対戦リストの並び順と、先頭に出す「〇コート向け」の候補（試合ID→コート番号）を返す
  const getWaitingMatchPlan = () => {
    const busyIds = getBusyTeamIds();
    const predictedIds = getPredictedRefereeDetails();
    const waitingMatches = matches.filter(m => m.status === 'waiting');

    // 未受付のペアが含まれる試合はコートへ配置できない
    const hasUncheckedTeam = (m) => [m.team1Id, m.team2Id].some(id => {
      const ent = entries.find(e => String(e.id) === String(id));
      return ent && !ent.checkedIn;
    });

    // 優先度: ①両チームとも今すぐ完全に空いている ②片方/両方に次審判予定あり（今は空いているがブロックはしていない）
    // ③ブロック中 ④未受付のペアを含む（受付が済むまで配置できない）
    const tierOf = (m) => {
      if (hasUncheckedTeam(m)) return 3;
      if (busyIds.has(String(m.team1Id)) || busyIds.has(String(m.team2Id))) return 2;
      if (predictedIds.has(String(m.team1Id)) || predictedIds.has(String(m.team2Id))) return 1;
      return 0;
    };

    // 試合番号は予選がグループ内、決勝トーナメントがクラス単位でそれぞれリセットされるため、
    // クラスをまたぐ並び替えのキーには使えない。そこで、クラス内の生成順（matchOrder。予選は
    // グループを横断したラウンド順、決勝は勝ち上がり順で一意）を使って「参加組数（待ち試合数）の
    // 多いクラスほど高頻度で列に現れる」重み付け交互（加重ラウンドロビン）で織り交ぜる：
    // クラス内の順位を、そのクラスの待ち試合数で割った比率（0〜1）を仮想キーとし、
    // 全クラスをこの比率の昇順で並べることで、クラスの規模に比例した交互配置になる
    const waitingCountByCls = new Map();
    waitingMatches.forEach(m => waitingCountByCls.set(m.cls, (waitingCountByCls.get(m.cls) || 0) + 1));

    const rankByMatchId = new Map();
    const byCls = new Map();
    waitingMatches.forEach(m => {
      if (!byCls.has(m.cls)) byCls.set(m.cls, []);
      byCls.get(m.cls).push(m);
    });
    byCls.forEach(list => {
      list.sort((a, b) => (a.matchOrder || 0) - (b.matchOrder || 0));
      list.forEach((m, idx) => rankByMatchId.set(m.id, idx + 1));
    });

    const virtualKey = (m) => rankByMatchId.get(m.id) / (waitingCountByCls.get(m.cls) || 1);

    const sorted = [...waitingMatches].sort((a, b) => {
      const tierDiff = tierOf(a) - tierOf(b);
      if (tierDiff !== 0) return tierDiff;
      const keyDiff = virtualKey(a) - virtualKey(b);
      if (keyDiff !== 0) return keyDiff;
      // 按分比率が同点の場合は、参加組数（待ち試合数）の多いクラスを優先する
      const totalA = waitingCountByCls.get(a.cls) || 1;
      const totalB = waitingCountByCls.get(b.cls) || 1;
      if (totalA !== totalB) return totalB - totalA;
      return (a.matchOrder || 0) - (b.matchOrder || 0);
    });

    // 結果が入力されて次の試合待ちのコートには、結果が入力された順に、そのコートで続けて試合できる試合を
    // 先頭から並べる。候補は「同じクラスの試合」を優先し（無ければ他クラス）、両ペアとも受付済で空いていて、
    // そのコートの次審判予定ペア（直前の勝者・敗者）を含まず、他のコート向けに選んだ試合でないもの
    const courtByMatchId = new Map();
    const picked = [];
    getFreeCourtQueue().forEach(({ court, cls }) => {
      const isEligible = (m) => {
        if (courtByMatchId.has(m.id) || tierOf(m) > 1) return false;
        const p1 = predictedIds.get(String(m.team1Id));
        const p2 = predictedIds.get(String(m.team2Id));
        return !((p1 && p1.court === court) || (p2 && p2.court === court));
      };
      const candidate = sorted.find(m => isEligible(m) && m.cls === cls) || sorted.find(isEligible);
      if (candidate) {
        courtByMatchId.set(candidate.id, court);
        picked.push(candidate);
      }
    });

    return { list: [...picked, ...sorted.filter(m => !courtByMatchId.has(m.id))], courtByMatchId };
  };

  // ページ読み込み時など、lastCourtReferees（直前コートの勝者・敗者記録）が消えている完了済みコートを、
  // 実際の直近の試合結果から復元する。DBに保存されない状態のため、リロードのたびに再構築が必要
  useLayoutEffect(() => {
    if (loading) return;

    // 完了済みなのに「その試合自身の審判」がまだロックされていないもの（リロード直後・別端末など）を、
    // 直後の予測用キャッシュ更新より先に確定させる。
    // 先にキャッシュ（lastCourtReferees）を書き換えてしまうと、そのコートの「直近完了試合」が
    // 自分自身になってしまい、「自分たちが自分たちの試合を審判した」という辻褄の合わない表示になる
    const completedNeedingLock = matches
      .filter(m => (m.matchType === 'league' || m.matchType === 'tournament') && m.courtNumber !== null && m.status === 'completed' && !lockedReferees[m.id])
      .sort((a, b) => Number(a.courtNumber) - Number(b.courtNumber));

    if (completedNeedingLock.length > 0) {
      const claimed = new Set();
      const historyLocks = {};
      completedNeedingLock.forEach(m => {
        const ref = getRefereeForMatch(m, claimed, lastCourtReferees);
        historyLocks[m.id] = ref;
        if (ref.mainId) claimed.add(String(ref.mainId));
        if (ref.lineId) claimed.add(String(ref.lineId));
      });
      setLockedReferees(prev => ({ ...prev, ...historyLocks }));
    }

    // 「一度セットしたら維持」ではなく、そのコートの本当の最新完了試合から毎回再計算する。
    // そうしないと、別端末での更新や新たな試合の完了があっても、古い勝者・敗者が審判予定として残り続けてしまう
    const backfilled = {};
    let changed = false;

    for (let c = 1; c <= config.courts; c++) {
      const activeMatch = getActiveMatchForCourt(c);
      if (!activeMatch || activeMatch.status !== 'completed') continue;
      const result = getMatchResult(activeMatch);
      if (!result) continue;
      const { winnerId, loserId } = result;
      backfilled[c] = {
        main: getTeamNameWithClub(winnerId), mainId: winnerId,
        line: getTeamNameWithClub(loserId), lineId: loserId
      };

      const prev = lastCourtReferees[c];
      if (!prev || String(prev.mainId) !== String(winnerId) || String(prev.lineId) !== String(loserId)) {
        changed = true;
      }
    }

    if (changed) setLastCourtReferees(prev => ({ ...prev, ...backfilled }));

    // ページ読み込み時など、既にコートに割り当て済みだがロックされていない進行中の試合をコート番号順に確定させる。
    // コート単位で逐次計算し、直前のコートで確定した審判を次のコートの候補から除外することで、
    // 同一レンダー内で複数コートに同じペアが重複して審判割り当てされるのを防ぐ
    const unlockedActiveMatches = matches
      .filter(m => (m.matchType === 'league' || m.matchType === 'tournament') && m.courtNumber !== null && m.status !== 'completed' && !lockedReferees[m.id])
      .sort((a, b) => Number(a.courtNumber) - Number(b.courtNumber));
    if (unlockedActiveMatches.length === 0) return;

    const claimed = new Set();
    const newLocks = {};
    unlockedActiveMatches.forEach(m => {
      const ref = getRefereeForMatch(m, claimed, backfilled);
      newLocks[m.id] = ref;
      if (ref.mainId) claimed.add(String(ref.mainId));
      if (ref.lineId) claimed.add(String(ref.lineId));
    });

    setLockedReferees(prev => ({ ...prev, ...newLocks }));
  }, [loading, matches]);

  // 大会名見出しの幅に合わせてフォントサイズを実測調整する（文字数によらず常に1行に収める）
  const [titleFontSize, setTitleFontSize] = useState(48);
  const titleObserverRef = useRef(null);

  // タブ切替による再マウント時にも確実に再計測されるよう、依存配列型のuseEffectではなくref自体をトリガーにする
  const measureTitleRef = (el) => {
    if (titleObserverRef.current) {
      titleObserverRef.current.disconnect();
      titleObserverRef.current = null;
    }
    if (!el) return;

    const MAX_SIZE = 48;
    const MIN_SIZE = 12;
    const REF_SIZE = 100;

    const compute = () => {
      const style = window.getComputedStyle(el);
      const paddingX = parseFloat(style.paddingLeft || '0') + parseFloat(style.paddingRight || '0');
      const availableWidth = el.clientWidth - paddingX;
      const text = config.title || '';
      if (availableWidth <= 0 || !text) return;

      const canvas = document.createElement('canvas');
      const ctx = canvas.getContext('2d');
      ctx.font = `800 ${REF_SIZE}px ${style.fontFamily}`;
      const baseWidth = ctx.measureText(text).width;
      if (baseWidth <= 0) return;
      // tracking-wider(letter-spacing: 0.05em)はcanvasのmeasureTextに反映されないため加算する
      const charCount = Array.from(text).length;
      const trackingWidth = REF_SIZE * 0.05 * Math.max(charCount - 1, 0);
      const measuredWidth = baseWidth + trackingWidth;

      // ブラウザ間のフォント描画誤差を吸収する安全マージン
      const fitSize = (availableWidth / measuredWidth) * REF_SIZE * 0.97;
      setTitleFontSize(Math.max(MIN_SIZE, Math.min(MAX_SIZE, Math.floor(fitSize))));
    };

    compute();
    const ro = new ResizeObserver(compute);
    ro.observe(el);
    titleObserverRef.current = ro;
  };

  // ----------------------------------------------------------------

  useEffect(() => {
    if (config.classes && config.classes.length > 0) {
      setTestGenCounts(prev => {
        const updated = { ...prev };
        config.classes.forEach(c => {
          if (updated[c] === undefined) updated[c] = 12;
        });
        return updated;
      });
    }
  }, [config.classes]);

  // シミュレーションの基準時間が「自動」の場合は、現在の時刻を反映し、その後も更新し続ける。
  // 「手動」の場合は、初期値（試合開始時刻）か入力した値のままで、自動では変えない
  useEffect(() => {
    if (simTimeMode !== 'auto') return;
    const updateToNow = () => {
      const now = new Date();
      setSimAutoTime(`${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`);
    };
    updateToNow();
    const interval = setInterval(updateToNow, 10000);
    return () => clearInterval(interval);
  }, [simTimeMode]);

  useEffect(() => {
    let cancelled = false;
    const initializeData = async () => {
      setLoading(true);
      while (!(await fetchSettings())) {
        if (cancelled) return;
        setSettingsLoadFailed(true);
        await new Promise(resolve => setTimeout(resolve, SETTINGS_RETRY_MS));
        if (cancelled) return;
      }
      if (cancelled) return;
      setSettingsLoadFailed(false);
      await fetchEntries();
      await fetchMatches();
      if (!cancelled) setLoading(false);
    };
    initializeData();
    return () => { cancelled = true; };
  }, []);

  // 複数端末で別々のコートを操作していても表示がズレないよう、エントリー・試合状況を定期的にバックグラウンド再取得する
  useEffect(() => {
    if (!isSupabaseConfigured) return;
    const interval = setInterval(() => {
      // 画面が見えていない（別タブ・画面オフ）間は取得しない。見えるようになったときに、すぐ取り直す（下のeffect）
      if (document.visibilityState === 'hidden') return;
      const tick = ++pollTickRef.current;
      // 更新通知（ブロードキャスト）を受け取れている間は、通知が主で、定期取得は補完なので30秒ごとに減らす
      // （通知に使うチャンネルに接続できていないときだけ、従来どおり15秒ごと）
      const channel = presenceChannelRef.current;
      if (channel && channel.state === 'joined' && tick % 2 !== 0) return;
      fetchEntries();
      fetchMatches();
      // 設定（お知らせ・日程・ルールなど）は、約1分ごとに取り直す（マスタ設定で編集中の項目は、編集中の値を残す）
      if (tick % 4 === 0) fetchSettings(true);
    }, 15000);
    return () => clearInterval(interval);
  }, []);

  // 画面が再び見えるようになったら（別タブから戻った・画面オンなど）、止めていた間の更新をすぐ取り直す
  useEffect(() => {
    if (!isSupabaseConfigured) return;
    const onVisible = () => {
      if (document.visibilityState !== 'visible') return;
      fetchEntries();
      fetchMatches();
      fetchSettings(true);
    };
    document.addEventListener('visibilitychange', onVisible);
    return () => document.removeEventListener('visibilitychange', onVisible);
  }, []);

  // 管理者ログイン中だけ連絡先・メール・パスワードを含む全項目を取得する。
  // ログイン／ログアウトの切替時に取得し直し、ログアウト後は個人情報を画面の状態から取り除く
  useEffect(() => {
    adminLoggedInRef.current = isAdminLoggedIn;
    if (isAdminLoggedIn || wasAdminLoggedInRef.current) fetchEntries();
    if (isAdminLoggedIn) fetchSettings(true); // ログインした時点の最新の設定にする
    wasAdminLoggedInRef.current = isAdminLoggedIn;
  }, [isAdminLoggedIn]);

  useEffect(() => { matchesRef.current = matches; }, [matches]);
  useEffect(() => { entriesRef.current = entries; }, [entries]);

  // 確定した審判（lockedReferees）の変更を、matches.locked_refereeへ保存する。
  // 保存するのは管理者の端末だけで、他の端末は取得して表示する。差分だけを書き込み、
  // 保存用の列がまだ無い場合は、一度だけSQLを案内して書き込みを止める
  useEffect(() => {
    if (!isSupabaseConfigured || !isAdminLoggedIn || lockedSyncDisabledRef.current) return;
    const synced = lockedSyncRef.current;
    const writes = [];
    Object.entries(lockedReferees).forEach(([id, obj]) => {
      const json = JSON.stringify(obj);
      if (synced[id] !== json && !movingMatchIdsRef.current.has(id)) writes.push({ id, obj, json });
    });
    Object.keys(synced).forEach(id => {
      if (!(id in lockedReferees) && !movingMatchIdsRef.current.has(id)) writes.push({ id, obj: null, json: null });
    });
    if (writes.length === 0) return;
    // 書き込み前に同期済みとして記録し、同じ内容を何度も書かないようにする（失敗したら戻す）
    writes.forEach(({ id, json }) => { if (json) synced[id] = json; else delete synced[id]; });
    (async () => {
      const table = isTestDb ? 'matches_test' : 'matches';
      for (const { id, obj, json } of writes) {
        if (!obj && !matchesRef.current.some(m => m.id === id)) continue; // 既に削除された試合は何もしない
        const markDone = beginDbWrite('matches');
        let error;
        try {
          ({ error } = await supabaseClient.from(table).update({ locked_referee: obj }).eq('id', id));
        } finally {
          markDone();
        }
        if (!error) continue;
        if (json) delete synced[id]; else synced[id] = synced[id] || 'x';
        if (isMissingColumnError(error, 'locked_referee')) {
          lockedSyncDisabledRef.current = true;
          setDialog(prev => prev || {
            title: "審判の確定情報を保存する準備が必要です",
            message: (
              <div className="text-left space-y-2 text-sm">
                <p>確定した審判を全端末で同じ表示にするため、SupabaseのSQL Editorで次のSQLを一度だけ実行してください（実行するまでは、審判の表示が端末ごとにずれることがあります）。</p>
                <pre className="bg-gray-100 border rounded p-2 text-xs overflow-x-auto select-all whitespace-pre-wrap">{LOCKED_REFEREE_COLUMN_SQL}</pre>
              </div>
            ),
            onClose: () => setDialog(null)
          });
          return;
        }
      }
      if (dbWriteSuccessHandler) dbWriteSuccessHandler('matches');
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [lockedReferees, isAdminLoggedIn]);

  // 進行状況・対戦表を開くとき、閲覧パスワードが設定されていれば、入力を求める。
  // 設定の有無は、パスワード自体を取得せずに「設定済みか」だけを問い合わせ、入力済みの確認も、一致する行があるかで確かめる。
  // 管理者ログイン中、パスワード未設定、DBに保存用の列が無い場合は、そのまま表示する
  // 返り値：true＝表示する／false＝パスワードが違う（または入力が必要）／null＝通信できず確認できない
  const checkDashboardAccess = async (typedPassword) => {
    if (!isSupabaseConfigured || adminLoggedInRef.current) { setDashboardAccess('open'); return true; }
    let stored = null;
    try { stored = localStorage.getItem(VIEWER_UNLOCK_STORAGE_KEY); } catch (e) { stored = null; }
    // 通信できない場合：この端末で入力済み（以前に確認できた）なら表示し、そうでなければ入力画面で知らせる
    const onUnreachable = () => {
      if (typedPassword == null && stored) { setDashboardAccess('open'); return true; }
      setDashboardAccess('locked');
      setViewerPasswordError('通信できないため、確認できませんでした。電波の良い場所で、もう一度お試しください。');
      return null;
    };
    try {
      const { data: configured, error } = await supabase.from('settings').select('id').eq('id', 1).not('viewer_password', 'is', null).maybeSingle();
      if (error) {
        if (isMissingColumnError(error, 'viewer_password')) { setDashboardAccess('open'); return true; } // 保存用の列が無い：パスワードなしで動作する
        return onUnreachable();
      }
      if (!configured) { setDashboardAccess('open'); return true; }
      const candidate = typedPassword == null ? stored : typedPassword;
      if (candidate) {
        const { data: matched, error: matchError } = await supabase.from('settings').select('id').eq('id', 1).eq('viewer_password', normalizeViewerPassword(candidate)).maybeSingle();
        if (matchError) return onUnreachable();
        if (matched) {
          try { localStorage.setItem(VIEWER_UNLOCK_STORAGE_KEY, normalizeViewerPassword(candidate)); } catch (e) { /* 保存できなくても閲覧はできる */ }
          setDashboardAccess('open');
          return true;
        }
        try { localStorage.removeItem(VIEWER_UNLOCK_STORAGE_KEY); } catch (e) { /* ignore */ }
      }
      setDashboardAccess('locked');
      return false;
    } catch (err) {
      console.error('閲覧パスワードの確認に失敗しました:', err);
      return onUnreachable();
    }
  };
  useEffect(() => {
    if (currentTab !== 'dashboard') return;
    setDashboardAccess('checking');
    setViewerPasswordInput('');
    setViewerPasswordError('');
    checkDashboardAccess(null);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [currentTab, isAdminLoggedIn]);

  // 管理者：マスタ設定を開いたとき、現在の閲覧パスワードを取得する
  useEffect(() => {
    if (!isAdminLoggedIn || adminTab !== 'settings' || !isSupabaseConfigured) return;
    (async () => {
      const { data, error } = await supabase.from('settings').select('viewer_password').eq('id', 1).maybeSingle();
      setViewerPasswordCurrent(error ? null : ((data && data.viewer_password) || ''));
    })();
  }, [isAdminLoggedIn, adminTab]);

  // DBへの書き込みに失敗したら、画面上部に警告を出し、画面だけ更新されて実際は保存されていない状態が残らないよう、
  // DBの最新の状態を取得し直す（短時間に失敗が続いても、取得し直しは1.5秒に1回まで）
  useEffect(() => {
    dbWriteErrorHandler = (info) => {
      setDbWriteError(prev => ({ ...info, count: (prev ? prev.count : 0) + 1 }));
      const now = Date.now();
      if (now - lastResyncRef.current > 1500) {
        lastResyncRef.current = now;
        setTimeout(() => { fetchEntries(); fetchMatches(); }, 500);
      }
    };
    return () => { dbWriteErrorHandler = null; };
  }, []);

  // サイトを開いている端末数を、Supabase RealtimeのPresence（接続中の端末が共有する在席情報）で数える。
  // テーブルは使わず、閉じる／接続が切れると自動的に数から外れる。1つのタブ＝1台として数える
  // （同じ人が複数タブを開けば複数と数え、画面を閉じたスマホは暫くして数から外れる）。
  // テストDBに切り替えている端末は別チャンネルに入り、本番の人数に混ざらない
  useEffect(() => {
    if (!supabaseClient) return;
    const key = `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;
    const channel = supabaseClient.channel(isTestDb ? 'bts-online-test' : 'bts-online', { config: { presence: { key } } });
    presenceChannelRef.current = channel;

    // 他の端末がデータを更新したら、すぐに取り直す（定期取得の15秒待ちを短縮する）。短時間に続いた通知は1回にまとめる
    let refreshTimer = null;
    const pendingTables = new Set();
    channel.on('broadcast', { event: 'refresh' }, ({ payload }) => {
      ((payload && payload.tables) || []).forEach(t => pendingTables.add(t));
      if (refreshTimer) return;
      refreshTimer = setTimeout(() => {
        refreshTimer = null;
        const tables = [...pendingTables];
        pendingTables.clear();
        if (tables.includes('entries')) fetchEntries();
        if (tables.includes('matches')) fetchMatches();
        if (tables.includes('settings')) fetchSettings(true);
      }, 300);
    });

    // 自分の書き込みが成功したら、他の端末へ「更新した」と知らせる（短時間の複数の更新は1回にまとめる）
    dbWriteSuccessHandler = (table) => {
      if (!['entries', 'matches', 'settings'].includes(table)) return;
      broadcastTablesRef.current.add(table);
      if (broadcastTimerRef.current) return;
      broadcastTimerRef.current = setTimeout(() => {
        broadcastTimerRef.current = null;
        const tables = [...broadcastTablesRef.current];
        broadcastTablesRef.current.clear();
        if (channel.state === 'joined') channel.send({ type: 'broadcast', event: 'refresh', payload: { tables } });
      }, 400);
    };

    channel.on('presence', { event: 'sync' }, () => {
      const metas = Object.values(channel.presenceState()).flat();
      setOnlineCount(Object.keys(channel.presenceState()).length);
      setOnlineAdminCount(metas.filter(m => m && m.role === 'admin').length);
    });
    channel.subscribe((status) => {
      if (status === 'SUBSCRIBED') {
        channel.track({ role: adminLoggedInRef.current ? 'admin' : 'visitor' });
      } else if (status === 'CHANNEL_ERROR' || status === 'TIMED_OUT' || status === 'CLOSED') {
        setOnlineCount(null);
      }
    });
    return () => {
      presenceChannelRef.current = null;
      dbWriteSuccessHandler = null;
      if (refreshTimer) clearTimeout(refreshTimer);
      supabaseClient.removeChannel(channel);
    };
  }, []);

  // 管理者ログインの有無が変わったら、在席情報の役割（管理者／来訪者）を更新する
  useEffect(() => {
    const channel = presenceChannelRef.current;
    if (channel && channel.state === 'joined') channel.track({ role: isAdminLoggedIn ? 'admin' : 'visitor' });
  }, [isAdminLoggedIn]);

  // カードを画面上端/下端付近までドラッグしたら、ページ全体を自動スクロールする。
  // 優先対戦リスト内だけでなく、コート配置エリアが画面外（スクロール先）にある場合にも
  // ドラッグ移動できるようにするため、window単位で監視する
  useEffect(() => {
    const edge = 80;
    const speed = 16;
    const handleWindowDragOver = (e) => {
      if (e.clientY < edge) {
        window.scrollBy(0, -speed);
      } else if (window.innerHeight - e.clientY < edge) {
        window.scrollBy(0, speed);
      }
    };
    window.addEventListener('dragover', handleWindowDragOver);
    return () => window.removeEventListener('dragover', handleWindowDragOver);
  }, []);

  // 読み込んだ設定を反映する。設定画面で編集中の（まだ保存していない）項目は、編集中の値を残す
  const applyLoadedSettings = (loaded) => {
    const base = settingsBaseRef.current;
    const draft = settingsDraftRef.current;
    const edited = base ? getChangedSettings(draft, base) : [];
    const isEdited = (column) => edited.some(field => field.column === column);
    // 編集中の項目の「編集を始めたときの値」は残し、保存するときに、他の端末で変わっていないかを調べる
    settingsBaseRef.current = base ? pickSettings(loaded, base, edited) : loaded;
    settingsDraftRef.current = pickSettings(loaded, draft, edited);
    setConfig(loaded);
    setSettingsDraft(settingsDraftRef.current);
    if (!isEdited('classes')) setClassRows(prev => (
      JSON.stringify(prev.map(r => `${r.base.trim()}${r.type}`)) === JSON.stringify(loaded.classes) ? prev : loaded.classes.map(parseClassSuffix)
    ));
    if (!isEdited('sponsors')) setSponsorsText(prev => (
      JSON.stringify(prev.split(/[,、，]/).map(t => t.trim()).filter(Boolean)) === JSON.stringify(loaded.sponsors) ? prev : loaded.sponsors.join(',')
    ));
  };
  // 設定を丸ごと入れ替える（復元など）。編集中の値も捨てる
  const replaceAllSettings = (next) => {
    settingsBaseRef.current = null;
    applyLoadedSettings(next);
  };

  // background=trueは、参加者の画面が表示中の状態（選択中のクラスや入力途中のフォーム）を保ったまま、
  // 設定（お知らせ・日程・ルールなど）だけを最新にする
  // 返り値：読み込めたらtrue（DBに接続していない場合は、初期値で動作するためtrue）
  const fetchSettings = async (background = false) => {
    if (!isSupabaseConfigured) return true;
    try {
      const isOutdated = startReadGuard('settings');
      const { data, error } = await supabase.from('settings').select(SETTINGS_COLUMNS).eq('id', 1).maybeSingle();
      if (data && !error) {
        // 取得の間に設定を保存した場合、保存する前の古い内容のことがあるため、捨てて取り直す
        if (background && isOutdated()) { scheduleRefetch('settings', 400, () => fetchSettings(true)); return true; }
        const loadedConfig = settingsRowToConfig(data);
        applyLoadedSettings(loadedConfig);
        if (background) {
          const firstClass = loadedConfig.classes && loadedConfig.classes[0];
          if (firstClass) {
            setSelectedClass(prev => (loadedConfig.classes.includes(prev) ? prev : firstClass));
            setDrawClass(prev => (loadedConfig.classes.includes(prev) ? prev : firstClass));
            setEntryForm(prev => (loadedConfig.classes.includes(prev.cls) ? prev : { ...prev, cls: firstClass }));
          }
          return true;
        }
        const defaultTime = formatHHMM(loadedConfig.timeStart);
        setSimCurrentTime(defaultTime);

        if(loadedConfig.classes && loadedConfig.classes.length > 0) {
           setSelectedClass(loadedConfig.classes[0]);
           setDrawClass(loadedConfig.classes[0]);
           setEntryForm(prev => ({...prev, cls: loadedConfig.classes[0]}));
        }
        return true;
      }
      console.error("Settings fetch error:", error || '設定の行（id=1）がありません');
    } catch (err) {
      console.error("Settings fetch error:", err);
    }
    return false;
  };

  // 定期取得の成否を記録する。続けて3回（約45秒）失敗したら「通信できません」と表示し、成功したら解除する
  const noteReadResult = (ok) => {
    if (ok) {
      readFailureCountRef.current = 0;
      setConnectionLost(false);
    } else if (++readFailureCountRef.current >= 3) {
      setConnectionLost(true);
    }
  };

  // 取得結果を捨てたときに、少し後で取り直す（続けて起きても、予約は1つだけ）
  const scheduleRefetch = (table, delay, fetchFn) => {
    if (refetchTimersRef.current[table]) return;
    refetchTimersRef.current[table] = setTimeout(() => {
      refetchTimersRef.current[table] = null;
      fetchFn();
    }, delay);
  };
  // 0件の応答を受け入れてよいか。通信の一時的な不調で0件が返ってきた場合に、画面のデータを全て消してしまわないよう、
  // 続けて3回（約3秒）0件だったときだけ、他の端末で全件が削除されたとみなす
  const acceptEmptyRead = (table, rowCount, currentCount, fetchFn) => {
    if (rowCount > 0 || currentCount === 0) {
      emptyReadCountRef.current[table] = 0;
      return true;
    }
    emptyReadCountRef.current[table] += 1;
    if (emptyReadCountRef.current[table] >= 3) {
      emptyReadCountRef.current[table] = 0;
      return true;
    }
    scheduleRefetch(table, 1500, fetchFn);
    return false;
  };

  const fetchEntries = async () => {
    if (isSupabaseConfigured) {
      try {
        const isOutdated = startReadGuard('entries');
        // created_atだけだと、テストデータを一括生成した際などに同一（または僅差）の
        // タイムスタンプが発生し、同着の行の並び順が取得のたびに変わってしまうことが
        // あった（対戦カード生成時と後から画面表示する時で組の並びが食い違う原因になる）。
        // idを第二キーにして、常に同じ順序で取得できるようにする
        const seq = ++entriesFetchSeqRef.current;
        const requestedAll = adminLoggedInRef.current;
        const { data, error } = await supabase.from('entries').select(requestedAll ? '*' : ENTRY_PUBLIC_COLUMNS).order('created_at', { ascending: true }).order('id', { ascending: true });
        if (!error && data) {
          if (seq !== entriesFetchSeqRef.current) return;
          noteReadResult(true);
          // 取得の間に書き込みをした場合、書き込む前の古い内容のことがあるため、捨てて取り直す
          if (isOutdated()) { scheduleRefetch('entries', 400, fetchEntries); return; }
          if (!acceptEmptyRead('entries', data.length, entriesRef.current.length, fetchEntries)) return;
          const formatted = data.map(mapEntryRow);
          if (requestedAll && formatted.length > 0) entriesFullRef.current = true;
          else if (!requestedAll) entriesFullRef.current = false;
          setEntries(formatted);
        } else {
          noteReadResult(false);
        }
      } catch (err) {
        console.error("Network error:", err);
        noteReadResult(false);
      }
    }
  };

  const fetchMatches = async () => {
    if (isSupabaseConfigured) {
      try {
        const seq = ++matchesFetchSeqRef.current;
        const isOutdated = startReadGuard('matches');
        const wasMoving = movingMatchIdsRef.current.size > 0;
        const { data, error } = await supabase.from('matches').select('*').order('match_order', { ascending: true });
        if (!error && data) {
          if (seq !== matchesFetchSeqRef.current) return;
          noteReadResult(true);
          // 取得の間に書き込み（コートへの配置の確認中を含む）をした場合、書き込む前の古い内容のことがあるため、捨てて取り直す
          if (isOutdated() || wasMoving || movingMatchIdsRef.current.size > 0) { scheduleRefetch('matches', 400, fetchMatches); return; }
          if (!acceptEmptyRead('matches', data.length, matchesRef.current.length, fetchMatches)) return;
          const formatted = data.map(m => ({
            id: m.id,
            cls: m.cls,
            group: m.group_name,
            matchType: m.match_type,
            courtNumber: m.court_number,
            team1Id: m.team1_id,
            team2Id: m.team2_id,
            team1Score: m.team1_score,
            team2Score: m.team2_score,
            matchRule: m.match_rule || null,
            gameScores: m.game_scores || [],
            forfeitWinnerId: m.forfeit_winner_id,
            status: m.status,
            matchOrder: m.match_order,
            matchNo: m.match_no,
            inProgressAt: m.in_progress_at,
            completedAt: m.completed_at,
            manualReferee: m.manual_referee || null
          }));
          setMatches(formatted);
          if (formatted.length === 0) {
            // 他の端末で全ての試合が削除された。審判の記録も残さない
            lockedSyncRef.current = {};
            setLockedReferees(prev => (Object.keys(prev).length === 0 ? prev : {}));
            setLastCourtReferees(prev => (Object.keys(prev).length === 0 ? prev : {}));
          }
          // 確定した審判はDBに保存されたものを正とする（端末ごとに別々に計算して表示がずれるのを防ぐ）。
          // 保存用の列がまだ無い場合（locked_refereeが返ってこない場合）は、従来どおり端末内の計算にとどめる
          if (data.length > 0 && 'locked_referee' in data[0]) {
            lockedColumnRef.current = true;
            setLockedReferees(prev => {
              const next = { ...prev };
              let changed = false;
              data.forEach(row => {
                if (row.locked_referee) {
                  if (JSON.stringify(next[row.id]) !== JSON.stringify(row.locked_referee)) { next[row.id] = row.locked_referee; changed = true; }
                  lockedSyncRef.current[row.id] = JSON.stringify(row.locked_referee);
                } else if (next[row.id] && row.court_number === null && row.status !== 'completed') {
                  // コートから外れた試合の古い確定は捨てる
                  delete next[row.id];
                  delete lockedSyncRef.current[row.id];
                  changed = true;
                }
              });
              return changed ? next : prev;
            });
          }
        } else {
          noteReadResult(false);
        }
      } catch (err) {
        console.error("Matches fetch error:", err);
        noteReadResult(false);
      }
    }
  };

  // 印刷対象の試合が確定した後（＝スコアシートの印刷用DOMが描画された後）に印刷ダイアログを開く。
  // 印刷ダイアログが閉じたら選択状態を解除し、他の画面表示に影響を残さないようにする
  // スコアシートはA4横向きで印刷する。名前付きページ（CSS）の指定は、ブラウザによっては無視されて縦向きになるため、
  // リーグ戦表と同じく、無名の@pageルールを印刷中だけ動的に差し込んで確実に横向きにする
  const useLandscapePrintPage = (active) => {
    useEffect(() => {
      if (!active) return;
      const styleEl = document.createElement('style');
      styleEl.textContent = '@page { size: A4 landscape; margin: 8mm; }';
      document.head.appendChild(styleEl);
      return () => { styleEl.remove(); };
    }, [active]);
  };
  useLandscapePrintPage(!!printMatchId);
  useEffect(() => {
    if (!printMatchId) return;
    const timer = setTimeout(() => window.print(), 50);
    const clearOnAfterPrint = () => setPrintMatchId(null);
    window.addEventListener('afterprint', clearOnAfterPrint);
    return () => {
      clearTimeout(timer);
      window.removeEventListener('afterprint', clearOnAfterPrint);
    };
  }, [printMatchId]);

  // 予備用紙（白紙スコアシート）も同じ仕組みで、印刷用DOMが描画された後にダイアログを開く
  useLandscapePrintPage(!!printBlankSheetCount);
  useEffect(() => {
    if (!printBlankSheetCount) return;
    const timer = setTimeout(() => window.print(), 50);
    const clearOnAfterPrint = () => setPrintBlankSheetCount(null);
    window.addEventListener('afterprint', clearOnAfterPrint);
    return () => {
      clearTimeout(timer);
      window.removeEventListener('afterprint', clearOnAfterPrint);
    };
  }, [printBlankSheetCount]);

  // リーグ戦表・トーナメント表（A4横）。名前付きページが反映されないブラウザでも確実に
  // 横向きで印刷されるよう、無名の@pageルールを印刷中だけ動的に差し込む
  useEffect(() => {
    if (!printDrawSheet) return;
    const styleEl = document.createElement('style');
    styleEl.textContent = '@page { size: A4 landscape; margin: 8mm; }';
    document.head.appendChild(styleEl);
    // 印刷用の画面は印刷ボタンを押した時点で作られるため、画像（QRコード）の読み込みが間に合わないと、
    // 公開サイトのようにネットワークから取得する環境では、印刷のプレビューで画像が空白になる。
    // 画像の読み込み・描画の準備が終わるのを待ってから印刷の画面を開く（待ちすぎないよう最長3秒）
    let cancelled = false;
    const timer = setTimeout(async () => {
      const images = [...document.querySelectorAll('.print-only-area img')];
      const ready = Promise.all(images.map(img => (img.decode ? img.decode().catch(() => {}) : Promise.resolve())));
      await Promise.race([ready, new Promise(resolve => setTimeout(resolve, 3000))]);
      if (!cancelled) window.print();
    }, 50);
    const clearOnAfterPrint = () => setPrintDrawSheet(null);
    window.addEventListener('afterprint', clearOnAfterPrint);
    return () => {
      cancelled = true;
      clearTimeout(timer);
      window.removeEventListener('afterprint', clearOnAfterPrint);
      styleEl.remove();
    };
  }, [printDrawSheet]);

  // 表彰状の印刷。印刷の種類（全体／ベース／抜いた項目のみ）が決まり、その内容で画面が描き直された後に印刷の画面を開く。
  // 用紙の向きは、名前付きページの指定がブラウザによって反映されないことがあるため、印刷中だけ無名の@pageを差し込んで確実にそろえる
  useEffect(() => {
    if (!certPrintMode) return;
    const styleEl = document.createElement('style');
    styleEl.textContent = config.certTemplate === 'badminton'
      ? '@page { size: A4 portrait; margin: 0; }'
      : '@page { size: A4 landscape; margin: 0; }';
    document.head.appendChild(styleEl);
    const timer = setTimeout(() => window.print(), 100);
    const finish = () => setCertPrintMode(null);
    window.addEventListener('afterprint', finish);
    return () => {
      clearTimeout(timer);
      window.removeEventListener('afterprint', finish);
      styleEl.remove();
    };
  }, [certPrintMode]);

  // ドロー編成（予選リーグ）の横並びの枠：「未割り当て」の列は左に固定して、常にドロップできるようにする。
  // 加えて、組をドラッグ中に、グループの並びの左右の端へ寄せると、その方向へ横スクロールし、画面の外のグループへ
  // ドラッグしたまま移動できるようにする。端に近いほど速くする
  const drawBoardRef = useRef(null);
  useEffect(() => {
    const EDGE_WIDTH = 100; // 端とみなす幅（px）
    const MAX_STEP = 30; // 1回のドラッグ移動イベントで動かす最大の量（px）
    const handleBoardAutoScroll = (e) => {
      const board = drawBoardRef.current;
      if (!board || !e.dataTransfer || !Array.from(e.dataTransfer.types).includes('text/plain')) return;
      const rect = board.getBoundingClientRect();
      if (e.clientY < rect.top - 60 || e.clientY > rect.bottom + 60) return;
      // 固定されている「未割り当て」の列の上では動かさない（狭い画面では固定しないので、枠の左端から判定する）
      const first = board.firstElementChild;
      const pinned = !!first && window.getComputedStyle(first).position === 'sticky';
      const leftBound = rect.left + (pinned ? first.offsetWidth : 0);
      if (pinned && e.clientX < leftBound) return;
      const leftDepth = leftBound + EDGE_WIDTH - e.clientX;
      const rightDepth = e.clientX - (rect.right - EDGE_WIDTH);
      if (leftDepth > 0) board.scrollLeft -= Math.ceil(Math.min(leftDepth / EDGE_WIDTH, 1) * MAX_STEP);
      else if (rightDepth > 0) board.scrollLeft += Math.ceil(Math.min(rightDepth / EDGE_WIDTH, 1) * MAX_STEP);
    };
    document.addEventListener('dragover', handleBoardAutoScroll);
    return () => document.removeEventListener('dragover', handleBoardAutoScroll);
  }, []);

  // コート進行画面で「コート配置状況」を固定する位置を決めるため、画面上部のヘッダー（固定表示）の高さを測る。
  // ヘッダーは、テストDBの表示や警告の帯が出ると高くなるため、大きさの変化も監視する
  const [appHeaderHeight, setAppHeaderHeight] = useState(56);
  useEffect(() => {
    if (loading) return;
    const header = document.querySelector('header');
    if (!header) return;
    const measure = () => setAppHeaderHeight(header.offsetHeight);
    measure();
    if (typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver(measure);
    observer.observe(header);
    return () => observer.disconnect();
  }, [loading]);

  // 印刷に載せるQRコードの画像を、アプリを開いたときに先に読み込んでおく（印刷ボタンを押したときに、すぐ使えるようにする）
  useEffect(() => {
    const preload = new Image();
    preload.src = portalQr;
  }, []);

  const handlePrintScoreSheet = (matchId) => {
    setPrintMatchId(matchId);
  };

  // 試合ルール設定（マスタ設定画面）：クラス×ラウンドの形式（1ゲームのみ／2セット先取／
  // 3ゲーム＝先取が決まっても最後まで消化する）を1つのセレクトで切り替える。
  // 必要なゲーム数分だけ games 配列を確保し、既存のゲーム別設定はできるだけ保持する
  const setMatchRuleFormat = (cls, matchType, formatValue) => {
    const gamesToWin = formatValue === '1' ? 1 : 2;
    const forceAllGames = formatValue === '3f';
    setSettingsDraft(prev => {
      const fallback = matchType === 'tournament' ? DEFAULT_TOURNAMENT_MATCH_RULE : DEFAULT_LEAGUE_MATCH_RULE;
      const current = (prev.matchRules && prev.matchRules[cls] && prev.matchRules[cls][matchType]) || fallback;
      const neededGames = gamesToWin * 2 - 1;
      const games = current.games.slice();
      while (games.length < neededGames) {
        games.push({ ...(games[games.length - 1] || fallback.games[0]) });
      }
      return {
        ...prev,
        matchRules: {
          ...prev.matchRules,
          [cls]: { ...(prev.matchRules && prev.matchRules[cls]), [matchType]: { gamesToWin, games, forceAllGames } }
        }
      };
    });
  };

  // 試合ルール設定：指定ゲームの点数・MAX点数・デュース有無を変更する。
  // MAX点数は点数以上を必須とするため、矛盾する入力は自動的に補正する
  const updateMatchRuleGame = (cls, matchType, gameIndex, patch) => {
    setSettingsDraft(prev => {
      const fallback = matchType === 'tournament' ? DEFAULT_TOURNAMENT_MATCH_RULE : DEFAULT_LEAGUE_MATCH_RULE;
      const current = (prev.matchRules && prev.matchRules[cls] && prev.matchRules[cls][matchType]) || fallback;
      const games = current.games.map((g, i) => {
        if (i !== gameIndex) return g;
        const merged = { ...g, ...patch };
        if (merged.maxPoints < merged.points) merged.maxPoints = merged.points;
        return merged;
      });
      return {
        ...prev,
        matchRules: {
          ...prev.matchRules,
          [cls]: { ...(prev.matchRules && prev.matchRules[cls]), [matchType]: { ...current, games } }
        }
      };
    });
  };

  // 表彰状に使う印鑑画像をローカルファイルから読み込む。DBの負荷や表示速度のため、
  // 長辺300pxを上限に縮小してからPNG（透過保持）のdata URLとしてマスタ設定に保存する
  const handleSealImageSelect = (file) => {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      const img = new Image();
      img.onload = () => {
        const maxDim = 300;
        let { width, height } = img;
        if (width > maxDim || height > maxDim) {
          const scale = maxDim / Math.max(width, height);
          width = Math.round(width * scale);
          height = Math.round(height * scale);
        }
        const canvas = document.createElement('canvas');
        canvas.width = width;
        canvas.height = height;
        const ctx = canvas.getContext('2d');
        ctx.drawImage(img, 0, 0, width, height);
        setSettingsDraft(prev => ({ ...prev, sealImageUrl: canvas.toDataURL('image/png') }));
      };
      img.src = ev.target.result;
    };
    reader.readAsDataURL(file);
  };

  // 保存しようとしている進出条件を、保存済みの条件と比べる（クラス名を変えた部は、旧名の条件と比べる）。
  // 枠数は進出条件から決まるため、対戦カードや枠があるのに条件を変えると、トーナメント表が崩れる。
  // 返り値：carried＝改名した部に引き継ぐ条件／locked＝決勝が始まっていて変えられない部／
  // toInit＝始まっていないが、枠や対戦カードの初期化が必要な部。確認できなければnull
  const checkAdvancementChange = async (prevSettings, renameMap, config) => {
    const saved = parseAdvancement(prevSettings.advancementcondition);
    const carried = {};
    const changed = [];
    (prevSettings.classes || []).forEach(oldName => {
      const renamed = renameMap.find(([name]) => name === oldName);
      const cls = renamed ? renamed[1] : oldName;
      if (!config.classes.includes(cls)) return;
      const savedCondition = advancementOf(saved, oldName);
      if (advancementOf(config, cls) === savedCondition) return;
      if (renamed && !(config.advancementByClass || {})[cls]) carried[cls] = savedCondition;
      else changed.push({ oldName, cls, savedCondition });
    });
    const result = { carried, locked: [], toInit: [] };
    if (changed.length === 0) return result;
    // 他の端末で決勝が始まっている場合もあるため、最新の状態を読み込んで調べる
    const [cards, placed] = await Promise.all([
      supabase.from('matches').select('id,cls,status,court_number').eq('match_type', 'tournament'),
      supabase.from('entries').select('id,cls,tournamentposition')
    ]);
    if (cards.error || placed.error || !cards.data || !placed.data) return null;
    changed.forEach(c => {
      const classCards = cards.data.filter(m => m.cls === c.oldName);
      const placedCount = placed.data.filter(e => e.cls === c.oldName && e.tournamentposition != null).length;
      if (classCards.some(m => m.status !== 'waiting' || m.court_number != null)) result.locked.push(c);
      else if (classCards.length > 0 || placedCount > 0) result.toInit.push({ ...c, cardCount: classCards.length, placedCount });
    });
    return result;
  };

  // 決勝の枠・対戦カードを作る前に、この端末の進出条件が、保存されている条件と同じかを確認する。
  // 違うまま作ると、他の端末や保存し直した後のトーナメント表と、枠数が食い違う
  const ensureAdvancementSaved = async (cls) => {
    if (!isSupabaseConfigured) return true;
    const { data, error } = await supabase.from('settings').select('advancementcondition').eq('id', 1).maybeSingle();
    const savedCondition = data && !error ? advancementOf(parseAdvancement(data.advancementcondition), cls) : null;
    if (savedCondition === advancementOf(config, cls)) return true;
    setDialog({
      title: "決勝トーナメントを作成できません",
      message: savedCondition === null
        ? "保存されている進出条件を確認できませんでした。通信状況を確認して、もう一度お試しください。"
        : `【${cls}】の進出条件が、この画面では「${advancementLabel(advancementOf(config, cls))}」ですが、「${advancementLabel(savedCondition)}」で保存されています。この画面の条件で行う場合は、マスタ設定で「設定を保存」してください。保存されている条件で行う場合は、画面を再読み込みしてください。`,
      onClose: () => setDialog(null)
    });
    return false;
  };

  // 保存する値に誤りがあれば、その内容を返す（無ければnull）
  const getSettingsError = (draft) => {
    const classes = draft.classes || [];
    if (classes.length === 0) return '出場クラスを1つ以上登録してください。';
    if (classRows.some(r => !r.base.trim())) return '出場クラスに、名前が空のものがあります。名前を入力するか、ゴミ箱のボタンで削除してください。';
    const duplicated = [...new Set(classes.filter((name, i) => classes.indexOf(name) !== i))];
    if (duplicated.length > 0) return `出場クラス【${duplicated.join('】【')}】が重複しています。別の名前にするか、片方を削除してください。`;
    return null;
  };

  // approved：確認済みの内容 { init: 決勝の配置の初期化, overwrite: 他の端末の変更を上書きしてよい項目（列名） }
  const handleSaveSettings = async (approved = {}) => {
    const draft = settingsDraft;
    const settingsError = getSettingsError(draft);
    if (settingsError) {
      setDialog({ title: "設定を保存できません", message: settingsError, onClose: () => setDialog(null) });
      return;
    }
    if (!isSupabaseConfigured) {
      settingsBaseRef.current = draft;
      setConfig(draft);
      return;
    }
    // 出場クラス名を変更した場合、既存のエントリー・試合に保存済みの cls が
    // 旧クラス名のまま残ってしまうため、同じ並び順の項目を「改名」とみなして追従させる
    const { data: prevSettings, error: prevError } = await supabase.from('settings').select(SETTINGS_COLUMNS).eq('id', 1).maybeSingle();
    // 保存済みのクラスを確認できないまま保存すると、エントリーのクラス名が追従できなくなるため、中止する
    if (prevError || !prevSettings) {
      setDialog({ title: "設定を保存できません", message: "現在の設定を確認できなかったため、保存を中止しました。通信状況を確認して、もう一度お試しください。", onClose: () => setDialog(null) });
      return;
    }
    // この画面で変えた項目だけを保存する。他の端末が変えた、別の項目は上書きしない
    const server = settingsRowToConfig(prevSettings);
    const base = settingsBaseRef.current || server;
    const edited = getChangedSettings(draft, base);
    const conflicts = edited.filter(field => !isSameSetting(server, base, field) && !isSameSetting(server, draft, field));
    if (conflicts.some(field => !(approved.overwrite || []).includes(field.column))) {
      setDialog({
        title: "他の端末でも変更されています",
        message: (
          <div className="text-left space-y-2">
            <p className="text-amber-800 bg-amber-50 border border-amber-200 rounded-lg p-3 text-sm font-bold">⚠️ 【{conflicts.map(field => field.label).join('】【')}】は、この画面で編集している間に、他の端末でも変更されました。この画面の内容で上書きしますか？</p>
            <p className="text-sm">他の端末の変更を残す場合は、キャンセルして、画面を再読み込みしてから編集し直してください（この画面で編集中の内容は失われます）。</p>
          </div>
        ),
        confirmText: "この画面の内容で上書きする",
        confirmBg: "bg-orange-500 hover:bg-orange-600",
        closeText: "キャンセル",
        onConfirm: async () => { setDialog(null); await drawActionRef.current.saveSettings({ ...approved, overwrite: conflicts.map(field => field.column) }); },
        onClose: () => setDialog(null)
      });
      return;
    }
    const config = pickSettings(server, draft, edited); // 保存する内容
    const oldClasses = prevSettings.classes || [];
    const renameMap = planClassRename(oldClasses, config.classes);
    // 改名ではなく一覧から無くなるクラスに、エントリーや試合が残っている場合は保存しない（画面に表示されなくなるため）
    const renamedNames = new Set(renameMap.map(([oldName]) => oldName));
    const lostClasses = oldClasses.filter(name => !config.classes.includes(name) && !renamedNames.has(name) &&
      (entries.some(e => e.cls === name) || matches.some(m => m.cls === name)));
    if (lostClasses.length > 0) {
      setDialog({
        title: "設定を保存できません",
        message: `出場クラス【${lostClasses.join('】【')}】には、エントリーまたは試合があるため、削除できません。クラス名を変える場合は、クラスの追加・削除とは分けて、名前だけを変えて保存してください。`,
        onClose: () => setDialog(null)
      });
      return;
    }

    // 決勝トーナメントが始まっている部の進出条件は、変えられない
    const advancement = await checkAdvancementChange(prevSettings, renameMap, config);
    if (!advancement) {
      setDialog({ title: "設定を保存できません", message: "決勝トーナメントの状況を確認できなかったため、保存を中止しました。通信状況を確認して、もう一度お試しください。", onClose: () => setDialog(null) });
      return;
    }
    if (advancement.locked.length > 0) {
      setSettingsDraft(prev => ({
        ...prev,
        advancementByClass: { ...(prev.advancementByClass || {}), ...Object.fromEntries(advancement.locked.map(c => [c.cls, c.savedCondition])) }
      }));
      setDialog({
        title: "設定を保存できません",
        message: `【${advancement.locked.map(c => c.cls).join('】【')}】は決勝トーナメントの試合が始まっている（コートに配置、または結果が入力されている）ため、進出条件を変更できません。進出条件を、保存されている条件（${advancement.locked.map(c => `${c.cls}：${advancementLabel(c.savedCondition)}`).join('、')}）に戻しました。他の変更を保存する場合は、もう一度「設定を保存」を押してください。`,
        onClose: () => setDialog(null)
      });
      fetchEntries();
      fetchMatches();
      return;
    }
    if (advancement.toInit.length > 0) {
      if (approved.init !== true) {
        setDialog({
          title: "進出条件を変更します",
          message: (
            <div className="text-left space-y-2">
              <p className="text-amber-800 bg-amber-50 border border-amber-200 rounded-lg p-3 text-sm font-bold">⚠️ 決勝トーナメントの配置を初期化して良いですか？</p>
              {advancement.toInit.map(c => (
                <p key={c.cls} className="text-sm">{`【${c.cls}】対戦カード${c.cardCount}件、枠（${c.placedCount}組）`}</p>
              ))}
              <p className="text-sm">進出条件を変えると枠数が変わるため、上の部の配置と対戦カードを初期化します。保存した後に、配置と対戦カードの生成をやり直してください。</p>
            </div>
          ),
          confirmText: "OK（初期化して保存する）",
          confirmBg: "bg-orange-500 hover:bg-orange-600",
          closeText: "キャンセル",
          onConfirm: async () => { setDialog(null); await drawActionRef.current.saveSettings({ ...approved, init: true }); },
          onClose: () => setDialog(null)
        });
        return;
      }
      // 先に決勝側を初期化する（途中で失敗しても、新しい枠数に古い対戦カードが残る状態にならない）
      const initClasses = advancement.toInit.map(c => c.oldName);
      for (const step of [
        () => supabase.from('matches').delete().eq('match_type', 'tournament').in('cls', initClasses),
        () => supabase.from('entries').update({ tournamentposition: null }).in('cls', initClasses)
      ]) {
        const { error: initError } = await step();
        if (initError) {
          setDialog({ title: "設定を保存できません", message: "決勝トーナメントの配置を初期化できなかったため、保存を中止しました。通信状況を確認して、もう一度お試しください。", onClose: () => setDialog(null) });
          fetchEntries();
          fetchMatches();
          return;
        }
      }
      setMatches(prev => prev.filter(m => !(m.matchType === 'tournament' && initClasses.includes(m.cls))));
      setEntries(prev => prev.map(e => initClasses.includes(e.cls) ? { ...e, tournamentPosition: null } : e));
    }
    const savedConfig = { ...config, advancementByClass: { ...(config.advancementByClass || {}), ...advancement.carried } };

    if (renameMap.length > 0) {
      // 試合の id には "M-旧クラス名-グループ-...", "T-旧クラス名-枠-枠", "T3-旧クラス名" のように
      // クラス名がそのまま埋め込まれているため、cls列だけでなく id 自体も新しい名前に
      // 貼り替えないと、決勝トーナメントの結果参照（表彰状など）が旧クラス名のIDで
      // 試合を探しに行ってしまい見つからなくなる
      const renameIdCls = (id, oldName, newName) =>
        id === `T3-${oldName}` ? `T3-${newName}` : id.replace(`-${oldName}-`, `-${newName}-`);
      for (const [oldName, newName] of renameMap) {
        await supabase.from('entries').update({ cls: newName }).eq('cls', oldName);
        const { data: clsMatches } = await supabase.from('matches').select('id').eq('cls', oldName);
        for (const m of (clsMatches || [])) {
          const newId = renameIdCls(m.id, oldName, newName);
          await supabase.from('matches').update({ id: newId, cls: newName }).eq('id', m.id);
        }
      }
      const renameCls = (val) => renameMap.find(([o]) => o === val)?.[1] ?? val;
      setEntries(prev => prev.map(e => ({ ...e, cls: renameCls(e.cls) })));
      setMatches(prev => prev.map(m => {
        const newCls = renameCls(m.cls);
        if (newCls === m.cls) return m;
        return { ...m, cls: newCls, id: renameIdCls(m.id, m.cls, newCls) };
      }));
    }

    // 変わった項目の列だけを書き込む
    const row = configToSettingsRow(savedConfig);
    const serverRow = configToSettingsRow(server);
    const changes = Object.fromEntries(Object.entries(row).filter(([column, value]) => stableStringify(value ?? null) !== stableStringify(serverRow[column] ?? null)));
    if (Object.keys(changes).length > 0) {
      const { data: updatedRows, error } = await supabase.from('settings').update(changes).eq('id', 1).select('id');
      if (error || !updatedRows || updatedRows.length === 0) {
        setDialog({ title: "エラー", message: "設定の保存に失敗しました。詳細: " + (error ? error.message : '設定の行を更新できませんでした'), onClose: () => setDialog(null) });
        return;
      }
    }
    // 保存している間に編集が続いた項目は、編集中の値のまま残す
    settingsBaseRef.current = savedConfig;
    setConfig(savedConfig);
    setSettingsDraft(prev => pickSettings(savedConfig, prev, getChangedSettings(prev, draft)));
    setClassRows(prev => (JSON.stringify(prev.map(r => `${r.base.trim()}${r.type}`)) === JSON.stringify(draft.classes) && JSON.stringify(draft.classes) !== JSON.stringify(savedConfig.classes) ? savedConfig.classes.map(parseClassSuffix) : prev));
    setSelectedClass(prev => (savedConfig.classes.includes(prev) ? prev : savedConfig.classes[0]));
    setDrawClass(prev => (savedConfig.classes.includes(prev) ? prev : savedConfig.classes[0]));
    setDialog({ title: "保存完了", message: "大会マスタ設定をクラウドに保存しました。", onClose: () => setDialog(null) });
  };

  // 実際の試合の「試合受付～スコア入力」の時間から、1ゲームの平均所要時間を計算し、マスタ設定の
  // 「1ゲームの平均所要時間」に反映する（棄権試合や時刻未記録の試合は対象外）
  const handleApplyAverageMatchDuration = async () => {
    const stats = getGameDurationStats(matches);
    if (stats.average === null) {
      setDialog({ title: "対象なし", message: "所要時間を算出できる試合結果がまだありません（試合受付とスコア入力の両方が記録された試合が必要です）。", onClose: () => setDialog(null) });
      return;
    }
    const avg = Math.max(1, Math.round(stats.average));

    setDialog({
      title: "1ゲームの平均時間の更新",
      message: `実績のある${stats.matchCount}試合（${stats.gameCount}ゲーム）から算出した、1ゲームの平均所要時間は ${avg}分 です。マスタ設定の「1ゲームの平均所要時間」をこの値に更新します。よろしいですか？`,
      confirmText: "更新する",
      confirmBg: "bg-[#2c5f4e] hover:bg-[#1f4236]",
      onConfirm: async () => {
        if (isSupabaseConfigured) {
          const { error } = await supabase.from('settings').update({ avgmatchduration: avg }).eq('id', 1);
          if (error) {
            setDialog({ title: "エラー", message: "1ゲームの平均時間を保存できませんでした。通信状況を確認して、もう一度お試しください。", onClose: () => setDialog(null) });
            return;
          }
        }
        if (settingsBaseRef.current) settingsBaseRef.current = { ...settingsBaseRef.current, avgGameDuration: avg };
        setConfig(prev => ({ ...prev, avgGameDuration: avg }));
        setSettingsDraft(prev => ({ ...prev, avgGameDuration: avg }));
        setDialog({ title: "更新完了", message: `1ゲームの平均時間を ${avg}分 に更新しました。`, onClose: () => setDialog(null) });
      },
      onClose: () => setDialog(null)
    });
  };

  // 削除系の操作は実行前に「ローカルへバックアップしてから削除」を選べるようにする共通ダイアログ
  // （テストデータ生成のように「削除」が主目的でない操作向けに、actionLabelでボタン文言を差し替えられる）
  const confirmDestructiveAction = (title, warningText, onProceed, actionLabel = '削除') => {
    setDialog({
      title,
      message: (
        <div className="text-left space-y-4">
          <p className="text-red-800 font-bold bg-red-50 border border-red-200 rounded-lg p-3 text-sm">⚠️ {warningText}</p>
          <p className="text-sm text-gray-600">{actionLabel}する前に、念のため現在のデータをローカルにバックアップ保存できます。</p>
          <div className="flex flex-col sm:flex-row gap-2">
            <button
              onClick={async () => {
                setDialog({ title: "バックアップしています", message: "しばらくお待ちください…", onClose: () => setDialog(null) });
                if (!(await handleExportBackup())) return; // バックアップできなければ、続きの処理はしない
                setDialog(null);
                onProceed();
              }}
              className="flex-1 bg-emerald-700 hover:bg-emerald-800 text-white font-bold py-2.5 rounded-lg shadow-sm"
            >
              📥 バックアップしてから{actionLabel}
            </button>
            <button
              onClick={() => { setDialog(null); onProceed(); }}
              className="flex-1 bg-red-600 hover:bg-red-700 text-white font-bold py-2.5 rounded-lg shadow-sm"
            >
              バックアップせず{actionLabel}
            </button>
          </div>
        </div>
      ),
      onClose: () => setDialog(null)
    });
  };

  const handleDeleteAllEntries = () => {
    confirmDestructiveAction(
      "全エントリーの削除確認",
      "登録されているすべてのエントリーデータと試合結果データを削除します。本当によろしいですか？",
      async () => {
        setEntries([]);
        setMatches([]);
        setLastCourtReferees({});
        setLockedReferees({});
        if (isSupabaseConfigured) {
          await supabase.from('entries').delete().gt('created_at', '1970-01-01');
          await supabase.from('matches').delete().gt('created_at', '1970-01-01');
        }
        setDialog({ title: "削除完了", message: "すべてのエントリーおよび試合データを削除しました。", onClose: () => setDialog(null) });
      }
    );
  };

  const handleDeleteMatchResultsOnly = () => {
    confirmDestructiveAction(
      "試合結果の削除確認",
      "現在のすべての試合結果・コート進行状態を削除します（エントリーデータは保持されます）。決勝トーナメントの配置も無効になるためリセットされます。本当によろしいですか？",
      async () => {
        setMatches([]);
        setLastCourtReferees({});
        setLockedReferees({});
        // 予選結果が消える以上、それに基づく決勝トーナメントのシード配置も古いまま残すと辻褄が合わないためリセットする
        // 同着の抽選で決めた順位も、前の結果に対するものなので消す
        setEntries(prev => prev.map(e => ({ ...e, tournamentPosition: null, tieRank: null })));
        if (isSupabaseConfigured) {
          await supabase.from('matches').delete().gt('created_at', '1970-01-01');
          await supabase.from('entries').update({ tournamentposition: null, tie_rank: null }).gt('created_at', '1970-01-01');
        }
        setDialog({ title: "削除完了", message: "すべての試合結果・コート進行状態、および決勝トーナメントの配置を削除しました。", onClose: () => setDialog(null) });
      }
    );
  };

  const handleGenerateTestData = async () => {
    // ふりがな表示（コール時）も再現できるよう、クラブ名・姓・名それぞれに読みを対で持たせる
    const clubs = ['熊野バドミントン', '紀北クラブ', '松阪BC', '伊勢シャトルズ', '尾鷲バド同好会', '津フェニックス'];
    const familyNames = [
      ['佐藤', 'さとう'], ['鈴木', 'すずき'], ['高橋', 'たかはし'], ['田中', 'たなか'], ['伊藤', 'いとう'],
      ['山本', 'やまもと'], ['中村', 'なかむら'], ['小林', 'こばやし'], ['加藤', 'かとう'], ['吉田', 'よしだ'],
      ['山田', 'やまだ'], ['佐々木', 'ささき'], ['山口', 'やまぐち'], ['松本', 'まつもと'], ['井上', 'いのうえ'], ['木村', 'きむら']
    ];
    const givenNames = [
      ['太郎', 'たろう'], ['次郎', 'じろう'], ['健太', 'けんた'], ['大輔', 'だいすけ'], ['直樹', 'なおき'],
      ['拓也', 'たくや'], ['翔太', 'しょうた'], ['花子', 'はなこ'], ['美咲', 'みさき'], ['彩乃', 'あやの'],
      ['葵', 'あおい'], ['優花', 'ゆうか'], ['結衣', 'ゆい'], ['陽菜', 'ひな']
    ];

    let totalToGen = 0;
    config.classes.forEach(cls => {
      totalToGen += parseInt(testGenCounts[cls]) || 0;
    });

    if (totalToGen === 0) {
      setDialog({ title: "注意", message: "生成する組数が設定されていません。各クラスの組数を入力してください。", onClose: () => setDialog(null) });
      return;
    }

    setEntries([]);
    setMatches([]);
    setLastCourtReferees({});
    setLockedReferees({});

    if (isSupabaseConfigured) {
      await supabase.from('entries').delete().gt('created_at', '1970-01-01');
      await supabase.from('matches').delete().gt('created_at', '1970-01-01');
    }

    const newEntries = [];
    const dbPayloads = [];
    let currentIdCount = 0;

    config.classes.forEach(cls => {
      const numPerClass = parseInt(testGenCounts[cls]) || 0;
      for (let i = 1; i <= numPerClass; i++) {
        currentIdCount++;
        const newId = currentIdCount.toString().padStart(4, '0');
        const generatedPassword = Math.floor(1000 + Math.random() * 9000).toString();
        const clubName = clubs[Math.floor(Math.random() * clubs.length)];

        const [p1Last, p1LastFuri] = familyNames[Math.floor(Math.random() * familyNames.length)];
        const [p1First, p1FirstFuri] = givenNames[Math.floor(Math.random() * givenNames.length)];
        const [p2Last, p2LastFuri] = familyNames[Math.floor(Math.random() * familyNames.length)];
        const [p2First, p2FirstFuri] = givenNames[Math.floor(Math.random() * givenNames.length)];
        const p1 = `${p1Last}${p1First}`;
        const p2 = `${p2Last}${p2First}`;

        const pairFeeCategory = Math.random() > 0.4 ? '一般' : '高校生まで';

        const entryObj = {
          id: newId,
          cls: cls,
          contact: `090-${Math.floor(1000 + Math.random() * 9000)}-${Math.floor(1000 + Math.random() * 9000)}`,
          club: clubName,
          p1Name: p1,
          p1LastName: p1Last,
          p1FirstName: p1First,
          p1LastFurigana: p1LastFuri,
          p1FirstFurigana: p1FirstFuri,
          p1Club: clubName,
          p1Fee: pairFeeCategory,
          p2Name: p2,
          p2LastName: p2Last,
          p2FirstName: p2First,
          p2LastFurigana: p2LastFuri,
          p2FirstFurigana: p2FirstFuri,
          p2Club: clubName,
          p2Fee: pairFeeCategory,
          feeCategory: pairFeeCategory,
          password: generatedPassword,
          checkedIn: false,
          group: '未割り当て',
          tournamentPosition: null
        };

        newEntries.push(entryObj);

        dbPayloads.push({
          id: newId,
          cls: cls,
          contact: entryObj.contact,
          club: clubName,
          p1name: p1,
          p1lastname: p1Last,
          p1firstname: p1First,
          p1lastfurigana: p1LastFuri,
          p1firstfurigana: p1FirstFuri,
          p1club: clubName,
          p1fee: pairFeeCategory,
          p2name: p2,
          p2lastname: p2Last,
          p2firstname: p2First,
          p2lastfurigana: p2LastFuri,
          p2firstfurigana: p2FirstFuri,
          p2club: clubName,
          p2fee: pairFeeCategory,
          password: generatedPassword,
          checkedin: false,
          group: '未割り当て',
          tournamentposition: null
        });
      }
    });

    // 同一クラス内で同じクラブが複数組になった場合、自動振り分けの同門回避ロジックを
    // テストで確認できるよう、ランダムにクラブ内順位（1番手、2番手…）を割り振る
    const idsByClsClub = new Map();
    newEntries.forEach(ent => {
      const key = `${ent.cls}__${ent.club}`;
      if (!idsByClsClub.has(key)) idsByClsClub.set(key, []);
      idsByClsClub.get(key).push(ent.id);
    });
    const clubRankById = new Map();
    idsByClsClub.forEach(ids => {
      if (ids.length < 2) return;
      [...ids].sort(() => Math.random() - 0.5).forEach((id, idx) => clubRankById.set(id, idx + 1));
    });
    newEntries.forEach(ent => { ent.clubRank = clubRankById.get(ent.id) ?? null; });
    dbPayloads.forEach(payload => { payload.club_rank = clubRankById.get(payload.id) ?? null; });

    setEntries(newEntries);

    if (isSupabaseConfigured && dbPayloads.length > 0) {
      await supabase.from('entries').insert(dbPayloads);
    }

    setDialog({
      title: "テストデータ作成完了",
      message: `※既存データを全削除（クリア）した上で、新たに合計 ${newEntries.length} 組のテストエントリーを作成しました。`,
      onClose: () => setDialog(null)
    });
  };

  // 全項目を含むエントリーを、DBから取り直して返す（取得できなければnull）。画面のエントリーは、ログイン後の取得に
  // 失敗していると連絡先・パスワードが含まれていないため、そのまま書き出すと、復元したときに情報を失う
  const loadFullEntries = async () => {
    if (!isSupabaseConfigured) return entries;
    try {
      const { data, error } = await supabase.from('entries').select('*').order('created_at', { ascending: true }).order('id', { ascending: true });
      if (error || !data || (data.length === 0 && entries.length > 0)) return null;
      return data.map(mapEntryRow);
    } catch (err) {
      console.error('エントリーの全項目の取得に失敗しました:', err);
      return null;
    }
  };
  // 連絡先・パスワードなどが揃っていないエントリーを、編集・書き出しに使わせない
  const ensureFullEntries = () => {
    if (!isSupabaseConfigured || entriesFullRef.current || entries.length === 0) return true;
    setDialog({ title: "エントリーの情報を取得できていません", message: "連絡先・区分などの項目をまだ取得できていません（このまま続けると、空欄や誤った区分で保存されます）。通信状況を確認して、少し待ってからもう一度お試しください。", onClose: () => setDialog(null) });
    fetchEntries();
    return false;
  };

  // 返り値：保存できたらtrue
  const handleExportBackup = async () => {
    const fullEntries = await loadFullEntries();
    if (!fullEntries) {
      setDialog({ title: "バックアップできません", message: "連絡先・パスワードを含むエントリーの全項目を取得できなかったため、バックアップファイルを作成しませんでした。通信状況を確認して、もう一度お試しください。", onClose: () => setDialog(null) });
      return false;
    }
    const backupData = {
      version: '1.0',
      exportDate: new Date().toISOString(),
      config: config,
      entries: fullEntries,
      matches: matches,
      lastCourtReferees: lastCourtReferees,
      // コートに置いた時点で確定した審判（復元したときに、同じ審判になるようにする）
      lockedReferees: Object.fromEntries(Object.entries(lockedReferees).filter(([id]) => matches.some(m => m.id === id)))
    };

    const jsonStr = JSON.stringify(backupData, null, 2);
    const blob = new Blob([jsonStr], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    
    const now = new Date();
    const dateStr = `${now.getFullYear()}${(now.getMonth()+1).toString().padStart(2,'0')}${now.getDate().toString().padStart(2,'0')}_${now.getHours().toString().padStart(2,'0')}${now.getMinutes().toString().padStart(2,'0')}`;
    
    link.href = url;
    link.download = `badminton_backup_${dateStr}.json`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
    return true;
  };

  const handleImportBackup = (event) => {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const data = JSON.parse(e.target.result);
        if (!data || !data.config || !Array.isArray(data.entries) || !Array.isArray(data.matches)) {
          throw new Error('バックアップファイルのフォーマットが正しくありません。');
        }

        const isMissingPersonalInfo = data.entries.length > 0 && data.entries.every(ent => !ent.contact && !ent.password);
        setDialog({
          title: "バックアップ復元の確認",
          message: (
            <div className="text-left space-y-3">
              {isMissingPersonalInfo && (
                <p className="text-red-800 font-bold bg-red-50 border border-red-200 rounded-lg p-3 text-sm">⚠️ このファイルには、連絡先とパスワードが1件も入っていません（正しく作成できなかったバックアップの可能性があります）。復元すると、現在の連絡先・パスワード・区分などが失われます。</p>
              )}
              <p>現在のすべての設定・エントリー・試合結果データを上書き復元します。本当によろしいですか？</p>
            </div>
          ),
          confirmText: "復元する",
          confirmBg: "bg-[#2c5f4e] hover:bg-[#1f4236]",
          onConfirm: async () => {
            setLoading(true);
            const restoredLocks = data.lockedReferees || {};

            if (isSupabaseConfigured) {
              // 保存に失敗したら、その時点で中止して知らせる
              let step = '大会設定の保存';
              let dataChanged = false;
              const ensureSaved = ({ error }) => { if (error) throw new Error(error.message); };
              try {
                const payloadSettings = {
                  id: 1,
                  title: data.config.title,
                  date: data.config.date,
                  timeopen: data.config.timeOpen,
                  timereception: data.config.timeReception,
                  timestart: data.config.timeStart,
                  venue: data.config.venue,
                  entrystartdate: data.config.entryStartDate,
                  deadline: data.config.deadline,
                  notes: data.config.notes,
                  announcement: data.config.announcement,
                  contactphone: data.config.contactPhone,
                  orgname: data.config.orgName,
                  chiefname: data.config.chiefName,
                  sealimageurl: data.config.sealImageUrl,
                  certtemplate: data.config.certTemplate,
                  certfont: data.config.certFont,
                  sponsors: data.config.sponsors,
                  classes: data.config.classes,
                  courts: data.config.courts,
                  maincourts: data.config.mainCourts || {},
                  fees: data.config.fees,
                  advancementcondition: serializeAdvancement(data.config),
                  avgmatchduration: data.config.avgGameDuration,
                  lunchbreakstart: data.config.lunchBreakStart,
                  lunchbreakend: data.config.lunchBreakEnd,
                  adminidletimeoutminutes: data.config.adminIdleTimeoutMinutes,
                  matchrules: data.config.matchRules
                };

                // 失敗しても元のデータが残るよう、削除より先に大会設定を保存する
                ensureSaved(await supabase.from('settings').upsert(payloadSettings));

                step = 'これまでのエントリーの削除';
                ensureSaved(await supabase.from('entries').delete().gt('created_at', '1970-01-01'));
                dataChanged = true;
                step = 'これまでの試合の削除';
                ensureSaved(await supabase.from('matches').delete().gt('created_at', '1970-01-01'));

                step = 'エントリーの保存';
                if (data.entries.length > 0) {
                  const dbEntries = data.entries.map(ent => ({
                    id: ent.id,
                    cls: ent.cls,
                    contact: ent.contact,
                    email: ent.email,
                    club: ent.club,
                    p1name: ent.p1Name,
                    p1lastname: ent.p1LastName,
                    p1firstname: ent.p1FirstName,
                    p1lastfurigana: ent.p1LastFurigana,
                    p1firstfurigana: ent.p1FirstFurigana,
                    p1club: ent.p1Club,
                    p1fee: ent.p1Fee,
                    p2name: ent.p2Name,
                    p2lastname: ent.p2LastName,
                    p2firstname: ent.p2FirstName,
                    p2lastfurigana: ent.p2LastFurigana,
                    p2firstfurigana: ent.p2FirstFurigana,
                    p2club: ent.p2Club,
                    p2fee: ent.p2Fee,
                    password: ent.password,
                    checkedin: ent.checkedIn,
                    group: ent.group,
                    tournamentposition: ent.tournamentPosition,
                    club_rank: ent.clubRank ?? null,
                    tie_rank: ent.tieRank ?? null
                  }));
                  ensureSaved(await supabase.from('entries').insert(dbEntries));
                }

                step = '試合の保存';
                if (data.matches.length > 0) {
                  const dbMatches = data.matches.map(m => ({
                    id: m.id,
                    cls: m.cls,
                    group_name: m.group,
                    match_type: m.matchType,
                    court_number: m.courtNumber,
                    team1_id: m.team1Id,
                    team2_id: m.team2Id,
                    team1_score: m.team1Score,
                    team2_score: m.team2Score,
                    match_rule: m.matchRule || null,
                    game_scores: m.gameScores || [],
                    forfeit_winner_id: m.forfeitWinnerId || null,
                    status: m.status,
                    match_order: m.matchOrder,
                    match_no: m.matchNo || null,
                    in_progress_at: m.inProgressAt || null,
                    completed_at: m.completedAt || null,
                    manual_referee: m.manualReferee || null,
                    locked_referee: restoredLocks[m.id] || null
                  }));
                  let result = await supabase.from('matches').insert(dbMatches);
                  // 確定した審判を保存する列が無いデータベースでは、その列を除いて保存し直す
                  if (result.error && /locked_referee/.test(result.error.message || '')) {
                    result = await supabase.from('matches').insert(dbMatches.map(({ locked_referee, ...row }) => row));
                  }
                  ensureSaved(result);
                }
              } catch (err) {
                console.error('バックアップの復元に失敗しました:', err);
                setLoading(false);
                setDialog({
                  title: "復元に失敗しました",
                  message: `「${step}」で失敗しました（${err.message}）。${dataChanged ? 'データベースは復元の途中の状態です。' : 'エントリーと試合のデータは変更していません。'}通信状況を確認して、同じファイルでもう一度復元してください。`,
                  onClose: () => setDialog(null)
                });
                return;
              }
            }

            replaceAllSettings({ ...data.config, classes: data.config.classes || [], sponsors: data.config.sponsors || [] });
            setEntries(data.entries);
            setMatches(data.matches);
            setLastCourtReferees(data.lastCourtReferees || {});
            // 復元した確定審判は保存済みとして扱う（切り替え前の内容が書き戻されないようにする）
            lockedSyncRef.current = Object.fromEntries(Object.entries(restoredLocks).map(([id, ref]) => [id, JSON.stringify(ref)]));
            setLockedReferees(restoredLocks);

            setLoading(false);
            setDialog({ title: "復元完了", message: `バックアップデータからの復元が完了しました！（エントリー${data.entries.length}組、試合${data.matches.length}件）`, onClose: () => setDialog(null) });
          },
          onClose: () => setDialog(null)
        });
      } catch (err) {
        console.error("Backup import error:", err);
        setDialog({ title: "復元エラー", message: "バックアップファイルの読み込みに失敗しました。詳細: " + err.message, onClose: () => setDialog(null) });
      }
    };
    reader.readAsText(file);
    event.target.value = '';
  };

  const handleDragStart = (e, entryId) => { e.dataTransfer.setData('text/plain', entryId); };
  // ドラッグ中の試合IDを保持しておき、コート枠の「このクラスのメインコートか」の
  // 色分けハイライトをドラッグ中にリアルタイムで出せるようにする
  // （HTML5 Drag and DropのdataTransferはセキュリティ上dragover中に中身を読めないため）
  const [draggingMatchId, setDraggingMatchId] = useState(null);
  const handleMatchDragStart = (e, matchId) => { e.dataTransfer.setData('text/match-id', matchId); setDraggingMatchId(matchId); };
  const handleMatchDragEnd = () => setDraggingMatchId(null);
  const handleDragOver = (e) => { e.preventDefault(); };

  // ---- タップ操作によるモバイル向け移動（PCのドラッグ&ドロップと並行して利用可能） ----
  const [tapMoveSelection, setTapMoveSelection] = useState(null); // { kind: 'entry'|'match', id, label }

  // 「審判」バッジのツールチップ。PCはホバーで表示するが、スマホ等タッチ操作の端末では
  // ホバーが効かないため、タップで開閉できるようにキーで管理する（同じキーを再タップで閉じる）
  const [refTooltipOpenKey, setRefTooltipOpenKey] = useState(null);
  useEffect(() => {
    if (!refTooltipOpenKey) return;
    const closeOnOutsideClick = () => setRefTooltipOpenKey(null);
    document.addEventListener('click', closeOnOutsideClick);
    return () => document.removeEventListener('click', closeOnOutsideClick);
  }, [refTooltipOpenKey]);

  const toggleTapSelect = (kind, id, label) => (e) => {
    e.stopPropagation();
    setTapMoveSelection(prev => (prev && prev.kind === kind && prev.id === id) ? null : { kind, id, label });
  };

  // ---- 審判の手動変更 ----
  // { matchId, role: 'main'|'line' } … どの試合のどの役割を変更中かを保持する
  const [refereeEditModal, setRefereeEditModal] = useState(null);

  // ---- エントリー管理のExcelインポート：列の対応確認 ----
  // { headerRow, rows, columnMap } … アップロードされたExcelの見出し行・データ行・
  // 自動判定した（または管理者が修正した）列の対応表を保持する
  const [importMapping, setImportMapping] = useState(null);

  // 手動で選んだ審判をmatchesテーブルに保存する（IDのみ保持し、表示名は毎回解決する）。
  // lockedRefereesにも即時反映し、他試合の占有判定（getAllOccupiedRefereeIds）に
  // すぐ反映されるようにする
  const setManualReferee = async (matchId, role, candidateId) => {
    const targetMatch = matches.find(m => m.id === matchId);
    if (!targetMatch) return;
    // 初めて手動変更する場合は、変更しない側の役割を現在の自動計算値で固定してから
    // 該当役割だけを差し替える（そうしないと未変更側が「未設定」＝本部スタッフ扱いになってしまう）
    const current = targetMatch.manualReferee || (() => {
      const auto = getRefereeForMatch(targetMatch);
      return { mainId: auto.mainId || 'STAFF', lineId: auto.lineId || 'STAFF' };
    })();
    const nextManual = {
      mainId: role === 'main' ? candidateId : current.mainId,
      lineId: role === 'line' ? candidateId : current.lineId
    };
    const updated = matches.map(m => m.id === matchId ? { ...m, manualReferee: nextManual } : m);
    setMatches(updated);
    const resolved = getRefereeForMatch({ ...targetMatch, manualReferee: nextManual });
    setLockedReferees(prev => ({ ...prev, [matchId]: resolved }));
    if (isSupabaseConfigured) {
      await supabase.from('matches').update({ manual_referee: nextManual }).eq('id', matchId);
    }
    setRefereeEditModal(null);
  };

  // 手動変更を解除し、自動計算に戻す
  const resetManualReferee = async (matchId) => {
    const updated = matches.map(m => m.id === matchId ? { ...m, manualReferee: null } : m);
    setMatches(updated);
    setLockedReferees(prev => {
      const next = { ...prev };
      delete next[matchId];
      return next;
    });
    if (isSupabaseConfigured) {
      await supabase.from('matches').update({ manual_referee: null }).eq('id', matchId);
    }
    setRefereeEditModal(null);
  };

  // 予選の組分けを変えると、そのクラスの対戦カードを作り直すことになる。
  // 1試合でも始まっていれば（コートに配置、または結果を入力）、結果が失われるため変更させない
  const hasClassMatchStarted = (cls) => matches.some(m => m.cls === cls && (m.status !== 'waiting' || m.courtNumber !== null || isMatchScored(m)));
  // 確認ダイアログを表示している間に状態が変わることがあるため、「はい」を押した時点の最新の処理を呼び出せるようにする
  const drawActionRef = useRef({});
  drawActionRef.current.saveSettings = handleSaveSettings;

  const showRegroupBlocked = (cls) => setDialog({
    title: "グループ変更不可",
    message: `【${cls}】は試合が始まっている（コートに配置、または結果が入力されている）ため、組分けを変更できません。変更すると対戦カードが作り直され、結果が失われます。欠場する組は「棄権」で処理してください。組分けをやり直す場合は、先に結果の取り消し（スコア解除）とコート配置の解除をしてください。`,
    onClose: () => setDialog(null)
  });

  const confirmRegroup = (cls, run) => setDialog({
    title: "予選の対戦カードを作り直します",
    message: `【${cls}】の対戦カードは作成済みですが、まだ試合は始まっていません。組分けを変更すると、このクラスの対戦カードを作り直します（試合番号も振り直されます）。よろしいですか？`,
    confirmText: "変更して作り直す",
    confirmBg: "bg-orange-500 hover:bg-orange-600",
    onConfirm: async () => { setDialog(null); await run(); },
    onClose: () => setDialog(null)
  });

  const moveEntryToGroup = async (entryId, targetGroup, confirmed = false) => {
    if (!entryId) return;
    const targetEntry = entries.find(ent => ent.id === entryId);
    if (targetEntry && targetEntry.group === targetGroup) return;
    // 予選リーグが終了済みのクラスでグループ編成を変更すると、対戦カードが再生成されて
    // 既に完了している予選・決勝の結果が失われてしまうため、変更自体を禁止する
    if (targetEntry && isLeagueComplete(targetEntry.cls)) {
      setDialog({
        title: "グループ変更不可",
        message: `【${targetEntry.cls}】は予選リーグが終了済みのため、グループ編成を変更できません。変更すると対戦カードが再生成され、既存の結果が失われます。`,
        onClose: () => setDialog(null)
      });
      return;
    }
    if (targetEntry && hasClassMatchStarted(targetEntry.cls)) {
      showRegroupBlocked(targetEntry.cls);
      return;
    }
    if (targetEntry && !confirmed && matches.some(m => m.cls === targetEntry.cls)) {
      setTapMoveSelection(null);
      confirmRegroup(targetEntry.cls, () => drawActionRef.current.moveEntryToGroup(entryId, targetGroup, true));
      return;
    }
    if (targetEntry && matches.some(m => m.cls === targetEntry.cls) && !(await ensureClassNotStarted(targetEntry.cls))) return;
    const updatedEntries = entries.map(ent => ent.id === entryId ? { ...ent, group: targetGroup } : ent);
    setEntries(updatedEntries);

    // タップで選択中のエントリーをドラッグでも移動できてしまうため、移動できたらタップ選択を解除する
    setTapMoveSelection(prev => (prev && prev.kind === 'entry' && prev.id === entryId) ? null : prev);

    if (isSupabaseConfigured) {
      await supabase.from('entries').update({ group: targetGroup }).eq('id', entryId);
    }

    if (targetEntry) {
      await generateLeagueMatches(targetEntry.cls, updatedEntries);
    }
  };

  drawActionRef.current.moveEntryToGroup = moveEntryToGroup;

  const handleDrop = async (e, targetGroup) => {
    e.preventDefault();
    const entryId = e.dataTransfer.getData('text/plain');
    if (!entryId) return;
    await moveEntryToGroup(entryId, targetGroup);
  };

  const handleGroupZoneTap = (targetGroup) => async () => {
    if (!tapMoveSelection || tapMoveSelection.kind !== 'entry') return;
    const entryId = tapMoveSelection.id;
    setTapMoveSelection(null);
    await moveEntryToGroup(entryId, targetGroup);
  };

  // コートへの配置を、操作した順に1件ずつDBへ反映するための待ち行列
  const courtMoveQueueRef = useRef(Promise.resolve());
  // コートへ置く前に、DBの最新の状態で置けるかを確かめる。2台が同時に同じコートへ置くと、片方の試合が画面に出なくなるため。
  // knownIds＝この端末が押し出すつもりの（コール前の）試合。置けない場合は理由、置けるならreasonがnull
  const checkCourtAvailable = async (targetMatch, courtNum, knownIds) => {
    const [onCourt, target] = await Promise.all([
      supabase.from('matches').select('id,status').eq('court_number', courtNum),
      supabase.from('matches').select('*').eq('id', targetMatch.id).maybeSingle()
    ]);
    if (onCourt.error || target.error) return { reason: '現在のコートの状況を確認できませんでした。通信状況を確認して、もう一度配置してください。' };
    const row = target.data;
    if (!row) return { reason: 'この試合は、他の端末で削除されています。' };
    const sameCourt = row.court_number == null ? targetMatch.courtNumber == null : Number(row.court_number) === Number(targetMatch.courtNumber);
    if (!sameCourt || row.status !== targetMatch.status) return { row, reason: 'この試合は、他の端末で既に配置または進行されています。' };
    const occupied = (onCourt.data || []).some(m => m.id !== targetMatch.id && m.status !== 'completed' && !(knownIds.includes(m.id) && m.status === 'calling'));
    if (occupied) return { row, reason: `第${courtNum}コートには、他の端末で別の試合が配置されています。` };
    return { row, reason: null };
  };
  const showCourtConflict = (reason) => {
    setDialog({ title: "コートへ配置できません", message: `${reason}最新の状態を表示します。`, onClose: () => setDialog(null) });
    fetchEntries();
    fetchMatches();
  };

  // approved：審判の割当を確認済みの場合の、確認した内容 { notes, courtNumber, status }
  const moveMatchToCourt = async (matchId, courtNum, approved = null) => {
    const targetMatch = matches.find(m => m.id === matchId);
    if (!targetMatch) return;
    // 確認している間に、他の端末でこの試合が配置・進行された
    if (approved && (approved.courtNumber !== targetMatch.courtNumber || approved.status !== targetMatch.status)) {
      showCourtConflict('この試合は、他の端末で既に配置または進行されています。');
      return;
    }

    // 既に同じコートにある試合を、同じコートへ置き直しても何も変わらない
    if (courtNum !== null && targetMatch.courtNumber !== null && Number(targetMatch.courtNumber) === Number(courtNum)) return;
    // コートに置かれた試合を別のコートへ移せるのは、コール前だけ。試合済の試合を移すと、移動先でコール前の試合が
    // 待機に戻り、審判（直前の試合の勝者・敗者）が2つのコートに重複して割り当てられてしまう
    if (courtNum !== null && targetMatch.courtNumber !== null && targetMatch.status !== 'calling') return;
    // コートに置かれた（まだコール前の）試合を、別のコートへ移動する場合。移動元のコートでの「使用中」や審判の確定は、
    // 移動先の判定に持ち込まず、移動先のコートで審判を決め直す
    const isMovingBetweenCourts = courtNum !== null && targetMatch.courtNumber !== null && targetMatch.status !== 'completed';

    // 未受付のペアが含まれる試合はコートへ配置できない（審判の判定より先に、未受付であることを知らせる）
    if (courtNum !== null) {
      const uncheckedNames = [targetMatch.team1Id, targetMatch.team2Id]
        .map(id => entries.find(e => String(e.id) === String(id)))
        .filter(ent => ent && !ent.checkedIn)
        .map(ent => `「${getTeamNameWithClub(ent.id)}」`);
      if (uncheckedNames.length > 0) {
        setDialog({
          title: "未受付エラー",
          message: `${uncheckedNames.join('、')}は未受付です。受付処理を行ってから、コートへ配置してください。`,
          onClose: () => setDialog(null)
        });
        return;
      }
    }

    const busyMap = getBusyTeamDetails(matchId);
    const team1Busy = busyMap.get(String(targetMatch.team1Id));
    const team2Busy = busyMap.get(String(targetMatch.team2Id));

    const checkTeamBusy = (busyInfo, teamId) => {
      if (!busyInfo) return null;

      if (busyInfo.role === '試合進行中') {
        const teamName = getTeamNameWithClub(teamId);
        return `「${teamName}」は現在 第${busyInfo.court}コート で【試合進行中】です。同時に複数コートへ配置することはできません。`;
      }

      if (busyInfo.role === '審判担当中') {
        if (Number(busyInfo.court) !== Number(courtNum)) {
          const teamName = getTeamNameWithClub(teamId);
          return `「${teamName}」は 第${busyInfo.court}コート の【審判予定ペア】です。審判を務める前に別のコート（第${courtNum}コート）へ配置することはできません。`;
        }
      }

      return null;
    };

    const err1 = checkTeamBusy(team1Busy, targetMatch.team1Id);
    if (err1) {
      setDialog({ title: "コート配置不可", message: err1, onClose: () => setDialog(null) });
      return;
    }

    const err2 = checkTeamBusy(team2Busy, targetMatch.team2Id);
    if (err2) {
      setDialog({ title: "コート配置不可", message: err2, onClose: () => setDialog(null) });
      return;
    }

    const currentActiveOnCourt = getActiveMatchForCourt(courtNum);
    if (currentActiveOnCourt && (currentActiveOnCourt.status === 'in_progress' || currentActiveOnCourt.status === 'recepted')) {
      setDialog({ title: "ドロップ不可", message: "進行中のコートには新しい試合をドラッグ割り当てできません。コート解除またはスコア確定を行ってください。", onClose: () => setDialog(null) });
      return;
    }

    // 同クラス内の別グループへの依頼は原則の範囲内として無警告で進めるが、
    // 他クラスへの応援依頼や本部スタッフ対応が必要になる場合は、配置前に管理者へ確認を求める
    if (courtNum !== null) {
      const wouldBeRef = getRefereeForMatch({ ...targetMatch, courtNumber: courtNum, manualReferee: null }, undefined, undefined, { ignoreLocked: true, ignoreMatchId: matchId });
      // 確認している間に状況が変わり、審判の割当が変わった場合は、もう一度確認する
      const notes = JSON.stringify(wouldBeRef.substitutionNotes || []);
      if (wouldBeRef.substitutionNotes && wouldBeRef.substitutionNotes.length > 0 && !(approved && approved.notes === notes)) {
        setDialog({
          title: "審判の割当を確認してください",
          message: (
            <div className="text-left space-y-2">
              <div className="text-amber-800 bg-amber-50 border border-amber-200 rounded-lg p-3 text-sm space-y-1">
                {wouldBeRef.substitutionNotes.map((note, i) => <div key={i}>⚠️ {note}</div>)}
              </div>
              <div className="text-sm text-gray-600">このままコートへ配置してよろしいですか？</div>
            </div>
          ),
          confirmText: "配置する",
          confirmBg: "bg-orange-500 hover:bg-orange-600",
          // 確認した時点の最新の状態で、初めから判定し直す
          onConfirm: () => { setDialog(null); drawActionRef.current.moveMatchToCourt(matchId, courtNum, { notes, courtNumber: targetMatch.courtNumber, status: targetMatch.status }); },
          onClose: () => setDialog(null)
        });
        return;
      }
    }

    performMove();

    async function performMove() {
      const displacedIds = [];
      const displacedCompleted = [];
      let updatedTargetMatch = null;
      // 別のコートへ移す場合、移動元のコートには、この試合を置いたときに押し出した試合済の試合を戻す。
      // 戻さないと移動元のコートが空きになり、直前の試合の勝者・敗者が次の審判になる流れが切れてしまう（コート解除と同じ扱い）
      const sourceCourt = isMovingBetweenCourts ? targetMatch.courtNumber : null;
      const restoreCandidate = sourceCourt !== null && displacedCourtMatch[sourceCourt]
        ? matches.find(m => m.id === displacedCourtMatch[sourceCourt])
        : null;
      const restoredId = restoreCandidate && restoreCandidate.courtNumber === null && restoreCandidate.status === 'completed' &&
        !matches.some(m => m.id !== matchId && Number(m.courtNumber) === Number(sourceCourt) && m.status !== 'completed')
        ? restoreCandidate.id : null;
      const updated = matches.map(m => {
        if (m.id === restoredId) return { ...m, courtNumber: sourceCourt };
        if (Number(m.courtNumber) === Number(courtNum) && m.id !== matchId) {
          // 完了済みの試合がそのコートに残ったままだと、「そのコートの最新完了試合」の判定が
          // 試合順（matchOrder）頼みになり、実際の完了順と食い違って古い審判予定が復活してしまう。
          // 新しい試合を配置する時点でコート番号を外し、そのコートの完了履歴を1件に保つ
          if (m.status === 'completed') {
            displacedCompleted.push(m.id);
            return { ...m, courtNumber: null };
          }
          displacedIds.push(m.id);
          return { ...m, courtNumber: null, status: 'waiting', inProgressAt: null, manualReferee: null };
        }
        if (m.id === matchId) {
          const isScored = isMatchScored(m);
          updatedTargetMatch = {
            ...m,
            courtNumber: courtNum,
            status: courtNum ? (isScored ? 'completed' : 'calling') : (isScored ? 'completed' : 'waiting'),
            // 別のコートへ移す場合、手動で変えた審判は前のコートでの判断なので、引き継がない
            ...(isMovingBetweenCourts ? { manualReferee: null } : {})
          };
          return updatedTargetMatch;
        }
        return m;
      });

      setMatches(updated);

      // このコートから完了済みの試合を押し出した場合、コート解除で元に戻せるよう記録しておく
      if (courtNum !== null) {
        if (displacedCompleted.length > 0) {
          setDisplacedCourtMatch(prev => ({ ...prev, [courtNum]: displacedCompleted[0] }));
        } else {
          setDisplacedCourtMatch(prev => {
            if (!(courtNum in prev)) return prev;
            const next = { ...prev };
            delete next[courtNum];
            return next;
          });
        }
      }

      // タップで選択中の試合をドラッグでも移動できてしまうため、移動できたらタップ選択を解除する。
      // 解除し忘れると、実際は配置済みなのに「選択中」バナーが残り続けてドラッグが失敗したように見えてしまう
      setTapMoveSelection(prev => (prev && prev.kind === 'match' && prev.id === matchId) ? null : prev);

      // 実際にコートへ割り当てられた瞬間の審判割り当てを固定する。押し出された試合のロックは解除し、再割当時に再計算させる
      if (courtNum !== null && updatedTargetMatch) {
        const decidedRef = getRefereeForMatch(updatedTargetMatch, undefined, undefined, { ignoreLocked: true, ignoreMatchId: matchId });
        setLockedReferees(prev => {
          const next = { ...prev, [matchId]: decidedRef };
          displacedIds.forEach(id => delete next[id]);
          return next;
        });
      }

      if (isSupabaseConfigured && courtNum !== null) {
        const moving = movingMatchIdsRef.current;
        const movingIds = [matchId, ...displacedIds];
        movingIds.forEach(id => moving.set(id, (moving.get(id) || 0) + 1));
        const finishMoving = () => {
          movingIds.forEach(id => { if (moving.get(id) > 1) moving.set(id, moving.get(id) - 1); else moving.delete(id); });
          setLockedReferees(prev => ({ ...prev })); // 見送っていた確定審判の書き込みを行う
        };
        const turn = courtMoveQueueRef.current.then(async () => {
          await waitForMatchWrites();
          const check = await checkCourtAvailable(targetMatch, courtNum, displacedIds);
          if (check.reason) {
            // 画面を、配置する前の状態に戻す（確定審判も、DBにある内容・押し出す前の内容に戻す）
            const restored = matches.filter(m => m.id === matchId || m.id === restoredId || displacedIds.includes(m.id) || displacedCompleted.includes(m.id));
            setMatches(prev => prev.map(m => restored.find(r => r.id === m.id) || m));
            setLockedReferees(prev => {
              const next = { ...prev };
              if (check.row && check.row.court_number != null && check.row.locked_referee) next[matchId] = check.row.locked_referee;
              else delete next[matchId];
              displacedIds.forEach(id => { if (lockedReferees[id]) next[id] = lockedReferees[id]; });
              return next;
            });
            showCourtConflict(check.reason);
            return;
          }
          await saveMove();
          if (restoredId) {
            setDisplacedCourtMatch(prev => {
              if (prev[sourceCourt] !== restoredId) return prev;
              const next = { ...prev };
              delete next[sourceCourt];
              return next;
            });
          }
          // 確かめてから書き込むまでの間に、他の端末も同じコートへ置いた場合は、後から気づいた側が待機に戻す
          const { data: after, error: afterError } = await supabase.from('matches').select('id,status').eq('court_number', courtNum);
          if (afterError || !(after || []).some(m => m.id !== matchId && m.status !== 'completed') || !after.some(m => m.id === matchId && m.status === 'calling')) return;
          await supabase.from('matches').update({ court_number: null, status: 'waiting', ...getWaitingClearColumns() }).eq('id', matchId).eq('status', 'calling');
          setMatches(prev => prev.map(m => m.id === matchId ? { ...m, courtNumber: null, status: 'waiting', inProgressAt: null, manualReferee: null } : m));
          setLockedReferees(prev => {
            const next = { ...prev };
            delete next[matchId];
            return next;
          });
          showCourtConflict(`第${courtNum}コートへ、他の端末が同時に別の試合を配置したため、この試合は待機に戻しました。`);
        });
        courtMoveQueueRef.current = turn.catch(() => {}).then(finishMoving);
        await turn;
      }

      async function saveMove() {
        // 最優先でこの試合自身の割当を反映する。後片付け（押し出された試合の解除）が
        // 何らかの理由で失敗しても、肝心の割当だけは反映されない…という事態を避けるため
        await supabase.from('matches').update({
          court_number: courtNum,
          status: courtNum ? (isMatchScored(targetMatch) ? 'completed' : 'calling') : (isMatchScored(targetMatch) ? 'completed' : 'waiting'),
          ...(isMovingBetweenCourts ? { manual_referee: null } : {})
        }).eq('id', matchId);

        try {
          for (const id of displacedIds) {
            await supabase.from('matches').update({ court_number: null, status: 'waiting', ...getWaitingClearColumns() }).eq('id', id).eq('status', 'calling');
          }
          for (const id of displacedCompleted) {
            await supabase.from('matches').update({ court_number: null }).eq('id', id);
          }
          // 移動元のコートへ戻す（他の端末が既に別のコートへ置いていれば、そのままにする）
          if (restoredId) {
            await supabase.from('matches').update({ court_number: sourceCourt }).eq('id', restoredId).is('court_number', null).eq('status', 'completed');
          }
        } catch (err) {
          console.error('コート割当の後片付け処理に失敗しました:', err);
        }
      }
    }
  };

  drawActionRef.current.moveMatchToCourt = moveMatchToCourt;

  const handleCourtDrop = async (e, courtNum) => {
    e.preventDefault();
    const matchId = e.dataTransfer.getData('text/match-id');
    setDraggingMatchId(null);
    if (!matchId) return;
    await moveMatchToCourt(matchId, courtNum);
  };

  // 空きコートのみタップ配置に対応（配置済みコートの入れ替えは従来通りドラッグ操作を使用）
  const handleCourtZoneTap = (courtNum) => async () => {
    if (!tapMoveSelection || tapMoveSelection.kind !== 'match') return;
    const matchId = tapMoveSelection.id;
    setTapMoveSelection(null);
    await moveMatchToCourt(matchId, courtNum);
  };

  const handleMatchStatusChange = async (matchId, newStatus) => {
    // 「試合受付」（in_progress開始）の時刻を記録し、スコア入力完了時刻との差分から
    // 実際の試合所要時間を平均試合時間の算出に使えるようにする
    const targetMatch = matches.find(m => m.id === matchId);
    if (!targetMatch || !(await ensureMatchUnchanged(targetMatch))) return;
    const inProgressAt = newStatus === 'in_progress' ? new Date().toISOString() : undefined;
    setMatches(prev => prev.map(m => m.id === matchId ? { ...m, status: newStatus, ...(inProgressAt ? { inProgressAt } : {}) } : m));
    if (isSupabaseConfigured) {
      await supabase.from('matches').update({ status: newStatus, ...(inProgressAt ? { in_progress_at: inProgressAt } : {}) }).eq('id', matchId);
    }
  };

  // 決勝トーナメントの枠を変えたときに、まだ試合が始まっていない決勝トーナメントの対戦カードを、新しい配置で作り直す。
  // 不戦勝で上の段へ進んでいる組は、元の位置（その段の最も左の1回戦の枠）へ戻してから、配置し直す
  // change: { entryId, position }（positionがnullなら「未配置に戻す」）
  const rebuildTournamentWithChange = async (cls, change) => {
    if (!(await ensureAdvancementSaved(cls)) || !(await ensureClassNotStarted(cls, 'tournament'))) return;
    // 上の段にいる組を、その段が受け持つ1回戦の枠のうち、空いている最も左の枠へ戻す
    // （動かす先の枠や、他の組がいる枠とは重ならないようにする。重なると、画面では空きに見える枠にいた組が押し出されてしまう）
    const taken = new Set();
    if (change.position != null && change.position < 100) taken.add(change.position);
    entries.forEach(e => {
      if (e.cls === cls && e.id !== change.entryId && e.tournamentPosition != null && e.tournamentPosition < 100) taken.add(e.tournamentPosition);
    });
    const firstRoundSlotOf = new Map();
    entries.forEach(e => {
      if (e.cls !== cls || e.id === change.entryId || e.tournamentPosition == null || e.tournamentPosition < 100) return;
      const level = Math.floor(e.tournamentPosition / 100);
      const first = (e.tournamentPosition - level * 100 - 1) * Math.pow(2, level) + 1;
      const last = first + Math.pow(2, level) - 1;
      let slot = first;
      while (slot <= last && taken.has(slot)) slot++;
      if (slot > last) slot = first;
      taken.add(slot);
      firstRoundSlotOf.set(e.id, slot);
    });
    let working = entries.map(e => {
      if (e.id === change.entryId) return { ...e, tournamentPosition: change.position };
      if (firstRoundSlotOf.has(e.id)) return { ...e, tournamentPosition: firstRoundSlotOf.get(e.id) };
      if (change.position != null && e.cls === cls && e.tournamentPosition === change.position) return { ...e, tournamentPosition: null };
      return e;
    });
    const oldMatchIds = matches.filter(m => m.cls === cls && m.matchType === 'tournament').map(m => m.id);
    const remainingMatches = matches.filter(m => !oldMatchIds.includes(m.id));
    const changedEntries = working.filter((e, idx) => e.cls === cls && e.tournamentPosition !== entries[idx].tournamentPosition);

    setEntries(working);
    setMatches(remainingMatches);
    setTapMoveSelection(null);
    if (isSupabaseConfigured) {
      if (oldMatchIds.length > 0) await supabase.from('matches').delete().in('id', oldMatchIds);
      await Promise.all(changedEntries.map(e => supabase.from('entries').update({ tournamentposition: e.tournamentPosition }).eq('id', e.id)));
    }
    await generateTournamentMatches(cls, { entries: working, matches: remainingMatches });
  };

  drawActionRef.current.rebuildTournament = rebuildTournamentWithChange;

  // 決勝トーナメントの対戦カードが既に作られているクラスで枠を動かそうとしたときの扱い。
  // 試合が始まっていれば動かせない。始まっていなければ、確認のうえで対戦カードを作り直す。
  // 対戦カードが無ければfalseを返し、呼び出し元が通常どおり枠を動かす
  const guardTournamentChange = (cls, change) => {
    const existing = matches.filter(m => m.cls === cls && m.matchType === 'tournament');
    if (existing.length === 0) return false;
    if (existing.some(m => m.status !== 'waiting' || m.courtNumber !== null || isMatchScored(m))) {
      setDialog({ title: "配置不可", message: "決勝トーナメントの試合が既に始まっているため、枠を変更できません。", onClose: () => setDialog(null) });
      return true;
    }
    setDialog({
      title: "決勝トーナメントの対戦カードを作り直します",
      message: "対戦カードは作成済みですが、まだ試合は始まっていません。枠を変更すると、決勝トーナメントの対戦カードを、新しい配置で作り直します（試合番号も振り直されます）。よろしいですか？",
      confirmText: "変更して作り直す",
      confirmBg: "bg-orange-500 hover:bg-orange-600",
      onConfirm: async () => { setDialog(null); await drawActionRef.current.rebuildTournament(cls, change); },
      onClose: () => setDialog(null)
    });
    return true;
  };

  const moveEntryToTournamentSlot = async (entryId, position) => {
    if (!entryId) return;

    // 手動で置けるのは1回戦の列の枠だけ。2回戦以降の枠に置くと、その下の1回戦の勝者と枠が重なり、組み合わせが崩れるため
    if (position != null && position >= 100) {
      setDialog({
        title: "配置不可",
        message: "決勝トーナメントの組は、1回戦の列の枠に置いてください。相手のいない組は、「決勝トーナメント対戦カードを生成」を押すと、不戦勝として自動で次の回戦へ進みます。",
        onClose: () => setDialog(null)
      });
      return;
    }

    // 「予選順位から自動反映」ボタンと同様、予選リーグが全試合終了していない組は
    // 手動のドラッグ／タップでも決勝トーナメントへ配置できないようにする
    const targetEntry = entries.find(ent => ent.id === entryId);
    if (targetEntry) {
      const classLeagueMatches = matches.filter(m => m.cls === targetEntry.cls && m.matchType === 'league');
      const isLeagueFinished = classLeagueMatches.length > 0 && classLeagueMatches.every(m => m.status === 'completed');
      if (!isLeagueFinished) {
        setDialog({
          title: "配置不可",
          message: `【${targetEntry.cls}】の予選リーグがまだ終了していないため、決勝トーナメントへ配置できません。先に予選リーグの全試合のスコア入力を完了させてください。`,
          onClose: () => setDialog(null)
        });
        return;
      }
    }

    // 決勝トーナメントの対戦が既に完了している枠は、配置を変更できないようにする
    // （移動元・移動先のどちらかが確定済みの試合の枠だと、表示と実際の試合記録が食い違ってしまう）
    const cls = targetEntry ? targetEntry.cls : drawClass;
    const isSlotDecided = (slot) => {
      if (slot == null) return false;
      const { siblingSlot } = getTournamentSlotInfo(slot);
      const lo = Math.min(slot, siblingSlot);
      const hi = Math.max(slot, siblingSlot);
      return matches.some(m => m.id === `T-${cls}-${lo}-${hi}` && m.status === 'completed');
    };
    if (isSlotDecided(position) || (targetEntry && isSlotDecided(targetEntry.tournamentPosition))) {
      setDialog({
        title: "配置不可",
        message: "この枠はすでに対戦結果が確定しているため、配置を変更できません。",
        onClose: () => setDialog(null)
      });
      return;
    }

    // 決勝トーナメントの対戦カードが既に作られている場合は、ここでは動かさず、作り直しの確認へ進む
    if (guardTournamentChange(cls, { entryId, position })) return;

    setEntries(entries.map(ent => {
      if (ent.id === entryId) return { ...ent, tournamentPosition: position };
      // 枠番号はクラスごとに同じ番号を使うため、同じクラスの組だけを枠から外す
      if (ent.cls === cls && ent.tournamentPosition === position) return { ...ent, tournamentPosition: null };
      return ent;
    }));

    // タップで選択中のエントリーをドラッグでも移動できてしまうため、移動できたらタップ選択を解除する
    setTapMoveSelection(prev => (prev && prev.kind === 'entry' && prev.id === entryId) ? null : prev);

    if (isSupabaseConfigured) {
      await supabase.from('entries').update({ tournamentposition: null }).eq('tournamentposition', position).eq('cls', cls);
      await supabase.from('entries').update({ tournamentposition: position }).eq('id', entryId);
    }
  };

  const handleTournamentDrop = async (e, position) => {
    e.preventDefault();
    const entryId = e.dataTransfer.getData('text/plain');
    if (!entryId) return;
    await moveEntryToTournamentSlot(entryId, position);
  };

  const clearEntryTournamentPosition = async (entryId) => {
    if (!entryId) return;
    const targetEntry = entries.find(ent => ent.id === entryId);
    if (targetEntry && guardTournamentChange(targetEntry.cls, { entryId, position: null })) return;
    setEntries(entries.map(ent => ent.id === entryId ? { ...ent, tournamentPosition: null } : ent));
    if (isSupabaseConfigured) {
      await supabase.from('entries').update({ tournamentposition: null }).eq('id', entryId);
    }
  };

  const handleRemoveTournamentPosition = async (e) => {
    e.preventDefault();
    const entryId = e.dataTransfer.getData('text/plain');
    if (!entryId) return;
    await clearEntryTournamentPosition(entryId);
  };

  const handleUnassignZoneTap = async () => {
    if (!tapMoveSelection || tapMoveSelection.kind !== 'entry') return;
    const entryId = tapMoveSelection.id;
    setTapMoveSelection(null);
    await clearEntryTournamentPosition(entryId);
  };

  // トーナメント枠タップ時：空き枠なら選択中の組を配置、配置済みなら選択トグル（別の枠へ動かす際に使う）
  const handleTournamentSlotTap = (slot, occupant) => async (e) => {
    if (occupant) {
      toggleTapSelect('entry', occupant.id, getTeamNameWithClub(occupant.id))(e);
      return;
    }
    if (!tapMoveSelection || tapMoveSelection.kind !== 'entry') return;
    const entryId = tapMoveSelection.id;
    setTapMoveSelection(null);
    await moveEntryToTournamentSlot(entryId, slot);
  };

  // 同一クラブから複数ペアが出場する場合、申請された「クラブ内順位」をもとに
  // できるだけ別グループへ分散させつつ、各グループの人数バランスを優先して割り当てる。
  // クラブ名が未入力／クラブ内で1組のみの場合は分散の対象にならず、通常どおりバランス配分される
  const assignGroupsAvoidingSameClub = (entriesList, activeGroups) => {
    const byClub = new Map();
    entriesList.forEach(ent => {
      const key = ent.club ? ent.club.trim() : `__単独_${ent.id}`;
      if (!byClub.has(key)) byClub.set(key, []);
      byClub.get(key).push(ent);
    });

    // クラブ内は申請順位（若い番号ほど上位）で並べる。順位未入力は下位として扱う
    byClub.forEach(list => {
      list.sort((a, b) => {
        const ra = typeof a.clubRank === 'number' ? a.clubRank : Infinity;
        const rb = typeof b.clubRank === 'number' ? b.clubRank : Infinity;
        return ra - rb;
      });
    });

    // クラブの処理順をランダム化し、特定のクラブの組が毎回同じ側のグループへ偏らないようにする
    const clubKeys = [...byClub.keys()].sort(() => Math.random() - 0.5);

    const assignment = new Map();
    const sizes = activeGroups.map(() => 0);

    clubKeys.forEach(key => {
      const list = byClub.get(key);
      // このクラブの1番手は、現時点で人数の少ないグループへ配置し、全体の人数バランスを優先する。
      // 2番手以降はグループを順に切り替えるため、同一クラブの組が同じグループへ集中しにくい
      let startIdx = 0;
      for (let i = 1; i < sizes.length; i++) {
        if (sizes[i] < sizes[startIdx]) startIdx = i;
      }
      list.forEach((ent, i) => {
        const groupIdx = (startIdx + i) % activeGroups.length;
        assignment.set(ent.id, activeGroups[groupIdx]);
        sizes[groupIdx]++;
      });
    });

    return assignment;
  };

  // 選択中クラスのリーグ戦表／トーナメント表をA4で印刷する
  // namesHidden=true は、トーナメント表の「枠のみ」（組の名前・所属・スコアを抜いて、枠・線・シードだけを印刷）
  const handlePrintDrawSheet = (type, withStandings = true, namesHidden = false) => {
    if (type === 'league') {
      const hasGroups = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].some(g => entries.some(e => e.cls === drawClass && e.group === g));
      if (!hasGroups) {
        setDialog({ title: "印刷できません", message: `【${drawClass}】はまだグループに振り分けられていません。先に組み合わせを作成してください。`, onClose: () => setDialog(null) });
        return;
      }
    } else if (getTournamentSlotCount(drawClass) < 2) {
      setDialog({ title: "印刷できません", message: `【${drawClass}】の決勝トーナメント枠がありません。`, onClose: () => setDialog(null) });
      return;
    }
    setPrintDrawSheet({ type, cls: drawClass, withStandings, namesHidden });
  };

  const handleAutoDraw = async (confirmed = false) => {
    if (hasClassMatchStarted(drawClass)) {
      showRegroupBlocked(drawClass);
      return;
    }
    // 受付前（未受付）の組も含め、そのクラスの全エントリーを組み合わせの対象にする
    const checkedInEntries = entries.filter(e => e.cls === drawClass);
    if (checkedInEntries.length === 0) {
      setDialog({ title: "ドロップ不可", message: `${drawClass} のエントリーがありません。`, onClose: () => setDialog(null) });
      return;
    }
    if (!confirmed && matches.some(m => m.cls === drawClass)) {
      confirmRegroup(drawClass, () => drawActionRef.current.autoDraw(true));
      return;
    }
    if (!(await ensureClassNotStarted(drawClass))) return;
    const groups = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'];
    // 1グループ4組を標準とし、1グループあたりの組数が4に最も近くなるグループ数を選ぶ
    // （例：8組→2グループ、9組→2グループ（4・5組）、12組→3グループ。同程度なら少ない方）。最大8グループ
    const entryCount = checkedInEntries.length;
    let groupCount = 1;
    for (let g = 2; g <= groups.length; g++) {
      if (Math.abs(entryCount / g - 4) < Math.abs(entryCount / groupCount - 4)) groupCount = g;
    }
    const activeGroups = groups.slice(0, groupCount);
    const assignment = groupCount >= 2
      ? assignGroupsAvoidingSameClub(checkedInEntries, activeGroups)
      : new Map(checkedInEntries.map(ent => [ent.id, activeGroups[0]]));

    const newEntries = [...entries];
    const updates = [];
    checkedInEntries.forEach(ent => {
      const group = assignment.get(ent.id);
      const globalIdx = newEntries.findIndex(e => e.id === ent.id);
      if (globalIdx !== -1) {
        newEntries[globalIdx].group = group;
        updates.push({ id: ent.id, group: group });
      }
    });
    setEntries(newEntries);
    if (isSupabaseConfigured) {
      await Promise.all(updates.map(u => supabase.from('entries').update({ group: u.group }).eq('id', u.id)));
    }
    const matchCount = await generateLeagueMatches(drawClass, newEntries);
    setDialog({ title: "完了", message: `${checkedInEntries.length} 組の自動振り分けと予選対戦カード（${matchCount}試合）の生成が完了しました！`, onClose: () => setDialog(null) });
  };

  drawActionRef.current.autoDraw = handleAutoDraw;

  // 総当たり戦の対戦カードを組む。チーム数が偶数か奇数かで方式を分ける
  const buildRoundRobinPairs = (teams) => {
    const share = (a, b) => !!a && !!b && (a[0] === b[0] || a[0] === b[1] || a[1] === b[0] || a[1] === b[1]);
    // 同じラウンド内の対戦同士はチームが重複しないため、連戦が起こりうるのは
    // 「あるラウンドの最後の試合」と「次のラウンドの最初の試合」の境目だけ。
    // ラウンドの組み合わせ自体は変えずに、その境目でだけ、連戦にならない試合が
    // 次のラウンド内にあれば先頭に入れ替えて連戦を回避する
    const flattenAvoidingCollisions = (roundsList) => {
      const flat = [];
      roundsList.forEach(roundMatches => {
        const round = [...roundMatches];
        const prevMatch = flat[flat.length - 1];
        if (prevMatch && round.length > 1 && share(prevMatch, round[0])) {
          const swapIdx = round.findIndex((m, idx) => idx > 0 && !share(prevMatch, m));
          if (swapIdx !== -1) {
            [round[0], round[swapIdx]] = [round[swapIdx], round[0]];
          }
        }
        flat.push(...round);
      });
      return flat;
    };

    if (teams.length % 2 === 0) {
      // 偶数チーム：1チームを固定し、残りをサークル法で回転させる。
      // ラウンドを逆順にすると「1-2, 3-4, 1-3, 2-4, 1-4, 2-3」のような、
      // 一般的に馴染みのある総当たり表の並び順になる
      const list = teams.slice();
      const n = list.length;
      const half = n / 2;
      let arr = list.slice();
      const rounds = [];
      for (let r = 0; r < n - 1; r++) {
        const roundMatches = [];
        for (let i = 0; i < half; i++) {
          roundMatches.push([arr[i], arr[n - 1 - i]]);
        }
        rounds.push(roundMatches);
        arr = [arr[0], arr[n - 1], ...arr.slice(1, n - 1)];
      }
      return flattenAvoidingCollisions(rounds.slice().reverse());
    }

    // 奇数チーム：円卓（サークル）を1つずつ回転させ、末尾に来たチームがその回の
    // 休み（BYE）になる（例：5チームなら 1-2,3-4[5休み] → 5-1,2-3[4休み] → …）。
    // 残った4人（以上）は基本は前から順に2人ずつ組むが、既出の対戦カードと
    // 重複する場合は、まだ対戦していない相手を優先して組み替える
    const n = teams.length;
    const usedPairs = new Set();
    const pairKey = (a, b) => [a.id, b.id].sort().join('__');
    // 残りメンバーを、既出の組み合わせを避けながら前から順に2人ずつ組む
    // （その場で組めない場合は別の相手を試す、簡単なバックトラック）
    const pairUpAvoidingUsed = (list) => {
      if (list.length === 0) return [];
      const [first, ...rest] = list;
      for (let i = 0; i < rest.length; i++) {
        const partner = rest[i];
        if (usedPairs.has(pairKey(first, partner))) continue;
        const remaining = [...rest.slice(0, i), ...rest.slice(i + 1)];
        const sub = pairUpAvoidingUsed(remaining);
        if (sub !== null) return [[first, partner], ...sub];
      }
      return null;
    };

    let circle = teams.slice();
    const rounds = [];
    for (let r = 0; r < n; r++) {
      const active = circle.slice(0, n - 1); // 末尾（circleの最後）が今回の休み
      const roundMatches = pairUpAvoidingUsed(active) || [];
      roundMatches.forEach(([a, b]) => usedPairs.add(pairKey(a, b)));
      rounds.push(roundMatches);
      circle = [circle[circle.length - 1], ...circle.slice(0, circle.length - 1)];
    }
    return flattenAvoidingCollisions(rounds);
  };

  const generateClassLeagueMatches = async (targetCls, currentEntriesList) => {
    const activeEntries = currentEntriesList || entries;
    // 作り直すのはこのクラスの対戦カードだけのため、審判の記録も、このクラスに関わる分だけを消す
    // （全部消すと、進行中の他のクラスの審判が決め直されて変わってしまう）
    const isReplacedMatch = (m) => m.cls === targetCls && (m.matchType === 'league' || m.matchType === 'tournament');
    const classTeamIds = new Set(activeEntries.filter(e => e.cls === targetCls).map(e => String(e.id)));
    const replacedMatchIds = matches.filter(isReplacedMatch).map(m => m.id);
    setLastCourtReferees(prev => Object.fromEntries(Object.entries(prev).filter(([, ref]) =>
      !classTeamIds.has(String(ref.mainId)) && !classTeamIds.has(String(ref.lineId))
    )));
    setLockedReferees(prev => {
      const next = { ...prev };
      replacedMatchIds.forEach(id => { delete next[id]; });
      return next;
    });
    const groups = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'];

    const clsEntries = activeEntries.filter(e => e.cls === targetCls);
    const groupMatchesMap = {};
    let maxGroupMatches = 0;

    groups.forEach(groupName => {
      // 「予選リーグ表」画面（対戦マスの一覧表）は entries を並び替えずにそのまま
      // 「1」「2」…と表示している。対戦カードの生成もこの並び順（entries配列の
      // 並び＝登録順）に揃えることで、そこに表示される「1」「2」が実際に
      // 「第1試合」で対戦する組と一致するようにする
      const groupTeams = clsEntries.filter(e => e.group === groupName);
      groupMatchesMap[groupName] = [];
      if (groupTeams.length >= 2) {
        buildRoundRobinPairs(groupTeams).forEach(([t1, t2]) => {
          groupMatchesMap[groupName].push({
            cls: targetCls,
            group_name: groupName,
            team1_id: t1.id,
            team2_id: t2.id
          });
        });
        if (groupMatchesMap[groupName].length > maxGroupMatches) {
          maxGroupMatches = groupMatchesMap[groupName].length;
        }
      }
    });

    const newClassMatches = [];
    let orderCounter = 1;
    // 試合番号はグループ内で1から連番にする（グループA・グループBはそれぞれ独立して1から始まる）。
    // コートへの割り当て優先順（呼び出し順）はmatchOrderでクラス全体を通した連番として別途管理する。
    // このクラスの予選・決勝の対戦カードは全て作り直すため、常に1から採番し直す
    const nextMatchNoByGroup = {};
    const dbInserts = [];
    let totalGenerated = 0;

    for (let round = 0; round < maxGroupMatches; round++) {
      groups.forEach(groupName => {
        if (groupMatchesMap[groupName] && groupMatchesMap[groupName][round]) {
          totalGenerated++;
          const m = groupMatchesMap[groupName][round];
          nextMatchNoByGroup[groupName] = (nextMatchNoByGroup[groupName] || 0) + 1;
          // 生成時点の試合ルールをこの試合にスナップショット保存する（後からマスタを変更しても
          // この試合のルールは変わらない）
          const leagueMatchRule = getMatchRule(targetCls, 'league');
          const matchObj = {
            id: `M-${targetCls}-${m.group_name}-${m.team1_id}-${m.team2_id}`,
            cls: targetCls,
            group_name: m.group_name,
            match_type: 'league',
            court_number: null,
            team1_id: m.team1_id,
            team2_id: m.team2_id,
            team1_score: null,
            team2_score: null,
            match_rule: leagueMatchRule,
            game_scores: [],
            status: 'waiting',
            match_order: orderCounter++,
            match_no: nextMatchNoByGroup[groupName]
          };
          dbInserts.push(matchObj);
          newClassMatches.push({
            id: matchObj.id,
            cls: matchObj.cls,
            group: matchObj.group_name,
            matchType: matchObj.match_type,
            courtNumber: matchObj.court_number,
            team1Id: matchObj.team1_id,
            team2Id: matchObj.team2_id,
            team1Score: matchObj.team1_score,
            team2Score: matchObj.team2_score,
            matchRule: matchObj.match_rule,
            gameScores: matchObj.game_scores,
            status: matchObj.status,
            matchOrder: matchObj.match_order,
            matchNo: matchObj.match_no
          });
        }
      });
    }

    // 予選をやり直す場合、そのクラスの旧・決勝トーナメント対戦カードとシード配置はもう無効なので、
    // 古い予選結果を引きずって決勝ブラケットに残り続けないよう合わせて破棄する。
    // 一括生成で続けて呼ばれても、直前に作った他のクラスの対戦カードが消えないよう、最新の一覧を基にする
    setMatches(prev => [...prev.filter(m => !isReplacedMatch(m)), ...newClassMatches]);
    // 同着の抽選で決めた順位（tieRank）も、作り直し前の結果に対するものなので消す
    setEntries(prev => prev.map(e => e.cls === targetCls ? { ...e, tournamentPosition: null, tieRank: null } : e));

    if (isSupabaseConfigured) {
      await supabase.from('matches').delete().eq('cls', targetCls).in('match_type', ['league', 'tournament']);
      if (dbInserts.length > 0) {
        await supabase.from('matches').insert(dbInserts);
      }
      await supabase.from('entries').update({ tournamentposition: null, tie_rank: null }).eq('cls', targetCls);
    }
    return totalGenerated;
  };

  const generateLeagueMatches = async (targetCls, currentEntriesList) => {
    return await generateClassLeagueMatches(targetCls, currentEntriesList);
  };

  const handleAutoDrawTournament = async (confirmed = false) => {
    if (!(await ensureAdvancementSaved(drawClass))) return;
    const classLeagueMatches = matches.filter(m => m.cls === drawClass && m.matchType === 'league');
    
    if (classLeagueMatches.length === 0) {
      setDialog({
        title: "自動反映不可",
        message: `【${drawClass}】の予選リーグ対戦カードが生成されていません。先に「予選リーグ」タブで対戦カードを生成してください。`,
        onClose: () => setDialog(null)
      });
      return;
    }

    const unfinishedMatches = classLeagueMatches.filter(m => m.status !== 'completed');
    if (unfinishedMatches.length > 0) {
      setDialog({
        title: "予選未終了",
        message: `【${drawClass}】の予選リーグ試合（未消化 ${unfinishedMatches.length} 試合）がまだすべて終了していません。全予選試合のスコア入力を完了させてから実行してください。`,
        onClose: () => setDialog(null)
      });
      return;
    }

    const checkedInEntries = entries.filter(e => e.cls === drawClass);
    if (checkedInEntries.length === 0) {
      setDialog({ title: "ドロップ不可", message: `${drawClass} のエントリーがありません。`, onClose: () => setDialog(null) });
      return;
    }

    if (hasTournamentProgressed(drawClass)) {
      setDialog({
        title: "自動反映不可",
        message: `【${drawClass}】の決勝トーナメントは既に開始されています。この状態で予選順位から自動反映すると、既に勝ち上がった組の枠が消えてしまうため実行できません。`,
        onClose: () => setDialog(null)
      });
      return;
    }

    const tieGroups = getUnresolvedQualifyingTieGroups(drawClass);
    if (confirmed !== true && tieGroups.length > 0) {
      setDialog({
        title: "同着の順位が決まっていません",
        message: `【${drawClass}】${getTieWarningText(tieGroups)}`,
        confirmText: "このまま配置する",
        confirmBg: "bg-orange-500 hover:bg-orange-600",
        onConfirm: async () => { setDialog(null); await drawActionRef.current.autoDrawTournament(true); },
        onClose: () => setDialog(null)
      });
      return;
    }

    const clsEntries = entries.filter(e => e.cls === drawClass);
    const activeGroups = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].filter(g => 
      clsEntries.some(e => e.group === g)
    );
    const groupCount = activeGroups.length;
    const numPerGroup = getNumPerGroup(drawClass);

    // 進出組数（グループ数×進出条件）が、扱える枠数の上限を超える場合は、自動配置できない
    if (groupCount * numPerGroup > TOURNAMENT_MAX_SLOTS) {
      setDialog({
        title: "自動反映不可",
        message: `【${drawClass}】は、進出組数が ${groupCount * numPerGroup} 組（${groupCount}グループ×${numPerGroup}組）で、決勝トーナメントの最大（${TOURNAMENT_MAX_SLOTS}枠）を超えるため、自動で配置できません。マスタ設定の進出条件を、進出組数が少なくなる条件（2位まで・1位のみ）に変えてください。`,
        onClose: () => setDialog(null)
      });
      return;
    }

    // 不戦勝（1回戦の免除）や配置の優先は、予選の成績が上位の組を優先する。
    // 各グループの1位・2位を、グループをまたいで成績順に並べ（勝率→1試合あたりの得失点差→1試合あたりの総得点→グループ名）、
    // 枠が余って不戦勝になる場合は、成績上位の組が免除される
    const standingsByGroup = {};
    activeGroups.forEach(g => { standingsByGroup[g] = getGroupStandings(drawClass, g); });
    const winnersRanked = [...activeGroups].sort((a, b) => comparePerformance(standingsByGroup[a][0], standingsByGroup[b][0]));
    const runnersRanked = activeGroups.filter(g => standingsByGroup[g][1]).sort((a, b) => comparePerformance(standingsByGroup[a][1], standingsByGroup[b][1]));
    const slotCount = getTournamentSlotCount(drawClass);

    let slotMapping = [];
    if (numPerGroup === 3) {
      // 各グループ3位まで進出：1位・2位・3位それぞれの成績順をシード順にして、同じグループの組が準決勝より前に当たらない
      // 配置の中で、成績順に最も近いものを選ぶ（枠が余る場合は、成績上位の組が1回戦を免除される）
      const ranked = [0, 1, 2].map(rank => activeGroups.filter(g => standingsByGroup[g][rank]).sort((a, b) => comparePerformance(standingsByGroup[a][rank], standingsByGroup[b][rank])));
      const teams = [];
      let seedBase = 0;
      ranked.forEach((groupsInLayer, rank) => {
        groupsInLayer.forEach((g, idx) => teams.push({ key: g, rank, seed: seedBase + idx + 1 }));
        seedBase += groupsInLayer.length;
      });
      slotMapping = planSeededLayers(teams, slotCount).map(p => ({ group: p.key, rank: p.rank, slot: p.slot }));
    } else if (numPerGroup === 1) {
      if (groupCount === 1 || (groupCount & (groupCount - 1)) === 0) {
        // 各グループ1位のみ進出で、グループ数が2の累乗（枠が余らない）の場合は、グループの並び順どおりに配置する
        slotMapping = activeGroups.map((g, i) => ({ group: g, rank: 0, slot: i + 1 }));
      } else {
        // 枠が余る場合は、標準的なシード配置で、成績上位の組が1回戦を免除されるようにする
        const order = standardSeedOrder(slotCount);
        slotMapping = winnersRanked.map((g, k) => ({ group: g, rank: 0, slot: order.indexOf(k + 1) + 1 }));
      }
    } else if (groupCount <= 1) {
      // グループが1つだけの場合は決勝のみの2枠ブラケット（getTournamentSlotCountと対応）
      slotMapping = [
        { group: activeGroups[0], rank: 0, slot: 1 },
        { group: activeGroups[0], rank: 1, slot: 2 },
      ];
    } else if (groupCount === 3) {
      // 3グループ：従来の配置表のA・B・Cに、1位の成績順にグループを当てはめる（A・Bの1位が1回戦を免除される）
      const [A, B, C] = winnersRanked;
      slotMapping = [
        { group: A, rank: 0, slot: 1 },
        { group: C, rank: 1, slot: 3 },
        { group: B, rank: 1, slot: 4 },
        { group: B, rank: 0, slot: 5 },
        { group: A, rank: 1, slot: 7 },
        { group: C, rank: 0, slot: 8 },
      ];
    } else if (groupCount === 2) {
      slotMapping = [
        { group: 'A', rank: 0, slot: 1 },
        { group: 'B', rank: 1, slot: 2 },
        { group: 'B', rank: 0, slot: 3 },
        { group: 'A', rank: 1, slot: 4 },
      ];
    } else if (groupCount === 4) {
      slotMapping = [
        { group: 'A', rank: 0, slot: 1 },
        { group: 'B', rank: 1, slot: 2 },
        { group: 'B', rank: 0, slot: 3 },
        { group: 'A', rank: 1, slot: 4 },
        { group: 'C', rank: 0, slot: 5 },
        { group: 'D', rank: 1, slot: 6 },
        { group: 'D', rank: 0, slot: 7 },
        { group: 'C', rank: 1, slot: 8 },
      ];
    } else {
      // 5〜8グループ（16枠）：1位・2位それぞれの成績順をシード順として、同じグループの2組が決勝まで当たらない
      // 配置の中で、成績順に最も近いものを選ぶ
      const plan = planSeededSlots(
        activeGroups.map(g => ({
          key: g,
          winnerSeed: winnersRanked.indexOf(g) + 1,
          runnerSeed: runnersRanked.includes(g) ? activeGroups.length + runnersRanked.indexOf(g) + 1 : null
        })),
        slotCount
      );
      slotMapping = plan.map(p => ({ group: p.key, rank: p.rank, slot: p.slot }));
    }

    if (!(await ensureClassNotStarted(drawClass, 'tournament'))) return;
    const newEntries = entries.map(ent => ({ ...ent }));
    newEntries.forEach(ent => { if (ent.cls === drawClass) ent.tournamentPosition = null; });

    let assignedCount = 0;
    const updates = [];

    slotMapping.forEach(map => {
      const standings = getGroupStandings(drawClass, map.group);
      if (standings[map.rank] && map.rank < numPerGroup) {
        const teamId = standings[map.rank].id;
        const globalIdx = newEntries.findIndex(e => e.id === teamId);
        if (globalIdx !== -1) {
          newEntries[globalIdx].tournamentPosition = map.slot;
          updates.push({ id: teamId, tournamentposition: map.slot });
          assignedCount++;
        }
      }
    });

    setEntries(newEntries);
    if (isSupabaseConfigured) {
      await supabase.from('entries').update({ tournamentposition: null }).eq('cls', drawClass);
      await Promise.all(updates.map(u => supabase.from('entries').update({ tournamentposition: u.tournamentposition }).eq('id', u.id)));
    }

    // 決勝トーナメントの対戦カードが既に作られている（まだ試合は始まっていない）場合は、配置と食い違わないよう、
    // 対戦カードも新しい配置で作り直す
    const staleTournamentMatches = matches.filter(m => m.cls === drawClass && m.matchType === 'tournament');
    if (staleTournamentMatches.length > 0) {
      const staleIds = staleTournamentMatches.map(m => m.id);
      const remainingMatches = matches.filter(m => !staleIds.includes(m.id));
      setMatches(remainingMatches);
      if (isSupabaseConfigured) await supabase.from('matches').delete().in('id', staleIds);
      await generateTournamentMatches(drawClass, { entries: newEntries, matches: remainingMatches });
      return;
    }

    if (assignedCount > 0) {
      setDialog({ title: "順位反映完了", message: `【${drawClass}】の全予選結果に基づき、${assignedCount} 組を決勝トーナメント枠に割り当てました。手動で枠を変更することも可能です。`, onClose: () => setDialog(null) });
    } else {
      setDialog({ title: "完了", message: "予選グループ数に応じたトーナメント枠を設定しました。", onClose: () => setDialog(null) });
    }
  };

  // スロット番号からラウンド情報を求める（renderTournamentTreeの採番方式と対応させる）
  // レベル0のスロットは1..N、レベルL(L>=1)のスロットは L*100 + インデックス+1
  const getTournamentSlotInfo = (slot) => {
    const level = Math.floor(slot / 100);
    const idx = slot - level * 100 - 1;
    const pairIndex = Math.floor(idx / 2);
    const siblingIdx = idx % 2 === 0 ? idx + 1 : idx - 1;
    return {
      level,
      nextSlot: (level + 1) * 100 + pairIndex + 1,
      siblingSlot: level * 100 + siblingIdx + 1
    };
  };

  const tournamentRoundLabel = (level, slotCount) => {
    const totalLevels = Math.log2(slotCount);
    const remaining = totalLevels - level;
    if (remaining <= 1) return '決勝';
    if (remaining === 2) return '準決勝';
    if (remaining === 3) return '準々決勝';
    return `${level + 1}回戦`;
  };

  // 決勝トーナメントの対戦カードを生成する。両者揃った枠は試合を作成し、
  // 片方だけ埋まっている枠（不戦勝）はもう一方の枠へ自動的に勝ち上がらせる
  // overridesは、枠を変更して対戦カードを作り直すときに、まだ画面の状態へ反映されていない最新の組・試合を渡すために使う
  const generateTournamentMatches = async (cls, overrides = {}) => {
    const baseEntries = overrides.entries || entries;
    const baseMatches = overrides.matches || matches;
    const slotCount = getTournamentSlotCount(cls);
    if (slotCount < 2) {
      setDialog({ title: "生成不可", message: `【${cls}】は決勝トーナメント枠が設定されていません。`, onClose: () => setDialog(null) });
      return;
    }

    const leagueMatches = baseMatches.filter(m => m.cls === cls && m.matchType === 'league');
    if (leagueMatches.length === 0 || leagueMatches.some(m => m.status !== 'completed')) {
      setDialog({ title: "生成不可", message: `【${cls}】の予選リーグがまだ終了していないため、決勝トーナメントの対戦カードを生成できません。先に予選リーグの全試合のスコア入力を完了させてください。`, onClose: () => setDialog(null) });
      return;
    }

    let workingEntries = baseEntries.map(e => ({ ...e }));
    const newMatches = [];
    const advancedUpdates = [];
    let createdCount = 0;
    // 決勝トーナメントの試合番号は、予選（グループ内連番）とは独立してクラス単位で1から採番する
    let nextMatchNo = getNextMatchNo(baseMatches.filter(m => m.cls === cls && m.matchType === 'tournament'));
    // 生成時点の試合ルールをこのクラスの決勝トーナメント全試合にスナップショット保存する
    const tournamentMatchRule = getMatchRule(cls, 'tournament');

    // その枠に、下位ラウンドの未完了の試合の勝者（または不戦勝で上がってくる組）がこれから入るか。
    // 入る予定がある枠を「空き」と見て、反対側の組を不戦勝にして先へ進めてしまわないために使う
    // （例：1回戦を免除された1位の組が、2回戦の相手の勝ち上がりを待たずに決勝まで進んでしまう）
    const isSlotPending = (slot) => {
      const lvl = Math.floor(slot / 100);
      if (lvl === 0) return false;
      const idx = slot - lvl * 100 - 1;
      const feederA = (lvl - 1) * 100 + idx * 2 + 1;
      const feederB = feederA + 1;
      const hasEntry = (sl) => workingEntries.some(e => e.cls === cls && e.tournamentPosition === sl);
      return (hasEntry(feederA) && hasEntry(feederB)) || isSlotPending(feederA) || isSlotPending(feederB);
    };

    let levelSize = slotCount;
    let level = 0;
    while (levelSize >= 2) {
      for (let i = 0; i < levelSize; i += 2) {
        const slotA = level * 100 + i + 1;
        const slotB = level * 100 + i + 2;
        const matchId = `T-${cls}-${slotA}-${slotB}`;
        // この枠は既に対戦カードが完了済み＝勝者は既にスコア確定時に次ラウンドへ
        // 勝ち上がり済みのはず。片方の枠に残ったままの敗者を不戦勝扱いで
        // 誤って次ラウンドへ進めてしまわないよう、完了済みの枠ペアはスキップする
        if (baseMatches.some(m => m.id === matchId && m.status === 'completed')) continue;
        const entA = workingEntries.find(e => e.cls === cls && e.tournamentPosition === slotA);
        const entB = workingEntries.find(e => e.cls === cls && e.tournamentPosition === slotB);
        const { nextSlot } = getTournamentSlotInfo(slotA);

        if (entA && entB) {
          if (!baseMatches.some(m => m.id === matchId)) {
            newMatches.push({
              id: matchId,
              cls,
              group: tournamentRoundLabel(level, slotCount),
              matchType: 'tournament',
              courtNumber: null,
              team1Id: entA.id,
              team2Id: entB.id,
              team1Score: null,
              team2Score: null,
              matchRule: tournamentMatchRule,
              gameScores: [],
              status: 'waiting',
              matchOrder: 10000 + slotA,
              matchNo: nextMatchNo++
            });
            createdCount++;
          }
        } else if (entA && !entB) {
          if (!isSlotPending(slotB)) {
            workingEntries = workingEntries.map(e => e.id === entA.id ? { ...e, tournamentPosition: nextSlot } : e);
            advancedUpdates.push({ id: entA.id, tournamentposition: nextSlot });
          }
        } else if (!entA && entB) {
          if (!isSlotPending(slotA)) {
            workingEntries = workingEntries.map(e => e.id === entB.id ? { ...e, tournamentPosition: nextSlot } : e);
            advancedUpdates.push({ id: entB.id, tournamentposition: nextSlot });
          }
        }
      }
      levelSize = levelSize / 2;
      level++;
    }

    // 決勝トーナメントの対戦カードを生成したら、予選で使っていたコートは解放し、
    // 決勝の試合をすぐ空きコートへ配置できるようにする（試合結果自体は保持したまま）
    const clsCompletedLeagueOnCourt = baseMatches.filter(m =>
      m.cls === cls && m.matchType === 'league' && m.status === 'completed' && m.courtNumber !== null
    );

    if (newMatches.length === 0 && advancedUpdates.length === 0 && clsCompletedLeagueOnCourt.length === 0) {
      setDialog({ title: "生成対象なし", message: `【${cls}】には新たに生成できる対戦カードがありません。両者揃っている枠がないか、既に生成済みです。`, onClose: () => setDialog(null) });
      return;
    }

    if (advancedUpdates.length > 0) setEntries(workingEntries);
    if (newMatches.length > 0 || clsCompletedLeagueOnCourt.length > 0) {
      setMatches(prev => {
        const cleared = prev.map(m =>
          m.cls === cls && m.matchType === 'league' && m.status === 'completed' && m.courtNumber !== null
            ? { ...m, courtNumber: null }
            : m
        );
        return newMatches.length > 0 ? [...cleared, ...newMatches] : cleared;
      });
    }

    if (isSupabaseConfigured) {
      await Promise.all(advancedUpdates.map(u => supabase.from('entries').update({ tournamentposition: u.tournamentposition }).eq('id', u.id)));
      if (newMatches.length > 0) {
        await supabase.from('matches').insert(newMatches.map(m => ({
          id: m.id, cls: m.cls, group_name: m.group, match_type: m.matchType, court_number: m.courtNumber,
          team1_id: m.team1Id, team2_id: m.team2Id, team1_score: m.team1Score, team2_score: m.team2Score,
          match_rule: m.matchRule, game_scores: m.gameScores,
          status: m.status, match_order: m.matchOrder, match_no: m.matchNo
        })));
      }
      if (clsCompletedLeagueOnCourt.length > 0) {
        await Promise.all(clsCompletedLeagueOnCourt.map(m => supabase.from('matches').update({ court_number: null }).eq('id', m.id)));
      }
    }

    const parts = [];
    if (createdCount > 0) parts.push(`対戦カード${createdCount}件を生成`);
    if (advancedUpdates.length > 0) parts.push(`不戦勝${advancedUpdates.length}件を自動で勝ち上がらせ`);
    if (clsCompletedLeagueOnCourt.length > 0) parts.push(`予選で使用中だったコート${clsCompletedLeagueOnCourt.length}面を解放`);
    setDialog({ title: "決勝トーナメント対戦カード生成完了", message: `【${cls}】: ${parts.join('、')}しました。`, onClose: () => setDialog(null) });
  };

  drawActionRef.current.autoDrawTournament = handleAutoDrawTournament;

  // 「決勝トーナメント対戦カードを生成」ボタン。置き忘れや未確定の同着があれば、確認してから生成する
  const handleGenerateTournamentClick = async (confirmed = false) => {
    if (!(await ensureAdvancementSaved(drawClass))) return;
    const warnings = [];
    const unplaced = getUnplacedQualifiedEntries(drawClass);
    if (unplaced.length > 0) {
      const names = unplaced.slice(0, 4).map(e => getTeamNameWithClub(e.id)).join('、');
      warnings.push(`未配置の決勝進出組が${unplaced.length}組あります（${names}${unplaced.length > 4 ? ' ほか' : ''}）。このまま生成すると、その組は出場できず、空いた枠の相手は不戦勝になります。`);
    }
    // 同着の警告は、最初に対戦カードを作るときだけ出す
    const hasCards = matches.some(m => m.cls === drawClass && m.matchType === 'tournament');
    const tieGroups = hasCards ? [] : getUnresolvedQualifyingTieGroups(drawClass);
    if (tieGroups.length > 0) warnings.push(getTieWarningText(tieGroups));
    if (confirmed !== true && warnings.length > 0) {
      setDialog({
        title: "生成の前に確認してください",
        message: (
          <div className="text-left space-y-2 text-sm">
            {warnings.map((text, i) => <p key={i} className="text-amber-800 bg-amber-50 border border-amber-200 rounded-lg p-3">⚠️ {text}</p>)}
          </div>
        ),
        confirmText: "このまま生成する",
        confirmBg: "bg-orange-500 hover:bg-orange-600",
        onConfirm: async () => { setDialog(null); await drawActionRef.current.generateTournament(true); },
        onClose: () => setDialog(null)
      });
      return;
    }
    await generateTournamentMatches(drawClass);
  };
  drawActionRef.current.generateTournament = handleGenerateTournamentClick;

  // 準決勝で敗れた2組による3位決定戦の対戦カードを生成する（任意機能）。
  // 時間の都合等で実施しない大会もあるため、決勝トーナメントの自動進行には含めず、
  // 管理者が必要と判断した時に手動で生成する
  const generateThirdPlaceMatch = async (cls) => {
    const slotCount = getTournamentSlotCount(cls);
    const totalLevels = Math.log2(slotCount);
    if (!(totalLevels >= 2)) {
      setDialog({ title: "生成不可", message: `【${cls}】は準決勝が存在する規模の決勝トーナメントではないため、3位決定戦は作成できません。`, onClose: () => setDialog(null) });
      return;
    }
    const thirdPlaceId = `T3-${cls}`;
    if (matches.some(m => m.id === thirdPlaceId)) {
      setDialog({ title: "生成済みです", message: "3位決定戦の対戦カードは既に生成されています。", onClose: () => setDialog(null) });
      return;
    }
    const semifinalLevel = totalLevels - 2;
    const semifinalLabel = tournamentRoundLabel(semifinalLevel, slotCount);
    const semifinalMatches = matches.filter(m => m.cls === cls && m.matchType === 'tournament' && m.group === semifinalLabel);
    if (semifinalMatches.length === 1 && semifinalMatches[0].status === 'completed') {
      const onlyLoserId = getUncontestedThirdPlaceId(cls);
      if (onlyLoserId != null) {
        setDialog({ title: "3位決定戦は不要です", message: `【${cls}】は準決勝の片方が不戦勝（負けた組がいない）のため、3位決定戦は行いません。準決勝で敗れた ${getTeamNameWithClub(onlyLoserId)} が3位に確定しています。`, onClose: () => setDialog(null) });
        return;
      }
    }
    if (semifinalMatches.length !== 2 || !semifinalMatches.every(m => m.status === 'completed')) {
      setDialog({ title: "生成不可", message: "準決勝の2試合がまだ両方とも終了していないため、3位決定戦は作成できません。", onClose: () => setDialog(null) });
      return;
    }
    const results = semifinalMatches.map(m => getMatchResult(m));
    if (results.some(r => !r)) {
      setDialog({ title: "生成不可", message: "準決勝の勝敗がまだ確定していません。", onClose: () => setDialog(null) });
      return;
    }
    const [loser1, loser2] = results.map(r => r.loserId);
    const nextMatchNo = getNextMatchNo(matches.filter(m => m.cls === cls && m.matchType === 'tournament'));
    const tournamentMatchRule = getMatchRule(cls, 'tournament');
    const thirdPlaceMatch = {
      id: thirdPlaceId,
      cls,
      group: '3位決定戦',
      matchType: 'tournament',
      courtNumber: null,
      team1Id: loser1,
      team2Id: loser2,
      team1Score: null,
      team2Score: null,
      matchRule: tournamentMatchRule,
      gameScores: [],
      status: 'waiting',
      matchOrder: 10000 + semifinalLevel * 100 + 50,
      matchNo: nextMatchNo
    };
    setMatches(prev => [...prev, thirdPlaceMatch]);
    if (isSupabaseConfigured) {
      await supabase.from('matches').insert([{
        id: thirdPlaceMatch.id, cls: thirdPlaceMatch.cls, group_name: thirdPlaceMatch.group, match_type: thirdPlaceMatch.matchType,
        court_number: thirdPlaceMatch.courtNumber, team1_id: thirdPlaceMatch.team1Id, team2_id: thirdPlaceMatch.team2Id,
        team1_score: thirdPlaceMatch.team1Score, team2_score: thirdPlaceMatch.team2Score, match_rule: thirdPlaceMatch.matchRule,
        game_scores: thirdPlaceMatch.gameScores, status: thirdPlaceMatch.status, match_order: thirdPlaceMatch.matchOrder, match_no: thirdPlaceMatch.matchNo
      }]);
    }
    setDialog({ title: "3位決定戦 対戦カード生成完了", message: `【${cls}】準決勝で敗れた2組による3位決定戦の対戦カードを生成しました。`, onClose: () => setDialog(null) });
  };

  // 「決勝結果をダミー作成」で作った対戦カードか（本物の対戦カードは、並び順が99000未満で、試合番号がある）
  const isDummyFinalMatch = (m) => m.matchType === 'tournament' && (m.matchOrder === 99000 || m.matchOrder === 99001) && m.matchNo == null;

  // ダミーで作成した決勝・3位決定戦の結果を取り消す（本物の対戦カードは消さない）
  const handleRemoveDummyFinal = (cls) => {
    setDialog({
      title: "ダミー結果の取り消し",
      message: `【${cls}】のダミーで作成した決勝（・3位決定戦）の結果を削除します。本物の試合結果は削除しません。よろしいですか？`,
      confirmText: "取り消す",
      confirmBg: "bg-orange-500 hover:bg-orange-600",
      onConfirm: async () => {
        setDialog(null);
        if (isSupabaseConfigured) {
          const { error } = await supabase.from('matches').delete().eq('cls', cls).eq('match_type', 'tournament').in('match_order', [99000, 99001]).is('match_no', null);
          if (error) {
            setDialog({ title: "取り消せませんでした", message: "ダミー結果を削除できませんでした。通信状況を確認して、もう一度お試しください。", onClose: () => setDialog(null) });
            fetchMatches();
            return;
          }
        }
        setMatches(prev => prev.filter(m => !(m.cls === cls && isDummyFinalMatch(m))));
        setDialog({ title: "取り消し完了", message: `【${cls}】のダミーの決勝結果を取り消しました。`, onClose: () => setDialog(null) });
      },
      onClose: () => setDialog(null)
    });
  };

  // 【ローカル動作確認専用】予選・決勝トーナメントを実際に進行させずに、決勝（と3位決定戦）
  // の対戦カードだけをランダムな結果で「完了」状態にし、表彰状のデザイン・印刷を確認できる
  // ようにする。既に決勝の結果が確定しているクラスは、実データを誤って上書きしないよう対象外とする
  const handleSimulateFinalForCertTest = async (cls) => {
    if (getClassFinalResult(cls)) {
      setDialog({ title: "実行不可", message: `【${cls}】は既に決勝の結果が確定しています。実際の大会結果を誤って上書きしないため、この機能は対象外です。`, onClose: () => setDialog(null) });
      return;
    }
    // 本物の決勝トーナメントの対戦カードがあるクラスでは、上書きしてしまうため作成しない（他の端末で作られた場合も含む）
    let hasTournamentCard = matches.some(m => m.cls === cls && m.matchType === 'tournament');
    if (isSupabaseConfigured) {
      const { data: cards, error: cardsError } = await supabase.from('matches').select('id').eq('cls', cls).eq('match_type', 'tournament');
      if (cardsError) {
        setDialog({ title: "実行不可", message: "決勝トーナメントの対戦カードの有無を確認できなかったため、中止しました。通信状況を確認して、もう一度お試しください。", onClose: () => setDialog(null) });
        return;
      }
      hasTournamentCard = hasTournamentCard || cards.length > 0;
    }
    if (hasTournamentCard) {
      setDialog({ title: "実行不可", message: `【${cls}】には既に決勝トーナメントの対戦カードがあります。本物の対戦カードや試合結果を上書きしないため、ダミーは作成できません。`, onClose: () => setDialog(null) });
      return;
    }
    const clsEntries = entries.filter(e => e.cls === cls);
    if (clsEntries.length < 2) {
      setDialog({ title: "エントリーが不足しています", message: `【${cls}】のエントリーが2組未満です。先に「テスト用自動エントリー生成」で組を作成してください。`, onClose: () => setDialog(null) });
      return;
    }
    const activeGroups = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].filter(g => clsEntries.some(e => e.group === g));
    const numPerGroup = getNumPerGroup(cls);
    const qualifierCount = activeGroups.length * numPerGroup;
    const slotCount = qualifierCount <= 2 ? 2 : qualifierCount <= 4 ? 4 : qualifierCount <= 8 ? 8 : 16;
    let levelSize = slotCount, level = 0;
    while (levelSize > 2) { levelSize = levelSize / 2; level++; }
    const finalSlots = [level * 100 + 1, level * 100 + 2];

    const tournamentMatchRule = getMatchRule(cls, 'tournament');
    const simulateScore = () => {
      const gamesToWin = tournamentMatchRule.gamesToWin || 1;
      const maxGames = gamesToWin * 2 - 1;
      const forceAll = !!tournamentMatchRule.forceAllGames;
      const gameScores = [];
      let team1Wins = 0, team2Wins = 0;
      for (let i = 0; i < maxGames; i++) {
        if (!forceAll && (team1Wins >= gamesToWin || team2Wins >= gamesToWin)) break;
        const gameRule = getGameRule(tournamentMatchRule, i);
        // デュース判定を気にせず必ず勝敗が付くよう、敗者側は勝者の点数より2点以上少なくする
        const loserScore = Math.max(0, gameRule.points - 2 - Math.floor(Math.random() * 4));
        if (Math.random() < 0.5) { gameScores.push({ team1: gameRule.points, team2: loserScore }); team1Wins++; }
        else { gameScores.push({ team1: loserScore, team2: gameRule.points }); team2Wins++; }
      }
      return gameScores;
    };

    const shuffled = [...clsEntries].sort(() => Math.random() - 0.5);
    const [a, b, c, d] = shuffled;
    const dummyMatches = [
      {
        id: `T-${cls}-${finalSlots[0]}-${finalSlots[1]}`, cls, group: '決勝', matchType: 'tournament', courtNumber: null,
        team1Id: a.id, team2Id: b.id, team1Score: null, team2Score: null,
        matchRule: tournamentMatchRule, gameScores: simulateScore(), status: 'completed',
        matchOrder: 99000, matchNo: null
      }
    ];
    if (c && d) {
      dummyMatches.push({
        id: `T3-${cls}`, cls, group: '3位決定戦', matchType: 'tournament', courtNumber: null,
        team1Id: c.id, team2Id: d.id, team1Score: null, team2Score: null,
        matchRule: tournamentMatchRule, gameScores: simulateScore(), status: 'completed',
        matchOrder: 99001, matchNo: null
      });
    }

    if (isSupabaseConfigured) {
      // 同じIDの試合が既にある場合は、上書きせずに失敗させる（upsertは使わない）
      const { error } = await supabase.from('matches').insert(dummyMatches.map(m => ({
        id: m.id, cls: m.cls, group_name: m.group, match_type: m.matchType, court_number: m.courtNumber,
        team1_id: m.team1Id, team2_id: m.team2Id, team1_score: m.team1Score, team2_score: m.team2Score,
        match_rule: m.matchRule, game_scores: m.gameScores, status: m.status, match_order: m.matchOrder, match_no: m.matchNo
      })));
      if (error) {
        setDialog({ title: "作成できませんでした", message: "ダミーの決勝結果を保存できませんでした。通信状況を確認して、もう一度お試しください。", onClose: () => setDialog(null) });
        fetchMatches();
        return;
      }
    }
    setMatches(prev => [...prev.filter(m => !dummyMatches.some(dm => dm.id === m.id)), ...dummyMatches]);
    setDialog({
      title: "表彰状テスト用データを作成しました",
      message: `【${cls}】の決勝${dummyMatches.length > 1 ? '・3位決定戦' : ''}を、テスト用のランダムな結果で完了扱いにしました。「表彰状」画面で確認できます。実際の大会結果ではありません。元に戻すには、データ管理の「ダミー結果を取り消す」を押してください（大会の前に、必ず取り消してください）。`,
      onClose: () => setDialog(null)
    });
  };

  // 姓・名欄のIME変換から、確定後の漢字ではなく変換前のひらがな読みを対応するふりがな欄へ自動反映する。
  // compositionend時点のデータは変換確定後の文字列（＝漢字）であることが多く読みとして使えないため、
  // compositionupdate中に見えている「まだひらがなのみ」の状態を随時バッファへ保持しておき、
  // 変換確定（compositionend）のタイミングでそのバッファを読みとして採用する
  // （ユーザーがふりがな欄を直接編集した後は上書きしない。読みの取得に失敗した場合は何もしない）
  const makeFuriganaAutofillHandler = (nameField, furiganaField) => (e) => {
    const val = e.data;
    if (val && /^[ぁ-んー]+$/.test(val)) {
      compositionReadingRef.current[nameField] = val;
    }
    if (e.type === 'compositionend') {
      const reading = compositionReadingRef.current[nameField];
      if (reading && !furiganaDirtyRef.current[nameField]) {
        setEntryForm(prev => ({ ...prev, [furiganaField]: reading }));
      }
      compositionReadingRef.current[nameField] = '';
    }
  };

  // 通信中に「エントリーを確定する」を続けて押しても、同じ組が二重に登録されないようにする
  const entrySubmittingRef = useRef(false);
  const [isEntrySubmitting, setIsEntrySubmitting] = useState(false);
  const handleEntrySubmit = async (e) => {
    e.preventDefault();
    if (entrySubmittingRef.current) return;
    entrySubmittingRef.current = true;
    setIsEntrySubmitting(true);
    try {
      await submitNewEntry();
    } finally {
      entrySubmittingRef.current = false;
      setIsEntrySubmitting(false);
    }
  };

  const submitNewEntry = async () => {
    const periodCheck = checkEntryPeriod(config);
    if (!periodCheck.ok) {
      setDialog({ title: "受付期間外です", message: periodCheck.message, onClose: () => setDialog(null) });
      return;
    }

    const generatedPassword = Math.floor(1000 + Math.random() * 9000).toString();
    const feeCat = entryForm.feeCategory || '一般';

    const clubRankValue = entryForm.clubRank !== '' && entryForm.clubRank != null ? parseInt(entryForm.clubRank, 10) : null;

    // 姓・名は保存時に結合し、従来どおり氏名1本の文字列（p1Name/p2Name）としても保持する
    const p1Name = `${entryForm.p1LastName}${entryForm.p1FirstName}`;
    const p2Name = `${entryForm.p2LastName}${entryForm.p2FirstName}`;

    const buildDbPayload = (id) => ({
      id,
      cls: entryForm.cls,
      contact: entryForm.contact,
      email: entryForm.email,
      club: entryForm.club,
      p1name: p1Name,
      p1lastname: entryForm.p1LastName,
      p1firstname: entryForm.p1FirstName,
      p1lastfurigana: entryForm.p1LastFurigana,
      p1firstfurigana: entryForm.p1FirstFurigana,
      p1club: entryForm.club,
      p1fee: feeCat,
      p2name: p2Name,
      p2lastname: entryForm.p2LastName,
      p2firstname: entryForm.p2FirstName,
      p2lastfurigana: entryForm.p2LastFurigana,
      p2firstfurigana: entryForm.p2FirstFurigana,
      p2club: entryForm.club,
      p2fee: feeCat,
      password: generatedPassword,
      checkedin: false,
      group: '未割り当て',
      tournamentposition: null,
      club_rank: clubRankValue
    });

    let newId;

    if (isSupabaseConfigured) {
      // ローカルのentries stateだけを根拠に採番すると同時エントリー時にID重複が起こり得るため、
      // 挿入直前にDBへ最大IDを問い合わせ、一意制約違反（同時衝突）が起きた場合は採番し直す
      let lastError = null;
      let succeeded = false;
      for (let attempt = 0; attempt < 5 && !succeeded; attempt++) {
        const { data: latest } = await supabase.from('entries').select('id').order('id', { ascending: false }).limit(1);
        const currentMax = (latest && latest[0]) ? (parseInt(latest[0].id, 10) || 0) : 0;
        newId = (currentMax + 1).toString().padStart(4, '0');

        const { error } = await supabase.from('entries').insert([buildDbPayload(newId)]);
        if (!error) {
          succeeded = true;
        } else if (error.code === '23505') {
          lastError = error;
        } else {
          lastError = error;
          break;
        }
      }
      if (!succeeded) {
        console.error("Entry error:", lastError);
        setDialog({ title: "エラー", message: "保存に失敗しました。詳細: " + (lastError ? lastError.message : "IDの採番に失敗しました。時間をおいて再度お試しください。"), onClose: () => setDialog(null) });
        return;
      }
    } else {
      const maxId = entries.reduce((max, ent) => Math.max(max, parseInt(ent.id, 10) || 0), 0);
      newId = (maxId + 1).toString().padStart(4, '0');
    }

    const newEntryState = {
      ...entryForm,
      p1Name,
      p2Name,
      p1Club: entryForm.club,
      p2Club: entryForm.club,
      p1Fee: feeCat,
      p2Fee: feeCat,
      feeCategory: feeCat,
      id: newId,
      password: generatedPassword,
      checkedIn: false,
      group: '未割り当て',
      tournamentPosition: null,
      clubRank: clubRankValue
    };

    setEntries([...entries, newEntryState]);
    setDialog({
      title: "エントリー完了",
      message: (
        <div className="text-left">
          <p className="mb-2 text-green-600 font-bold">受付が完了しました！</p>
          <div className="bg-gray-100 p-4 mt-4 rounded-lg">
             <div className="flex justify-between border-b pb-2 mb-2"><span className="text-gray-500">ID:</span><strong className="text-lg font-mono">{newId}</strong></div>
             <div className="flex justify-between"><span className="text-gray-500">パスワード (数字4桁):</span><strong className="text-orange-600 font-mono text-lg">{generatedPassword}</strong></div>
          </div>
          
          <div className="bg-red-50 border-l-4 border-red-500 p-3 mt-4 rounded">
             <p className="text-xs font-bold text-red-700">
               ⚠️ 注意：登録内容の修正・取消時に必要です
             </p>
             <p className="text-xs text-red-600 mt-1 font-bold">
               上記【ID】と【パスワード】の両方を、必ずメモやスクリーンショットで控えて保管してください。
             </p>
          </div>
        </div>
      ),
      onClose: () => { setDialog(null); setCurrentTab('home'); }
    });
    setEntryForm({ club: '', p1Name: '', p1LastName: '', p1FirstName: '', p1LastFurigana: '', p1FirstFurigana: '', p1Club: '', p2Name: '', p2LastName: '', p2FirstName: '', p2LastFurigana: '', p2FirstFurigana: '', p2Club: '', feeCategory: '一般', cls: config.classes[0] || '', contact: '', email: '', clubRank: '' });
  };

  // 修正中だった他の人の登録内容（連絡先・氏名など）を、入力フォームから消して、修正を終える
  const discardEditForm = () => {
    setEditMode(false);
    setCurrentEditId(null);
    setEditLogin({ id: '', password: '' });
    setEntryForm({ club: '', p1Name: '', p1LastName: '', p1FirstName: '', p1LastFurigana: '', p1FirstFurigana: '', p1Club: '', p2Name: '', p2LastName: '', p2FirstName: '', p2LastFurigana: '', p2FirstFurigana: '', p2Club: '', feeCategory: '一般', cls: config.classes[0] || '', contact: '', email: '', clubRank: '' });
  };

  const handleEditLogin = async (e) => {
    e.preventDefault();
    if (isEntryDeadlinePassed(config)) {
      setDialog({ title: "受付期間終了", message: ENTRY_DEADLINE_PASSED_MESSAGE(config), onClose: () => setDialog(null) });
      return;
    }
    if (!/^\d{4}$/.test(editLogin.password)) {
      setDialog({ title: "エラー", message: "パスワードは半角数字4桁で入力してください。", onClose: () => setDialog(null) });
      return;
    }
    // 受付IDは、全角の数字や、先頭の0を省いた入力（例：1）も受け付ける
    const typedId = String(editLogin.id || '').normalize('NFKC').trim();
    const loginId = /^\d{1,4}$/.test(typedId) ? typedId.padStart(4, '0') : typedId;
    // 参加者向け画面には他の人の連絡先・パスワードを配信しないため、IDとパスワードが一致する1件だけをDBに照会する
    let target = null;
    if (isSupabaseConfigured) {
      const { data, error } = await supabase.from('entries').select('*').eq('id', loginId).eq('password', editLogin.password).maybeSingle();
      if (error) {
        setDialog({ title: "エラー", message: "登録内容を確認できませんでした。通信状況を確認して再度お試しください。", onClose: () => setDialog(null) });
        return;
      }
      target = data ? mapEntryRow(data) : null;
    } else {
      target = entries.find(ent => ent.id === loginId && ent.password === editLogin.password) || null;
    }
    if (target) {
      setEntryForm({ ...target, feeCategory: target.feeCategory || target.p1Fee || '一般' });
      // 既存のふりがなを氏名の再入力で誤って上書きしないよう、編集開始時は自動補完を無効化しておく
      furiganaDirtyRef.current = { p1LastName: true, p1FirstName: true, p2LastName: true, p2FirstName: true };
      setCurrentEditId(target.id);
      setEditMode(true);
      setCurrentTab('entry');
    } else {
      setDialog({ title: "エラー", message: "IDまたはパスワードが間違っています。", onClose: () => setDialog(null) });
    }
  };

  const handleEditSubmit = async (e) => {
    e.preventDefault();
    // 受付期間終了後でも、大会当日のペア変更などに対応できるよう、管理者による編集は期限の対象外とする
    if (!isAdminLoggedIn && isEntryDeadlinePassed(config)) {
      setDialog({ title: "受付期間終了", message: ENTRY_DEADLINE_PASSED_MESSAGE(config), onClose: () => setDialog(null) });
      return;
    }
    const feeCat = entryForm.feeCategory || '一般';
    const clubRankValue = entryForm.clubRank !== '' && entryForm.clubRank != null ? parseInt(entryForm.clubRank, 10) : null;
    // 姓・名は保存時に結合し、従来どおり氏名1本の文字列（p1Name/p2Name）としても保持する
    const p1Name = `${entryForm.p1LastName}${entryForm.p1FirstName}`;
    const p2Name = `${entryForm.p2LastName}${entryForm.p2FirstName}`;
    // クラスを変えると、変更前のクラスの対戦カードやグループ分けと食い違う
    const editingEntry = entries.find(ent => ent.id === currentEditId);
    const isClassChanged = !!editingEntry && editingEntry.cls !== entryForm.cls;
    if (isClassChanged && matches.some(m => String(m.team1Id) === String(currentEditId) || String(m.team2Id) === String(currentEditId))) {
      setDialog({
        title: "クラスを変更できません",
        message: isAdminLoggedIn
          ? `このペアは【${editingEntry.cls}】の対戦カードに含まれているため、クラスを変更できません。先に「ドロー編成」で「未割り当て」へ移してください（試合が始まったクラスは移せません）。`
          : "このペアは対戦カードに含まれているため、クラスを変更できません。事務局へご連絡ください。",
        onClose: () => setDialog(null)
      });
      return;
    }
    const dbPayload = {
      cls: entryForm.cls,
      contact: entryForm.contact,
      email: entryForm.email,
      club: entryForm.club,
      p1name: p1Name,
      p1lastname: entryForm.p1LastName,
      p1firstname: entryForm.p1FirstName,
      p1lastfurigana: entryForm.p1LastFurigana,
      p1firstfurigana: entryForm.p1FirstFurigana,
      p1club: entryForm.club,
      p1fee: feeCat,
      p2name: p2Name,
      p2lastname: entryForm.p2LastName,
      p2firstname: entryForm.p2FirstName,
      p2lastfurigana: entryForm.p2LastFurigana,
      p2firstfurigana: entryForm.p2FirstFurigana,
      p2club: entryForm.club,
      p2fee: feeCat,
      club_rank: clubRankValue,
      // クラスが変わった場合は、変更前のクラスのグループ分けと順位を引き継がない
      ...(isClassChanged ? { group: '未割り当て', tournamentposition: null, tie_rank: null } : {})
    };

    if (isSupabaseConfigured) {
      const { error } = await supabase.from('entries').update(dbPayload).eq('id', currentEditId);
      if (error) {
         setDialog({ title: "エラー", message: "更新に失敗しました。", onClose: () => setDialog(null) });
         return;
      }
    }

    setEntries(entries.map(ent => ent.id === currentEditId ? { ...entryForm, p1Name, p2Name, p1Club: entryForm.club, p2Club: entryForm.club, p1Fee: feeCat, p2Fee: feeCat, feeCategory: feeCat, clubRank: clubRankValue, id: currentEditId, password: ent.password, checkedIn: ent.checkedIn, group: isClassChanged ? '未割り当て' : ent.group, tournamentPosition: isClassChanged ? null : ent.tournamentPosition, tieRank: isClassChanged ? null : ent.tieRank } : ent));
    setDialog({ title: "更新完了", message: "登録内容を更新しました。", onClose: () => { setDialog(null); setCurrentTab(isAdminLoggedIn ? 'admin' : 'home'); } });
    discardEditForm();
  };

  // エントリー一覧をExcel（.xlsx）としてダウンロードする
  const handleExportEntriesExcel = () => {
    if (!ensureFullEntries()) return;
    const rows = entries.map(ent => ({
      'クラス': ent.cls || '',
      '所属クラブ': ent.club || '',
      'クラブ内順位': typeof ent.clubRank === 'number' ? ent.clubRank : '',
      '選手1_姓': ent.p1LastName || '',
      '選手1_名': ent.p1FirstName || '',
      '選手1_姓ふりがな': ent.p1LastFurigana || '',
      '選手1_名ふりがな': ent.p1FirstFurigana || '',
      '選手2_姓': ent.p2LastName || '',
      '選手2_名': ent.p2FirstName || '',
      '選手2_姓ふりがな': ent.p2LastFurigana || '',
      '選手2_名ふりがな': ent.p2FirstFurigana || '',
      '区分': ent.feeCategory || ent.p1Fee || '一般',
      '連絡先': ent.contact || '',
      'メール': ent.email || ''
    }));
    const ws = XLSX.utils.json_to_sheet(rows, { header: ENTRY_EXCEL_COLUMNS });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'エントリー');
    const dateStr = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `エントリー一覧_${dateStr}.xlsx`);
  };

  // インポート用のひな形（ID・パスワード・受付済を含まない、Excelエクスポートと同一の列構成）をダウンロードする。
  // 記入例の行を1行入れておく。「クラス」列はあえて実在しないクラス名にしてあり、
  // 削除し忘れたまま取り込んでもエラー行として検出され、実データとして紛れ込まないようにしている
  const handleDownloadImportTemplate = () => {
    const exampleRow = {
      'クラス': '（記入例：この行は削除してください）',
      '所属クラブ': '紀北クラブ',
      'クラブ内順位': '',
      '選手1_姓': '山田',
      '選手1_名': '太郎',
      '選手1_姓ふりがな': 'やまだ',
      '選手1_名ふりがな': 'たろう',
      '選手2_姓': '鈴木',
      '選手2_名': '次郎',
      '選手2_姓ふりがな': 'すずき',
      '選手2_名ふりがな': 'じろう',
      '区分': '一般',
      '連絡先': '090-1234-5678',
      'メール': ''
    };
    const ws = XLSX.utils.json_to_sheet([exampleRow], { header: ENTRY_EXCEL_COLUMNS });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'エントリー');
    XLSX.writeFile(wb, 'エントリーインポート_ひな形.xlsx');
  };

  // Excelファイルを読み込み、列の対応関係を自動判定した上で「列の対応確認」画面を開く。
  // 実際の行ごとの検証・反映は、その画面で内容を確認（必要なら修正）した後に
  // proceedImportWithMappingで行う
  const handleImportEntriesFile = (file) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      let rows, columnMap, headerRow;
      try {
        const data = new Uint8Array(e.target.result);
        const wb = XLSX.read(data, { type: 'array' });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        headerRow = (XLSX.utils.sheet_to_json(sheet, { header: 1 })[0] || []).map(h => String(h ?? ''));
        columnMap = resolveImportColumnMap(headerRow);
        rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
      } catch (err) {
        setDialog({ title: "読み込みエラー", message: "Excelファイルの読み込みに失敗しました。エクスポートしたファイルの形式をご確認ください。", onClose: () => setDialog(null) });
        return;
      }
      setImportMapping({ headerRow, rows, columnMap });
    };
    reader.readAsArrayBuffer(file);
  };

  // 「列の対応確認」画面で承認された対応表（columnMap）を使って、実際に各行を検証する。
  // ID・パスワードはインポート項目に含めない（システムが自動採番するため）ため、
  // インポートされた行は常にすべて新規エントリーとして追加する。既存エントリーを
  // 更新したい場合はエントリー管理の「編集」から個別に行う
  // 実際の反映はその次の確認ダイアログでの承認後（applyImportedEntries）に行う
  // Excelの電話番号。数値のセルは先頭の0が欠けるため、0で始まらない9・10桁の数字には、0を補う
  const restorePhoneNumber = (value) => {
    const text = String(value ?? '').normalize('NFKC').trim();
    if (/^[1-9]\d{8,9}$/.test(text)) return formatPhoneNumber(`0${text}`);
    return /^[\d\s()‐‑‒–—―−ー-]+$/.test(text) ? formatPhoneNumber(text) : text;
  };

  // 同じ組かどうかを比べるための文字列（クラスと2人の氏名。空白・全角半角の違いと、2人の順番の違いは無視する）
  const getPairKey = (cls, name1, name2) => {
    const norm = (t) => String(t || '').normalize('NFKC').replace(/\s+/g, '');
    return JSON.stringify([norm(cls), ...[norm(name1), norm(name2)].sort()]);
  };

  const proceedImportWithMapping = () => {
    const { rows, columnMap } = importMapping;
    setImportMapping(null);

    const getCell = (row, field) => columnMap[field] ? row[columnMap[field]] : undefined;

    const errors = [];
    const toCreate = [];
    // 登録済みの組と、ファイルの中で重複している組は取り込まない（同じファイルを2回取り込んでも重複しないようにする）
    const registeredKeys = new Set(entries.map(ent => getPairKey(ent.cls, ent.p1Name, ent.p2Name)));
    const fileKeys = new Set();

    rows.forEach((row, idx) => {
      const rowNum = idx + 2; // 1行目は見出し行のため
      const cls = String(getCell(row, 'cls') ?? '').trim();
      const club = String(getCell(row, 'club') ?? '').trim();
      const p1LastName = String(getCell(row, 'p1LastName') ?? '').trim();
      const p1FirstName = String(getCell(row, 'p1FirstName') ?? '').trim();
      const p2LastName = String(getCell(row, 'p2LastName') ?? '').trim();
      const p2FirstName = String(getCell(row, 'p2FirstName') ?? '').trim();

      if (!cls || !config.classes.includes(cls)) {
        errors.push(`${rowNum}行目: クラス「${cls}」が出場クラスに見つかりません`);
        return;
      }
      if (!p1LastName || !p1FirstName || !p2LastName || !p2FirstName) {
        errors.push(`${rowNum}行目: 選手の氏名（姓・名）が不足しています`);
        return;
      }

      const pairKey = getPairKey(cls, `${p1LastName}${p1FirstName}`, `${p2LastName}${p2FirstName}`);
      if (registeredKeys.has(pairKey) || fileKeys.has(pairKey)) {
        errors.push(`${rowNum}行目: ${p1LastName}${p1FirstName}・${p2LastName}${p2FirstName}（${cls}）は、${registeredKeys.has(pairKey) ? '既に登録されています' : 'ファイルの中で重複しています'}`);
        return;
      }

      // 区分は、マスタ設定にあるものだけ受け付ける（表記の揺れがあると、金額が正しく計算されないため）
      const feeCategoryText = String(getCell(row, 'feeCategory') ?? '').trim() || '一般';
      if (!Object.prototype.hasOwnProperty.call(config.fees, feeCategoryText)) {
        errors.push(`${rowNum}行目: 区分「${feeCategoryText}」がマスタ設定にありません（${Object.keys(config.fees).join('・')}のいずれか）`);
        return;
      }

      const clubRankCell = getCell(row, 'clubRank');
      const record = {
        cls, club,
        clubRank: clubRankCell !== '' && clubRankCell != null ? parseInt(clubRankCell, 10) : null,
        p1LastName, p1FirstName,
        p1LastFurigana: String(getCell(row, 'p1LastFurigana') ?? '').trim(),
        p1FirstFurigana: String(getCell(row, 'p1FirstFurigana') ?? '').trim(),
        p2LastName, p2FirstName,
        p2LastFurigana: String(getCell(row, 'p2LastFurigana') ?? '').trim(),
        p2FirstFurigana: String(getCell(row, 'p2FirstFurigana') ?? '').trim(),
        feeCategory: feeCategoryText,
        contact: restorePhoneNumber(getCell(row, 'contact')),
        email: String(getCell(row, 'email') ?? '').trim(),
        checkedIn: false // 受付済はインポート対象外。実際の受付処理は当日「受付処理」画面から行う
      };

      fileKeys.add(pairKey);
      const password = Math.floor(1000 + Math.random() * 9000).toString();
      toCreate.push({ ...record, password });
    });

    // バックアップの要否は「Excelインポート」ボタン押下時点（handleStartImport）で既に確認済みのため、
    // ここでは反映内容の確認のみ行う
    setDialog({
      title: "インポート内容の確認",
      message: (
        <div className="text-left space-y-2 text-sm">
          <div>新規作成: <strong>{toCreate.length}件</strong></div>
          {errors.length > 0 && (
            <div className="bg-red-50 border border-red-200 rounded p-2 text-red-700 max-h-40 overflow-y-auto">
              <div className="font-bold mb-1">スキップされる行（{errors.length}件）:</div>
              {errors.map((err, i) => <div key={i}>{err}</div>)}
            </div>
          )}
          {toCreate.length === 0 && <div className="text-gray-500">追加できる行がありませんでした。</div>}
        </div>
      ),
      confirmText: toCreate.length > 0 ? "この内容で反映する" : undefined,
      confirmBg: "bg-[#2c5f4e] hover:bg-[#1f4236]",
      onConfirm: toCreate.length > 0 ? () => applyImportedEntries(toCreate) : undefined,
      onClose: () => setDialog(null)
    });
  };

  // 「Excelインポート」ボタン押下時点で、データ削除時と同様にローカルバックアップを取るか選べる
  // 確認ダイアログを表示し、選択後にファイル選択ダイアログを開く
  const handleStartImport = () => {
    confirmDestructiveAction(
      "Excelインポート",
      "Excelファイルから読み込んだ内容を、新規エントリーとして追加します。",
      () => entryImportFileInputRef.current?.click(),
      "インポート"
    );
  };

  // 確認ダイアログ承認後、実際にSupabase・ローカルstateへ反映する（インポートは常に新規追加）
  const applyImportedEntries = async (toCreate) => {
    setDialog(null);
    setLoading(true);

    let currentMaxId = entries.reduce((max, ent) => Math.max(max, parseInt(ent.id, 10) || 0), 0);
    const createdEntries = [];
    let skippedCount = 0; // 確認している間に、他の端末などで登録された組
    let isStopped = false; // 保存に失敗したため、途中で止めた
    const registeredKeys = new Set();
    if (isSupabaseConfigured) {
      const { data: rows, error } = await supabase.from('entries').select('cls,p1name,p2name');
      if (error || !rows) {
        setLoading(false);
        setDialog({ title: "インポートできません", message: "登録済みのエントリーを確認できなかったため、インポートを中止しました（1件も追加していません）。通信状況を確認して、もう一度お試しください。", onClose: () => setDialog(null) });
        return;
      }
      rows.forEach(r => registeredKeys.add(getPairKey(r.cls, r.p1name, r.p2name)));
    }
    for (const rec of toCreate) {
      const p1Name = `${rec.p1LastName}${rec.p1FirstName}`;
      const p2Name = `${rec.p2LastName}${rec.p2FirstName}`;
      if (registeredKeys.has(getPairKey(rec.cls, p1Name, p2Name))) { skippedCount += 1; continue; }
      let newId;
      if (isSupabaseConfigured) {
        let succeeded = false;
        for (let attempt = 0; attempt < 5 && !succeeded; attempt++) {
          const { data: latest } = await supabase.from('entries').select('id').order('id', { ascending: false }).limit(1);
          const dbMax = (latest && latest[0]) ? (parseInt(latest[0].id, 10) || 0) : 0;
          currentMaxId = Math.max(currentMaxId, dbMax);
          newId = (currentMaxId + 1).toString().padStart(4, '0');
          const { error } = await supabase.from('entries').insert([{
            id: newId, cls: rec.cls, contact: rec.contact, email: rec.email, club: rec.club,
            p1name: p1Name, p1lastname: rec.p1LastName, p1firstname: rec.p1FirstName,
            p1lastfurigana: rec.p1LastFurigana, p1firstfurigana: rec.p1FirstFurigana,
            p1club: rec.club, p1fee: rec.feeCategory,
            p2name: p2Name, p2lastname: rec.p2LastName, p2firstname: rec.p2FirstName,
            p2lastfurigana: rec.p2LastFurigana, p2firstfurigana: rec.p2FirstFurigana,
            p2club: rec.club, p2fee: rec.feeCategory,
            password: rec.password, checkedin: rec.checkedIn, group: '未割り当て',
            tournamentposition: null, club_rank: rec.clubRank
          }]);
          if (!error) { succeeded = true; currentMaxId += 1; }
          else if (error.code !== '23505') break;
        }
        // 保存できなかった組を画面に追加しない。続けても失敗する見込みが高いため、ここで止める
        if (!succeeded) { isStopped = true; break; }
      } else {
        currentMaxId += 1;
        newId = currentMaxId.toString().padStart(4, '0');
      }
      createdEntries.push({
        id: newId, cls: rec.cls, contact: rec.contact, email: rec.email, club: rec.club,
        p1Name, p1LastName: rec.p1LastName, p1FirstName: rec.p1FirstName,
        p1LastFurigana: rec.p1LastFurigana, p1FirstFurigana: rec.p1FirstFurigana,
        p1Club: rec.club, p1Fee: rec.feeCategory,
        p2Name, p2LastName: rec.p2LastName, p2FirstName: rec.p2FirstName,
        p2LastFurigana: rec.p2LastFurigana, p2FirstFurigana: rec.p2FirstFurigana,
        p2Club: rec.club, p2Fee: rec.feeCategory,
        feeCategory: rec.feeCategory, password: rec.password, checkedIn: rec.checkedIn,
        group: '未割り当て', tournamentPosition: null, clubRank: rec.clubRank
      });
    }

    setEntries(prev => [...prev, ...createdEntries.filter(c => !prev.some(e => e.id === c.id))]);

    setLoading(false);
    const skippedText = skippedCount > 0 ? `（既に登録されていた${skippedCount}件は追加していません）` : '';
    const restCount = toCreate.length - createdEntries.length - skippedCount;
    setDialog(isStopped ? {
      title: "インポートを途中で中止しました",
      message: `保存に失敗したため、途中で中止しました。${createdEntries.length}件を追加し、${restCount}件は追加していません${skippedText}。通信状況を確認して、同じファイルをもう一度取り込んでください（追加済みの組は、重複して登録されません）。`,
      onClose: () => setDialog(null)
    } : { title: "インポート完了", message: `新規エントリー ${createdEntries.length}件を追加しました${skippedText}。`, onClose: () => setDialog(null) });
    if (isStopped) fetchEntries();
  };

  // エントリー削除時の対戦カードの扱いを判定する。まだ試合が始まっていない（予選の待機中だけの）対戦カードは
  // エントリーと一緒に削除して整合を保つ。試合が始まっている・結果が入力済み・決勝トーナメントの対戦カードに
  // 含まれる場合は削除できない（途中の欠場は、スコア入力の「棄権」で処理する）
  const getEntryDeletionPlan = (id) => {
    const involved = matches.filter(m => String(m.team1Id) === String(id) || String(m.team2Id) === String(id));
    const blocked = involved.some(m => m.matchType === 'tournament' || m.status !== 'waiting' || m.courtNumber !== null || isMatchScored(m));
    return { involved, blocked };
  };

  // 削除を確認したあとに、DBの最新の対戦カードで、削除してよいかを調べ直す（確認している間に、他の端末で試合が始まることがある）
  // 返り値：削除する対戦カード。削除できない・確認できない場合は、案内を表示してnull
  const getLatestInvolvedMatches = async (id, p1Name) => {
    if (!isSupabaseConfigured) return getEntryDeletionPlan(id).involved;
    await waitForMatchWrites();
    const columns = 'id,match_type,status,court_number';
    const results = await Promise.all([
      supabase.from('matches').select(columns).eq('team1_id', id),
      supabase.from('matches').select(columns).eq('team2_id', id)
    ]);
    if (results.some(r => r.error || !r.data)) {
      setDialog({ title: "エラー", message: "対戦カードの状況を確認できなかったため、中止しました。通信状況を確認して再度お試しください。", onClose: () => setDialog(null) });
      return null;
    }
    const rows = results.flatMap(r => r.data);
    if (rows.some(m => m.match_type === 'tournament' || m.status !== 'waiting' || m.court_number != null)) {
      setDialog({ title: "削除できません", message: `${p1Name} ペアは、試合が始まっている・結果が入力済み・決勝トーナメントの対戦カードがあるため、削除（取り消し）できません。`, onClose: () => setDialog(null) });
      fetchEntries();
      fetchMatches();
      return null;
    }
    return rows;
  };

  // エントリーと、それに紐づく待機中の対戦カードをDBと画面から削除する。DBの削除に失敗したらfalseを返す
  const deleteEntryAndMatches = async (id, involved) => {
    const matchIds = involved.map(m => m.id);
    if (isSupabaseConfigured) {
      if (matchIds.length > 0) {
        const { error: matchError } = await supabase.from('matches').delete().in('id', matchIds);
        if (matchError) return false;
      }
      const { error: entryError } = await supabase.from('entries').delete().eq('id', id);
      if (entryError) return false;
    }
    setEntries(prev => prev.filter(e => e.id !== id));
    if (matchIds.length > 0) setMatches(prev => prev.filter(m => !matchIds.includes(m.id)));
    return true;
  };

  const handleDeleteSelfEntry = (id, p1Name) => {
    if (isEntryDeadlinePassed(config)) {
      setDialog({ title: "受付期間終了", message: ENTRY_DEADLINE_PASSED_MESSAGE(config), onClose: () => setDialog(null) });
      return;
    }
    const { involved, blocked } = getEntryDeletionPlan(id);
    if (blocked) {
      setDialog({ title: "取り消せません", message: `${p1Name} ペアは、既に試合が始まっているため、ご自身では取り消せません。事務局へご連絡ください。`, onClose: () => setDialog(null) });
      return;
    }
    setDialog({
      title: "エントリー取消の確認",
      message: `${p1Name} ペアのエントリーを取り消します（登録が完全に削除されます）。本当によろしいですか？`,
      confirmText: "取消実行",
      confirmBg: "bg-red-600 hover:bg-red-700",
      onConfirm: async () => {
        const latest = await getLatestInvolvedMatches(id, p1Name);
        if (!latest) return;
        const deleted = await deleteEntryAndMatches(id, latest);
        if (!deleted) {
          setDialog({ title: "エラー", message: "取り消しに失敗しました。通信状況を確認して再度お試しください。", onClose: () => setDialog(null) });
          return;
        }
        discardEditForm();
        setDialog({
          title: "取消完了",
          message: "エントリーを取り消しました。",
          onClose: () => { setDialog(null); setCurrentTab('home'); }
        });
      },
      onClose: () => setDialog(null)
    });
  };

  const handleDeleteEntry = async (id, p1Name) => {
    const { involved, blocked } = getEntryDeletionPlan(id);
    if (blocked) {
      setDialog({
        title: "削除できません",
        message: `${p1Name} ペアは、試合が始まっている・結果が入力済み・決勝トーナメントの対戦カードがあるため、削除できません。欠場の場合は、「コート進行・スコア」のスコア入力で「棄権」を選んでください。`,
        onClose: () => setDialog(null)
      });
      return;
    }
    setDialog({
      title: "削除確認",
      message: involved.length > 0
        ? `${p1Name} ペアのエントリーを削除しますか？作成済みの対戦カード（${involved.length}試合）も一緒に削除されます。`
        : `${p1Name} ペアのエントリーを削除しますか？`,
      confirmText: "削除する",
      confirmBg: "bg-red-600 hover:bg-red-700",
      onConfirm: async () => {
        const latest = await getLatestInvolvedMatches(id, p1Name);
        if (!latest) return;
        const deleted = await deleteEntryAndMatches(id, latest);
        setDialog(deleted ? null : { title: "エラー", message: "削除に失敗しました。通信状況を確認して再度お試しください。", onClose: () => setDialog(null) });
      },
      onClose: () => setDialog(null)
    });
  };

  const toggleCheckIn = async (id, currentStatus) => {
    const newStatus = !currentStatus;
    const applyChange = async () => {
      setEntries(prev => prev.map(e => e.id === id ? {...e, checkedIn: newStatus} : e));
      if (isSupabaseConfigured) {
        await supabase.from('entries').update({ checkedin: newStatus }).eq('id', id);
      }
    };

    // 「済」→「未」への変更は受付取消にあたるため、誤タップ防止にダイアログで確認する
    if (currentStatus && !newStatus) {
      setDialog({
        title: "受付を取り消しますか？",
        message: (
          <div className="text-left text-sm text-gray-600">
            ID {id} の受付状態を「済」から「未」に戻します。よろしいですか？
          </div>
        ),
        confirmText: "受付を取り消す",
        confirmBg: "bg-orange-500 hover:bg-orange-600",
        onConfirm: () => { setDialog(null); applyChange(); },
        onClose: () => setDialog(null)
      });
      return;
    }

    await applyChange();
  };

  // ロックを保持していれば解放する（ログアウト・自動ログオフ時に呼ぶ）。
  // 自分が保持しているトークンと一致する場合のみ解放し、既に他端末に奪われたロックは誤って消さない
  const releaseAdminSession = async () => {
    const token = adminSessionTokenRef.current;
    adminSessionTokenRef.current = null;
    if (isSupabaseConfigured && token) {
      try {
        await supabase.from('admin_session').update({ token: null }).eq('id', adminSessionSlotRef.current || 1).eq('token', token);
      } catch (err) {
        console.error('管理者セッションの解放に失敗しました:', err);
      }
    }
  };

  // ログアウトしたときに、開いたままの管理者用の画面（結果入力・コール・審判変更・インポートなど）を閉じる
  const closeAdminScreens = () => {
    setScoreModal(null);
    setCallAnnouncement(null);
    setRefereeEditModal(null);
    setImportMapping(null);
    setTapMoveSelection(null);
    setDraggingMatchId(null);
    setRefTooltipOpenKey(null);
    setCustomCertOpen(false);
    discardEditForm(); // 管理者が編集していたエントリーの連絡先などを残さない
  };
  const logoutAdmin = () => {
    adminLoggedInRef.current = false; // 次の描画を待たずに、管理者用の保存処理を止める
    releaseAdminSession();
    setIsAdminLoggedIn(false);
    closeAdminScreens();
  };
  // 管理者の操作で結果を保存する前に、ログイン中かを確かめる（入力画面が残っていた場合の備え）
  const ensureAdminLoggedIn = () => {
    if (adminLoggedInRef.current) return true;
    closeAdminScreens();
    setDialog({ title: "ログアウトしています", message: "管理者ログインが切れているため、保存していません。もう一度ログインしてから操作してください。", onClose: () => setDialog(null) });
    return false;
  };

  const handleAdminLogout = () => logoutAdmin();

  // データ管理画面：本番DB／テストDBの切替。切替後は再読み込みして読み込み直す（管理者ログインは外れる）
  const applyDbMode = (toTest) => {
    try {
      if (toTest) localStorage.setItem(DB_MODE_STORAGE_KEY, 'test'); else localStorage.removeItem(DB_MODE_STORAGE_KEY);
    } catch (e) {
      setDialog({ title: "切り替えできません", message: "このブラウザでは設定を保存できないため、DBを切り替えられません。", onClose: () => setDialog(null) });
      return;
    }
    window.location.reload();
  };
  const handleSwitchDb = async (toTest) => {
    if (!toTest) {
      setDialog({
        title: "本番DBに戻す",
        message: "本番DBに切り替えます。画面を再読み込みするため、管理者ログインが外れます。",
        confirmText: "本番DBに戻す",
        confirmBg: "bg-emerald-700",
        onConfirm: () => { setDialog(null); applyDbMode(false); },
        onClose: () => setDialog(null)
      });
      return;
    }
    // テスト用テーブルが未作成なら、切り替えずに作成SQLを案内する
    const results = await Promise.all(TEST_DB_TABLES.map(t => supabaseClient.from(t + TEST_DB_SUFFIX).select('*').limit(1)));
    if (results.some(r => r.error)) {
      setDialog({
        title: "テストDBの準備が必要です",
        message: (
          <div className="text-left space-y-2 text-sm">
            <p>テスト用のテーブルがまだありません。SupabaseのSQL Editorで次のSQLを一度だけ実行してから、もう一度お試しください。</p>
            <pre className="bg-gray-100 border rounded p-2 text-xs overflow-x-auto select-all whitespace-pre">{TEST_DB_SETUP_SQL}</pre>
          </div>
        ),
        onClose: () => setDialog(null)
      });
      return;
    }
    setDialog({
      title: "テストDBに切り替え",
      message: "テストDBに切り替えます。この端末（ブラウザ）だけが対象で、他の端末や公開サイトの利用者は本番DBのままです。画面を再読み込みするため、管理者ログインが外れます。",
      confirmText: "テストDBに切り替える",
      onConfirm: () => { setDialog(null); applyDbMode(true); },
      onClose: () => setDialog(null)
    });
  };

  // マスタ設定画面：進行状況・対戦表の閲覧パスワードの設定・解除（「設定を保存」とは別に、その場で保存する）
  const saveViewerPassword = async (rawPassword) => {
    const value = normalizeViewerPassword(rawPassword);
    if (!isSupabaseConfigured) { setDialog({ title: "設定できません", message: "データベースに接続していないため、設定できません。", onClose: () => setDialog(null) }); return; }
    if (value && value.length < VIEWER_PASSWORD_MIN_LENGTH) {
      setDialog({ title: "設定できません", message: `パスワードは${VIEWER_PASSWORD_MIN_LENGTH}文字以上で入力してください。`, onClose: () => setDialog(null) });
      return;
    }
    const { error } = await supabaseClient.from(isTestDb ? 'settings_test' : 'settings').update({ viewer_password: value || null }).eq('id', 1);
    if (error) {
      if (isMissingColumnError(error, 'viewer_password')) {
        setDialog({
          title: "データベースの準備が必要です",
          message: (
            <div className="text-left space-y-2 text-sm">
              <p>閲覧パスワードを保存する列がまだありません。SupabaseのSQL Editorで次のSQLを一度だけ実行してから、もう一度お試しください。</p>
              <pre className="bg-gray-100 border rounded p-2 text-xs overflow-x-auto select-all whitespace-pre-wrap">{VIEWER_PASSWORD_COLUMN_SQL}</pre>
            </div>
          ),
          onClose: () => setDialog(null)
        });
      } else {
        setDialog({ title: "保存できませんでした", message: "通信状況を確認して、もう一度お試しください。", onClose: () => setDialog(null) });
      }
      return;
    }
    setViewerPasswordCurrent(value);
    setViewerPasswordNew('');
    setDialog({
      title: value ? "閲覧パスワードを設定しました" : "閲覧パスワードを解除しました",
      message: value ? (
        <div className="text-left space-y-2 text-sm">
          <p>「当日の進行状況・対戦表」を開くには、このパスワードの入力が必要になります。参加者へお知らせください。</p>
          <p className="font-mono font-bold text-lg">パスワード：{value}</p>
        </div>
      ) : "「当日の進行状況・対戦表」は、パスワードなしで誰でも見られる状態になりました。",
      onClose: () => setDialog(null)
    });
  };

  // マスタ設定画面：管理者パスワードの変更
  const [pwChangeForm, setPwChangeForm] = useState({ current: '', next: '', confirm: '' });
  const handleChangeAdminPassword = async () => {
    const { current, next, confirm } = pwChangeForm;
    const fail = (message) => setDialog({ title: "パスワードを変更できません", message, onClose: () => setDialog(null) });
    if (!isSupabaseConfigured) { fail('データベースに接続していないため、パスワードを変更できません。'); return; }
    let stored;
    try {
      stored = await fetchAdminPasswordHash();
    } catch (err) {
      fail('現在のパスワードを確認できませんでした。通信状況を確認して再度お試しください。');
      return;
    }
    if (!(await verifyAdminPassword(current, stored))) { fail('現在のパスワードが違います。'); return; }
    if (next.length < ADMIN_PASSWORD_MIN_LENGTH) { fail(`新しいパスワードは${ADMIN_PASSWORD_MIN_LENGTH}文字以上で入力してください。`); return; }
    if (next !== confirm) { fail('新しいパスワード（確認）が一致しません。'); return; }
    if (next === current) { fail('新しいパスワードが現在のパスワードと同じです。'); return; }
    if (!(window.crypto && window.crypto.subtle)) { fail('このブラウザ・接続ではパスワードの暗号化ができません（HTTPSまたはlocalhostで開いてください）。'); return; }

    const { data: updatedRows, error } = await supabaseClient.from('settings').update({ admin_password_hash: await hashAdminPassword(next) }).eq('id', 1).select('id');
    if (!error && (!updatedRows || updatedRows.length === 0)) { fail('設定の行を更新できなかったため、パスワードは変更されていません。'); return; }
    if (error) {
      if (isMissingHashColumnError(error)) {
        setDialog({
          title: "データベースの準備が必要です",
          message: (
            <div className="text-left space-y-2 text-sm">
              <p>パスワードを保存する列がまだありません。SupabaseのSQL Editorで次のSQLを一度だけ実行してから、もう一度お試しください。</p>
              <pre className="bg-gray-100 border rounded p-2 text-xs overflow-x-auto select-all">ALTER TABLE settings ADD COLUMN IF NOT EXISTS admin_password_hash text;</pre>
            </div>
          ),
          onClose: () => setDialog(null)
        });
      } else {
        fail('保存に失敗しました。通信状況を確認して再度お試しください。');
      }
      return;
    }
    setPwChangeForm({ current: '', next: '', confirm: '' });
    setDialog({ title: "変更完了", message: "管理者パスワードを変更しました。次回のログインから新しいパスワードが必要です。", onClose: () => setDialog(null) });
  };

  // 管理者ログインの枠（台数分の行）のうち、空いているものを1つ取る。通信できない場合はthrowする
  // 返り値：slot＝取れた枠（空きが無ければnull）／slotRowMissing＝枠の行が無く、作成もできなかった
  const claimAdminSlot = async () => {
    const { data: rows, error: readError } = await supabase.from('admin_session').select('*').in('id', ADMIN_SESSION_SLOT_IDS);
    if (readError) throw readError;
    const rowById = new Map((rows || []).map(r => [r.id, r]));
    const token = `${Date.now()}-${Math.random().toString(36).slice(2)}`;
    const nowIso = new Date().toISOString();
    let slotRowMissing = false;
    for (const slotId of ADMIN_SESSION_SLOT_IDS) {
      const row = rowById.get(slotId);
      if (!row) {
        // 2台目以降の枠の行が未作成の場合は作成を試みる（作成できない＝権限の都合などの場合は、SQLでの準備を案内する）
        const { error: insertError } = await supabase.from('admin_session').insert({ id: slotId, token, updated_at: nowIso });
        if (!insertError) return { slot: slotId, token, slotRowMissing };
        slotRowMissing = true;
        continue;
      }
      const isFree = !row.token || (Date.now() - new Date(row.updated_at).getTime() >= ADMIN_SESSION_STALE_MS);
      if (!isFree) continue;
      // 他の端末が同時に同じ枠を取りに来ても片方だけが成功するよう、読み取った時点の状態と一致する場合だけ更新する
      let claim = supabase.from('admin_session').update({ token, updated_at: nowIso }).eq('id', slotId);
      claim = row.token ? claim.eq('token', row.token) : claim.is('token', null);
      const { data: claimed, error: claimError } = await claim.select();
      if (claimError) throw claimError;
      if (claimed && claimed.length === 1) return { slot: slotId, token, slotRowMissing };
    }
    return { slot: null, token: null, slotRowMissing };
  };

  const handleAdminLogin = async (e) => {
    e.preventDefault();
    let passwordOk = false;
    try {
      passwordOk = await verifyAdminPassword(adminPassword, await fetchAdminPasswordHash());
    } catch (err) {
      console.error('管理者パスワードの確認に失敗しました:', err);
      setDialog({ title: "エラー", message: "パスワードを確認できませんでした。通信状況を確認して再度お試しください。", onClose: () => setDialog(null) });
      return;
    }
    if (!passwordOk) {
      setDialog({ title: "エラー", message: "パスワードが間違っています。", onClose: () => setDialog(null) });
      return;
    }

    if (isSupabaseConfigured) {
      try {
        const { slot: claimedSlot, token, slotRowMissing } = await claimAdminSlot();
        if (claimedSlot === null) {
          setDialog({
            title: "ログイン不可",
            message: slotRowMissing ? (
              <div className="text-left space-y-2 text-sm">
                <p>既に他の端末で管理者ログイン中です。2台目以降でログインするには、SupabaseのSQL Editorで次のSQLを一度だけ実行してください。</p>
                <pre className="bg-gray-100 border rounded p-2 text-xs overflow-x-auto select-all whitespace-pre-wrap">{ADMIN_SESSION_SLOT_SQL}</pre>
              </div>
            ) : `既に${ADMIN_MAX_SESSIONS}台の端末で管理者ログイン中です。暫くしてから再度お試しください。`,
            onClose: () => setDialog(null)
          });
          return;
        }
        adminSessionTokenRef.current = token;
        adminSessionSlotRef.current = claimedSlot;
      } catch (err) {
        // ロック確認自体が通信エラーで失敗した場合、締め出しを避けるためログインは許可する
        console.error('管理者セッションの確認に失敗しました:', err);
      }
    }

    adminLastActivityRef.current = Date.now();
    setIsAdminLoggedIn(true);
    setAdminPassword('');
    setCurrentTab('admin');
  };

  // ログイン中は定期的にハートビートを送ってロックを維持し、
  // ページを離れる/タブを閉じるなどでハートビートが途絶えた場合はADMIN_SESSION_STALE_MS後に他端末がログイン可能になる
  useEffect(() => {
    if (!isAdminLoggedIn || !isSupabaseConfigured) return;
    let isBeating = false;
    let isStopped = false;
    const beat = async () => {
      if (isBeating) return;
      isBeating = true;
      try {
        const token = adminSessionTokenRef.current;
        if (token) {
          const { data, error } = await supabase.from('admin_session').update({ updated_at: new Date().toISOString() }).eq('id', adminSessionSlotRef.current || 1).eq('token', token).select('id');
          if (error || !data || data.length > 0) return; // 通信の失敗では判断しない
        }
        // 自分の枠が無い（パソコンのスリープなどで生存確認が途絶え、他の端末に取られた／画面を離れたときに解放された／
        // ログイン時に確認できなかった）。空いている枠があれば取り直し、無ければログアウトする
        if (isStopped || adminSessionTokenRef.current !== token) return;
        const claimed = await claimAdminSlot();
        if (claimed.slot !== null) {
          if (isStopped || !adminLoggedInRef.current) {
            await supabase.from('admin_session').update({ token: null }).eq('id', claimed.slot).eq('token', claimed.token);
            return;
          }
          adminSessionTokenRef.current = claimed.token;
          adminSessionSlotRef.current = claimed.slot;
          return;
        }
        if (isStopped || claimed.slotRowMissing) return;
        adminSessionTokenRef.current = null;
        logoutAdmin();
        setCurrentTab('home');
        setDialog({ title: "ログアウトしました", message: `この端末の管理者ログインの枠が、他の端末に使われました（パソコンのスリープなどで、約1分以上通信が途絶えると、他の端末がログインできるようになります）。同時にログインできるのは${ADMIN_MAX_SESSIONS}台までです。続ける場合は、他の端末をログアウトしてから、もう一度ログインしてください。`, onClose: () => setDialog(null) });
      } catch (err) {
        console.error('管理者ログインの枠の確認に失敗しました:', err);
      } finally {
        isBeating = false;
      }
    };
    beat();
    const interval = setInterval(beat, ADMIN_HEARTBEAT_MS);
    // スリープや別タブから戻ったときは、次の生存確認を待たずに確かめる
    const onVisible = () => { if (document.visibilityState === 'visible') beat(); };
    document.addEventListener('visibilitychange', onVisible);
    return () => {
      isStopped = true;
      clearInterval(interval);
      document.removeEventListener('visibilitychange', onVisible);
    };
  }, [isAdminLoggedIn]);

  // タブを閉じる・ページを離れる（リロード含む）際に、ハートビート切れを待たず即座にロックを解放する。
  // 通常のfetchは画面遷移中に中断されがちなため、keepalive付きfetchで送信を試みる
  // （pagehideの方がbeforeunloadよりモバイル含め広く確実に発火するため両方登録する）
  useEffect(() => {
    if (!isAdminLoggedIn || !isSupabaseConfigured) return;
    const releaseOnUnload = () => {
      const token = adminSessionTokenRef.current;
      if (!token) return;
      try {
        fetch(`${supabaseUrl}/rest/v1/admin_session?id=eq.${adminSessionSlotRef.current || 1}&token=eq.${encodeURIComponent(token)}`, {
          method: 'PATCH',
          headers: {
            apikey: supabaseKey,
            Authorization: `Bearer ${supabaseKey}`,
            'Content-Type': 'application/json'
          },
          body: JSON.stringify({ token: null }),
          keepalive: true
        });
      } catch (err) {
        console.error('ページ終了時の管理者セッション解放に失敗しました:', err);
      }
    };
    window.addEventListener('pagehide', releaseOnUnload);
    window.addEventListener('beforeunload', releaseOnUnload);
    return () => {
      window.removeEventListener('pagehide', releaseOnUnload);
      window.removeEventListener('beforeunload', releaseOnUnload);
    };
  }, [isAdminLoggedIn]);

  // 受付処理画面を開くたびに、その時点の受付状態で「未」を上位に固定した表示順を作り直す
  useEffect(() => {
    if (adminTab !== 'reception') return;
    const snap = {};
    entries.forEach(e => { snap[e.id] = e.checkedIn; });
    setReceptionSortSnapshot(snap);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [adminTab === 'reception']);

  // マスタ設定で指定した時間、操作がなければ自動的にログオフする
  useEffect(() => {
    if (!isAdminLoggedIn) return;
    // 0は「ログオフしない」（自動ログオフを無効にする）
    if (config.adminIdleTimeoutMinutes === 0) return;
    const timeoutMinutes = config.adminIdleTimeoutMinutes || DEFAULT_ADMIN_IDLE_TIMEOUT_MINUTES;
    const timeoutMs = timeoutMinutes * 60 * 1000;
    adminLastActivityRef.current = Date.now();
    const markActivity = () => { adminLastActivityRef.current = Date.now(); };
    const events = ['mousemove', 'mousedown', 'keydown', 'touchstart', 'scroll'];
    events.forEach(ev => window.addEventListener(ev, markActivity));

    const checkInterval = setInterval(() => {
      if (Date.now() - adminLastActivityRef.current >= timeoutMs) {
        logoutAdmin();
        setCurrentTab('home');
        setDialog({ title: "自動ログオフ", message: `${timeoutMinutes}分間操作がなかったため、自動的にログオフしました。`, onClose: () => setDialog(null) });
      }
    }, 10000);

    return () => {
      events.forEach(ev => window.removeEventListener(ev, markActivity));
      clearInterval(checkInterval);
    };
  }, [isAdminLoggedIn, config.adminIdleTimeoutMinutes]);

  // スコア確定済（completed）の試合も、試合実績（スコア・結果）は保持したままコート解除できる
  const handleAssignCourt = async (matchId, courtNum) => {
    const targetMatch = matches.find(m => m.id === matchId);

    let updated = matches.map(m => {
      if (m.courtNumber === courtNum && courtNum !== null) {
        if (m.id === matchId) return { ...m, courtNumber: courtNum, status: isMatchScored(m) ? 'completed' : 'calling' };
        return { ...m, courtNumber: null, status: isMatchScored(m) ? 'completed' : 'waiting', ...(isMatchScored(m) ? {} : { inProgressAt: null, manualReferee: null }) };
      }
      if (m.id === matchId) {
        const isScored = isMatchScored(m);
        // コート解除時は手動設定した審判もあわせてクリアする（別コートへ再配置した際に、
        // 状況が変わって不適切になった手動指定がそのまま残ってしまうのを防ぐ）
        return {
          ...m,
          courtNumber: courtNum,
          status: courtNum ? (isScored ? 'completed' : 'calling') : (isScored ? 'completed' : 'waiting'),
          ...(courtNum === null ? { manualReferee: null, ...(isScored ? {} : { inProgressAt: null }) } : {})
        };
      }
      return m;
    });

    // コート解除で、以前このコートから押し出されていた完了済み試合が復元できる場合は復元する
    let restoredMatchId = null;
    const releasedCourt = targetMatch ? targetMatch.courtNumber : null;
    if (courtNum === null && releasedCourt !== null) {
      const candidateId = displacedCourtMatch[releasedCourt];
      const candidate = candidateId ? updated.find(m => m.id === candidateId) : null;
      const hasOtherActive = updated.some(m => Number(m.courtNumber) === Number(releasedCourt) && m.courtNumber !== null && m.status !== 'completed');
      if (candidate && candidate.courtNumber === null && candidate.status === 'completed' && !hasOtherActive) {
        restoredMatchId = candidateId;
        updated = updated.map(m => m.id === candidateId ? { ...m, courtNumber: releasedCourt } : m);
      }
    }

    setMatches(updated);

    if (restoredMatchId) {
      setDisplacedCourtMatch(prev => {
        const next = { ...prev };
        delete next[releasedCourt];
        return next;
      });
    }

    // コート解除時はロックを解除し、次に割り当てられた時点で審判を再計算させる
    if (courtNum === null) {
      setLockedReferees(prev => {
        const next = { ...prev };
        delete next[matchId];
        return next;
      });
    }

    if (isSupabaseConfigured) {
      // 最優先でこの試合自身の割当変更を反映する。以降の後片付け（押し出し・復元）が
      // 何らかの理由で失敗しても、肝心の操作だけは反映されない…という事態を避けるため
      const isScored = isMatchScored(targetMatch);
      await supabase.from('matches').update({
        court_number: courtNum,
        status: courtNum ? (isScored ? 'completed' : 'calling') : (isScored ? 'completed' : 'waiting'),
        ...(courtNum !== null ? {} : isScored ? { manual_referee: null } : getWaitingClearColumns())
      }).eq('id', matchId);

      try {
        if (courtNum !== null) {
          // スコア確定済（completed）の試合はDB上でも待機状態に巻き戻さない
          await supabase.from('matches').update({ court_number: null, status: 'waiting', ...getWaitingClearColumns() }).eq('court_number', courtNum).neq('status', 'completed').neq('id', matchId);
        }
        if (restoredMatchId) {
          await supabase.from('matches').update({ court_number: releasedCourt }).eq('id', restoredMatchId);
        }
      } catch (err) {
        console.error('コート割当の後片付け処理に失敗しました:', err);
      }
    }
  };

  // 「スコア解除」ボタン処理（ステータスを in_progress に戻す）
  // スコア入力ダイアログを開く。既存のgameScoresがあればそれを初期値にし、無ければ
  // 第1ゲーム分だけ空欄の入力行を用意する
  // options.rowTeamId：スコア入力表で押したマスの行の組（その組を左に表示する）
  // options.offCourt：コートを使わずに、紙の記録から入力する（未実施・コート外の予選の試合）
  const openScoreModal = (match, options = {}) => {
    // 決勝トーナメントが始まっているクラスの、終了した予選の結果は修正できない
    const startedMatch = match.matchType === 'league' && match.status === 'completed' ? getStartedTournamentMatch(match.cls) : null;
    if (startedMatch) {
      showLeagueResultLocked(startedMatch);
      return;
    }
    const initialGameScores = Array.isArray(match.gameScores) && match.gameScores.length > 0
      ? match.gameScores.map(g => ({ team1: g && g.team1 != null ? g.team1 : '', team2: g && g.team2 != null ? g.team2 : '' }))
      : [{ team1: '', team2: '' }];
    setScoreModal({ match, gameScores: initialGameScores, ...options });
  };

  // スコア入力表のマスを押したとき：未実施・コート外の予選の試合は、紙の記録からの入力として開く。
  // 未受付の組がいる場合は、確認してから開く。終了した試合は、スコア修正として開く
  const openPaperScoreModal = (match, rowTeamId) => {
    if (!ensureAdminLoggedIn()) return;
    const offCourt = match.matchType === 'league' && match.status === 'waiting' && match.courtNumber == null;
    if (!offCourt && match.status !== 'completed') return;
    const open = () => openScoreModal(match, { rowTeamId, offCourt });
    const unchecked = offCourt
      ? [match.team1Id, match.team2Id].map(id => entries.find(e => String(e.id) === String(id))).filter(e => e && !e.checkedIn)
      : [];
    if (unchecked.length > 0) {
      setDialog({
        title: "未受付の組がいます",
        message: `${unchecked.map(e => getTeamNameWithClub(e.id)).join('、')} は、まだ受付が済んでいません。このまま試合結果を入力しますか？`,
        confirmText: "入力する",
        confirmBg: "bg-orange-500 hover:bg-orange-600",
        closeText: "キャンセル",
        onConfirm: () => { setDialog(null); open(); },
        onClose: () => setDialog(null)
      });
      return;
    }
    open();
  };

  const getTournamentChangePlan = (targetMatch, nextResult) => planTournamentResultChange({
    match: targetMatch,
    matches,
    slotCount: getTournamentSlotCount(targetMatch.cls),
    previousResult: targetMatch.status === 'completed' ? getMatchResult(targetMatch) : null,
    nextResult,
    positionOf: (id) => {
      const ent = entries.find(e => String(e.id) === String(id));
      return ent ? ent.tournamentPosition : null;
    }
  });

  // 後の試合が進行しているため、勝敗を変えられないことを知らせる
  const showTournamentChangeBlocked = (blockedMatch) => {
    const matchNo = typeof blockedMatch.matchNo === 'number' ? `第${blockedMatch.matchNo}試合` : '';
    const state = blockedMatch.status === 'completed' ? '既に終了している' : 'コートに配置されている';
    setScoreModal(null);
    setDialog({
      title: "勝敗を変更できません",
      message: `この試合の後の${blockedMatch.group}（${matchNo}）が${state}ため、勝敗の変更や取り消しはできません。先にその試合を取り消してください（結果を入力済みの場合はスコア解除、コートに配置中の場合は「戻る」でコートから外します）。`,
      onClose: () => setDialog(null)
    });
  };

  // 決勝トーナメントの枠と、後の対戦カードの変更を反映する。保存に1つでも失敗したらfalseを返す
  const applyTournamentChange = async (plan) => {
    const changedMatchIds = [...plan.removeMatchIds, ...plan.teamChanges.map(c => c.matchId)];
    if (plan.positions.length > 0) {
      setEntries(prev => prev.map(e => {
        const change = plan.positions.find(p => String(p.id) === String(e.id));
        return change ? { ...e, tournamentPosition: change.position } : e;
      }));
    }
    if (changedMatchIds.length > 0) {
      setMatches(prev => prev.filter(m => !plan.removeMatchIds.includes(m.id)).map(m => {
        const change = plan.teamChanges.find(c => c.matchId === m.id);
        return change ? { ...m, team1Id: change.team1Id, team2Id: change.team2Id } : m;
      }));
      setLockedReferees(prev => {
        const next = { ...prev };
        changedMatchIds.forEach(id => { delete next[id]; });
        return next;
      });
    }
    if (isSupabaseConfigured) {
      const results = await Promise.all(plan.positions.map(p => supabase.from('entries').update({ tournamentposition: p.position }).eq('id', p.id)));
      if (plan.removeMatchIds.length > 0) results.push(await supabase.from('matches').delete().in('id', plan.removeMatchIds));
      results.push(...await Promise.all(plan.teamChanges.map(c => supabase.from('matches').update({ team1_id: c.team1Id, team2_id: c.team2Id }).eq('id', c.matchId))));
      if (results.some(r => r.error)) {
        // 画面を、実際に保存されている内容に戻す
        fetchEntries();
        fetchMatches();
        return false;
      }
    }
    return true;
  };

  // 試合結果の保存に失敗したときの案内（入力画面は開いたままにして、そのまま保存し直せるようにする）
  const showResultSaveFailed = () => {
    setDialog({ title: "保存できませんでした", message: "試合結果を保存できませんでした。通信状況を確認して、もう一度保存してください。", onClose: () => setDialog(null) });
    fetchEntries();
    fetchMatches();
  };
  // 試合の結果を比べるための文字列（未入力なら'open'）。確認している間に、他の端末で結果が変わっていないかを調べるために使う
  const getResultSignature = (status, gameScores, forfeitWinnerId) => (status !== 'completed' ? 'open' : JSON.stringify([
    String(forfeitWinnerId || ''),
    (gameScores || []).map(g => [Number(g && g.team1), Number(g && g.team2)])
  ]));
  const signatureOf = (m) => getResultSignature(m.status, m.gameScores, m.forfeitWinnerId);

  // 他の端末で削除された・出場組や結果が変わった試合だったときの案内（結果は保存しない）
  const showMatchGone = (targetMatch, isDeleted, isResultChanged = false) => {
    const matchNo = typeof targetMatch.matchNo === 'number' ? `第${targetMatch.matchNo}試合` : 'この試合';
    setScoreModal(null);
    if (isDeleted) {
      // 全件が削除された場合は、取り直しでは画面から消えないため、ここで取り除く
      setMatches(prev => prev.filter(m => m.id !== targetMatch.id));
      setLockedReferees(prev => {
        const next = { ...prev };
        delete next[targetMatch.id];
        return next;
      });
    }
    setDialog({
      title: "保存していません",
      message: `${matchNo}（${targetMatch.cls} ${getTeamNameWithClub(targetMatch.team1Id)} 対 ${getTeamNameWithClub(targetMatch.team2Id)}）は、他の端末で${isDeleted ? '削除された' : isResultChanged ? '結果が入力または変更された' : '出場組が変更された'}ため、操作を中止しました。結果は保存していません。最新の対戦カードを確認してください。`,
      onClose: () => setDialog(null)
    });
    fetchEntries();
    fetchMatches();
  };
  // 結果を書き込む前に、その試合がDBに残っていて、出場組も同じかを確認する。
  // 無い試合への書き込みは、エラーにならずに0件の更新で終わるため、確認しないと保存できたように見えてしまう
  const ensureMatchExists = async (targetMatch) => {
    if (!isSupabaseConfigured) return true;
    await waitForMatchWrites();
    const { data, error } = await supabase.from('matches').select('id,team1_id,team2_id,status,game_scores,forfeit_winner_id').eq('id', targetMatch.id).maybeSingle();
    if (error) {
      showResultSaveFailed();
      return false;
    }
    const isSameTeams = !!data && String(data.team1_id) === String(targetMatch.team1Id) && String(data.team2_id) === String(targetMatch.team2Id);
    const isSameResult = !!data && getResultSignature(data.status, data.game_scores, data.forfeit_winner_id) === signatureOf(targetMatch);
    if (!isSameTeams || !isSameResult) showMatchGone(targetMatch, !data, isSameTeams);
    return isSameTeams && isSameResult;
  };
  // 保存に失敗したとき、画面の試合を、保存する前の内容に戻す
  const restoreMatch = (targetMatch) => setMatches(prev => prev.map(m => m.id === targetMatch.id ? targetMatch : m));
  // コートの試合を進める・戻す前に、DBの状態がこの画面と同じかを確認する（違えば、他の端末が先に操作している）
  const ensureMatchUnchanged = async (targetMatch) => {
    if (!isSupabaseConfigured) return true;
    await waitForMatchWrites();
    const { data, error } = await supabase.from('matches').select('id,status,court_number').eq('id', targetMatch.id).maybeSingle();
    const sameCourt = !!data && (data.court_number == null ? targetMatch.courtNumber == null : Number(data.court_number) === Number(targetMatch.courtNumber));
    if (!error && data && data.status === targetMatch.status && sameCourt) return true;
    setDialog({
      title: "操作を中止しました",
      message: error
        ? "現在の状況を確認できませんでした。通信状況を確認して、もう一度お試しください。"
        : "この試合は、他の端末で既に操作されています。最新の状態を表示します。",
      onClose: () => setDialog(null)
    });
    fetchEntries();
    fetchMatches();
    return false;
  };
  // 対戦カードを作り直す前に、他の端末でそのクラスの試合が始まっていないかを、DBの最新の状態で確認する
  const ensureClassNotStarted = async (cls, matchType = null) => {
    if (!isSupabaseConfigured) return true;
    await waitForMatchWrites();
    const query = supabase.from('matches').select('id,status,court_number').eq('cls', cls);
    const { data, error } = await (matchType ? query.eq('match_type', matchType) : query);
    if (!error && data && !data.some(m => m.status !== 'waiting' || m.court_number != null)) return true;
    setDialog({
      title: "操作を中止しました",
      message: error || !data
        ? "対戦カードの状況を確認できませんでした。通信状況を確認して、もう一度お試しください。"
        : `【${cls}】の試合が、他の端末で始まっています（コートに配置、または結果が入力されています）。最新の状態を表示します。`,
      onClose: () => setDialog(null)
    });
    fetchEntries();
    fetchMatches();
    return false;
  };
  // 試合結果は保存できたが、勝ち上がりの保存に失敗したときの案内
  const showAdvanceFailed = () => {
    setScoreModal(null);
    setDialog({ title: "勝ち上がりを保存できませんでした", message: "試合結果は保存しましたが、次の回戦への勝ち上がりを保存できませんでした。通信状況を確認して、「スコア修正」から同じ結果のまま、もう一度保存してください。", onClose: () => setDialog(null) });
  };
  // 決勝トーナメントの勝敗の変更・取り消しで、枠や後の対戦カードの保存に失敗したときの案内
  const showTournamentChangeFailed = () => {
    setScoreModal(null);
    setDialog({ title: "変更できませんでした", message: "決勝トーナメントの枠や後の対戦カードを保存できなかったため、中止しました。通信状況を確認して、もう一度お試しください。", onClose: () => setDialog(null) });
  };

  // 後の対戦カードを変更したときに、結果のダイアログに添える案内
  const getTournamentChangeNote = (plan) => {
    if (plan.removeMatchIds.length > 0) return `後の対戦カード${plan.removeMatchIds.length}件を削除しました。結果を入力し直した後、「ドロー編成」→「決勝トーナメント」の「決勝トーナメント対戦カードを生成」（3位決定戦は「3位決定戦の対戦カードを生成」）を押してください。`;
    if (plan.teamChanges.length > 0) return `勝者が変わったため、後の対戦カード${plan.teamChanges.length}件の出場組を入れ替えました。`;
    return '';
  };

  const showLeagueResultLocked = (startedMatch) => {
    const matchNo = typeof startedMatch.matchNo === 'number' ? `（第${startedMatch.matchNo}試合）` : '';
    setScoreModal(null);
    setDialog({
      title: "修正不可",
      message: `【${startedMatch.cls}】は決勝トーナメントの${startedMatch.group}${matchNo}が始まっている（コートに配置、または結果が入力されている）ため、予選の試合結果は修正・取り消しできません。`,
      onClose: () => setDialog(null)
    });
  };

  // 予選の結果を取り消す・修正すると、その結果をもとにした決勝の枠・対戦カードと、同じグループの抽選の順位は無効になる。
  // 一緒に初期化する内容を返す（textsは、確認画面に表示する内容。無ければ初期化するものは無い）
  const getLeagueChangeImpact = (targetMatch) => {
    const classEntries = entries.filter(e => e.cls === targetMatch.cls);
    const cardIds = matches.filter(m => m.cls === targetMatch.cls && m.matchType === 'tournament').map(m => m.id);
    const placedIds = classEntries.filter(e => e.tournamentPosition != null).map(e => e.id);
    const tieIds = classEntries.filter(e => e.group === targetMatch.group && e.tieRank != null).map(e => e.id);
    const texts = [
      cardIds.length > 0 && `決勝トーナメントの対戦カード${cardIds.length}件`,
      placedIds.length > 0 && `決勝トーナメントの枠（${placedIds.length}組）`,
      tieIds.length > 0 && `グループ${targetMatch.group}の抽選などで決めた順位`
    ].filter(Boolean);
    return { cardIds, placedIds, tieIds, texts };
  };

  // 予選の結果を修正する前の確認。決勝トーナメントの配置などを初期化してよいかを尋ねる
  const confirmLeagueChange = (targetMatch, impact, run) => setDialog({
    title: "予選の結果を修正します",
    message: (
      <div className="text-left space-y-2">
        <p className="text-amber-800 bg-amber-50 border border-amber-200 rounded-lg p-3 text-sm font-bold">
          {impact.cardIds.length > 0 || impact.placedIds.length > 0
            ? `⚠️ 【${targetMatch.cls}】の決勝トーナメントの配置を初期化して良いですか？`
            : `⚠️ 【${targetMatch.cls}】のグループ${targetMatch.group}の抽選などで決めた順位を初期化して良いですか？`}
        </p>
        <p className="text-sm">初期化する内容：{impact.texts.join('、')}</p>
        <p className="text-sm">修正した後に、決勝トーナメントの配置と対戦カードの生成をやり直してください。</p>
      </div>
    ),
    confirmText: "OK（初期化して修正する）",
    confirmBg: "bg-orange-500 hover:bg-orange-600",
    closeText: "キャンセル",
    onConfirm: async () => { setDialog(null); await run(); },
    onClose: () => setDialog(null)
  });

  // 予選の結果の修正・棄権で、決勝側の初期化や結果の保存に失敗したときの案内
  const showLeagueChangeFailed = (message) => {
    setScoreModal(null);
    setDialog({ title: "修正できませんでした", message, onClose: () => setDialog(null) });
    fetchEntries();
    fetchMatches();
  };

  // 決勝の枠・対戦カード・抽選の順位を初期化する。保存に失敗したらfalseを返す（予選の結果の取り消しも中止する）
  const clearLeagueDependents = async (impact) => {
    if (isSupabaseConfigured) {
      const steps = [
        impact.cardIds.length > 0 && (() => supabase.from('matches').delete().in('id', impact.cardIds)),
        impact.placedIds.length > 0 && (() => supabase.from('entries').update({ tournamentposition: null }).in('id', impact.placedIds)),
        impact.tieIds.length > 0 && (() => supabase.from('entries').update({ tie_rank: null }).in('id', impact.tieIds))
      ].filter(Boolean);
      for (const step of steps) {
        const { error } = await step();
        if (error) return false;
      }
    }
    if (impact.cardIds.length > 0) {
      setMatches(prev => prev.filter(m => !impact.cardIds.includes(m.id)));
      setLockedReferees(prev => {
        const next = { ...prev };
        impact.cardIds.forEach(id => { delete next[id]; });
        return next;
      });
    }
    if (impact.placedIds.length > 0 || impact.tieIds.length > 0) {
      setEntries(prev => prev.map(e => ({
        ...e,
        tournamentPosition: impact.placedIds.includes(e.id) ? null : e.tournamentPosition,
        tieRank: impact.tieIds.includes(e.id) ? null : e.tieRank
      })));
    }
    return true;
  };

  // askFirst：初期化するものが無くても、結果を消す前に確認する（コートカードの「戻る」用）
  // openedMatch：確認を表示した時点の試合。確認している間に、他の端末で結果が変わっていれば中止する
  const handleResetScore = async (matchId, confirmed = false, askFirst = false, openedMatch = null) => {
    if (!ensureAdminLoggedIn()) return;
    const targetMatch = matches.find(m => m.id === matchId);
    if (!targetMatch) return;
    if (openedMatch && signatureOf(openedMatch) !== signatureOf(targetMatch)) {
      showMatchGone(targetMatch, false, true);
      return;
    }

    // 決勝トーナメントが始まっているクラスでは、予選の結果を取り消せない
    const startedMatch = targetMatch.matchType === 'league' ? getStartedTournamentMatch(targetMatch.cls) : null;
    if (startedMatch) {
      showLeagueResultLocked(startedMatch);
      return;
    }

    // 予選の結果を取り消す場合は、決勝の枠・対戦カードなどが残らないようにする
    const leagueImpact = targetMatch.matchType === 'league' ? getLeagueChangeImpact(targetMatch) : null;
    const impactTexts = leagueImpact ? leagueImpact.texts : [];
    if (impactTexts.length > 0 && confirmed !== true) {
      setScoreModal(null);
      setDialog({
        title: "予選の結果を取り消します",
        message: `この試合の結果を取り消すと、【${targetMatch.cls}】の${impactTexts.join('、')}も初期化します。予選の結果を入力し直した後に、配置と対戦カードの生成をやり直してください。よろしいですか？`,
        confirmText: "取り消して初期化する",
        confirmBg: "bg-orange-500 hover:bg-orange-600",
        onConfirm: async () => { setDialog(null); await drawActionRef.current.resetScore(matchId, true, false, targetMatch); },
        onClose: () => setDialog(null)
      });
      return;
    }

    // 決勝トーナメントは、勝ち上がりを元に戻せることを先に確認する
    const tournamentChange = getTournamentChangePlan(targetMatch, null);
    if (tournamentChange.blockedBy) {
      showTournamentChangeBlocked(tournamentChange.blockedBy);
      return;
    }

    if (askFirst && confirmed !== true) {
      const scoreText = getScoreDisplayText(targetMatch);
      const removedCount = tournamentChange.removeMatchIds.length;
      setDialog({
        title: "試合結果を消します",
        message: `${typeof targetMatch.matchNo === 'number' ? `第${targetMatch.matchNo}試合 ` : ''}${getTeamNameWithClub(targetMatch.team1Id)} 対 ${getTeamNameWithClub(targetMatch.team2Id)}の結果${scoreText ? `（${scoreText}）` : ''}を消して、スコア入力の前に戻します。${removedCount > 0 ? `後の対戦カード${removedCount}件も削除します。` : ''}よろしいですか？`,
        confirmText: "結果を消して戻す",
        confirmBg: "bg-orange-500 hover:bg-orange-600",
        closeText: "キャンセル",
        onConfirm: async () => { setDialog(null); await drawActionRef.current.stepBack(matchId, true, targetMatch); },
        onClose: () => setDialog(null)
      });
      return;
    }

    if (!(await ensureMatchExists(targetMatch))) return;

    // 決勝側を先に初期化する（途中で失敗しても、予選の結果が無いのに枠だけが残る状態にならない）
    if (impactTexts.length > 0 && !(await clearLeagueDependents(leagueImpact))) {
      setScoreModal(null);
      setDialog({ title: "取り消せませんでした", message: "決勝トーナメントの枠や対戦カードを初期化できなかったため、予選の結果の取り消しを中止しました。通信状況を確認して、もう一度お試しください。", onClose: () => setDialog(null) });
      fetchEntries();
      fetchMatches();
      return;
    }

    if (!(await applyTournamentChange(tournamentChange))) {
      showTournamentChangeFailed();
      return;
    }

    // スコア解除時はコートに配置された状態で「スコア入力（in_progress）」に戻す
    const newStatus = targetMatch.courtNumber ? 'in_progress' : 'waiting';
    // コートから外れている試合は待機に戻るため、審判の記録も残さない。
    // 開始時刻は、どちらの場合も消す（残すと、入れ直したときに、取り消すまでの時間も試合の所要時間に含まれ、
    // 1ゲームの平均時間が狂う。開始時刻の無い試合は、平均の計算に含めない）
    const isBackToWaiting = newStatus === 'waiting';

    setMatches(prev => prev.map(m => m.id === matchId ? {
      ...m,
      team1Score: null,
      team2Score: null,
      gameScores: [],
      forfeitWinnerId: null,
      completedAt: null,
      status: newStatus,
      inProgressAt: null,
      ...(isBackToWaiting ? { manualReferee: null } : {})
    } : m));
    if (isBackToWaiting) {
      setLockedReferees(prev => {
        const next = { ...prev };
        delete next[matchId];
        return next;
      });
    }

    if (isSupabaseConfigured) {
      const { data: savedRows, error } = await supabase.from('matches').update({
        team1_score: null,
        team2_score: null,
        game_scores: [],
        forfeit_winner_id: null,
        completed_at: null,
        status: newStatus,
        in_progress_at: null,
        ...(isBackToWaiting ? getWaitingClearColumns() : {})
      }).eq('id', matchId).select('id');
      if (!error && savedRows && savedRows.length === 0) {
        showMatchGone(targetMatch, true);
        return;
      }
      if (error) {
        restoreMatch(targetMatch);
        setScoreModal(null);
        setDialog({ title: "取り消せませんでした", message: "試合結果の取り消しを保存できませんでした。通信状況を確認して、もう一度お試しください。", onClose: () => setDialog(null) });
        fetchEntries();
        fetchMatches();
        return;
      }
    }

    if (targetMatch.courtNumber !== null) {
      setLastCourtReferees(prev => {
        const next = { ...prev };
        delete next[targetMatch.courtNumber];
        return next;
      });
    }

    setScoreModal(null);

    const changeNote = impactTexts.length > 0
      ? `【${targetMatch.cls}】の${impactTexts.join('、')}も初期化しました。`
      : getTournamentChangeNote(tournamentChange);
    setDialog({
      title: "スコア解除完了",
      message: (
        <div className="text-left space-y-3">
           <div className="bg-amber-50 text-amber-800 p-3 rounded-lg font-bold text-sm flex items-center gap-2">
              <IconCheckCircle /> 試合結果（スコア）を解除し、{isBackToWaiting ? '待機中' : 'スコア入力状態'}に戻しました。
           </div>
           {changeNote && <p className="text-sm text-gray-700">{changeNote}</p>}
        </div>
      ),
      onClose: () => setDialog(null)
    });
  };

  drawActionRef.current.resetScore = handleResetScore;

  // コートカードの「戻る」操作：試合の状態をひとつ前の段階に戻す。
  // 試合済（completed）から戻す場合はスコアの削除を別途行う必要がないよう、
  // 既存のスコア解除処理（handleResetScore）をそのまま利用してスコアもあわせてクリアする。
  // それ以外は状態だけをひとつ前へ戻し、コール前（calling）からさらに戻す場合はコート解除として扱う
  // confirmed：試合結果を消すことを確認済み
  const handleStepBackStatus = async (matchId, confirmed = false, openedMatch = null) => {
    const targetMatch = matches.find(m => m.id === matchId);
    if (!targetMatch) return;

    if (targetMatch.status === 'completed') {
      await handleResetScore(matchId, false, confirmed !== true, openedMatch);
      return;
    }
    // 確認している間に、他の端末で既に戻されていた場合は、さらに戻さない
    if (confirmed === true) return;

    const prevStatus = targetMatch.status === 'in_progress' ? 'recepted'
      : targetMatch.status === 'recepted' ? 'calling'
      : null;

    if (!prevStatus) {
      await handleReleaseCourt(matchId);
      return;
    }

    if (!(await ensureMatchUnchanged(targetMatch))) return;
    setMatches(prev => prev.map(m => m.id === matchId ? { ...m, status: prevStatus, inProgressAt: null } : m));
    if (isSupabaseConfigured) {
      await supabase.from('matches').update({ status: prevStatus, in_progress_at: null }).eq('id', matchId);
    }
  };

  // コートから外して待機に戻す。他の端末が先に進めていれば中止する
  const handleReleaseCourt = async (matchId) => {
    const targetMatch = matches.find(m => m.id === matchId);
    if (!targetMatch || !(await ensureMatchUnchanged(targetMatch))) return;
    await drawActionRef.current.assignCourt(matchId, null);
  };

  drawActionRef.current.assignCourt = handleAssignCourt;
  drawActionRef.current.stepBack = handleStepBackStatus;

  // gameScores: [{team1, team2}, ...]（ゲームごとの得点）。試合ルールに従って勝敗が
  // 確定していない場合は保存しない
  const handleSaveScore = async (matchId, gameScores, confirmed = false) => {
    if (!ensureAdminLoggedIn()) return;
    const targetMatch = matches.find(m => m.id === matchId);
    if (!targetMatch) {
      // 入力している間に、他の端末で試合が削除された
      if (scoreModal && scoreModal.match.id === matchId) showMatchGone(scoreModal.match, true);
      return;
    }
    // 入力している間に、他の端末で結果が入力・変更されていれば、上書きしない
    if (scoreModal && scoreModal.match.id === matchId && signatureOf(scoreModal.match) !== signatureOf(targetMatch)) {
      showMatchGone(targetMatch, false, true);
      return;
    }

    // 紙の記録からの入力（コートを使わない入力）は、他の端末でコートへ配置されていないかを、保存の直前に確かめる
    if (scoreModal && scoreModal.match.id === matchId && scoreModal.offCourt) {
      let placed = targetMatch.status !== 'waiting' || targetMatch.courtNumber != null;
      if (!placed && isSupabaseConfigured) {
        const { data, error } = await supabase.from('matches').select('status, court_number').eq('id', matchId).maybeSingle();
        if (error) {
          showResultSaveFailed();
          return;
        }
        if (!data) {
          showMatchGone(targetMatch, true);
          return;
        }
        placed = data.status !== 'waiting' || data.court_number != null;
      }
      if (placed) {
        setScoreModal(null);
        setDialog({ title: "入力できません", message: "この試合は、他の端末でコートに配置されたか、結果が入力されたため、ここからは入力できません。最新の状態を読み込みました。", onClose: () => setDialog(null) });
        fetchMatches();
        return;
      }
    }

    // 終了した予選の修正は、決勝トーナメントの試合が1つでも始まっていれば禁止する（組み合わせと食い違うため）
    const isLeagueCorrection = targetMatch.matchType === 'league' && targetMatch.status === 'completed';
    const startedMatch = isLeagueCorrection ? getStartedTournamentMatch(targetMatch.cls) : null;
    if (startedMatch) {
      showLeagueResultLocked(startedMatch);
      return;
    }

    const matchRule = targetMatch.matchRule || getMatchRule(targetMatch.cls, targetMatch.matchType);
    // 決着がついた時点より後のゲーム（非表示になった第3ゲームの残存データ等）は保存対象から除外し、
    // 空欄のゲームも除外する
    const visibleGameCount = getVisibleGameCount(matchRule, gameScores);
    const cleanedGameScores = gameScores
      .slice(0, visibleGameCount)
      .filter(g => g && g.team1 !== '' && g.team2 !== '' && g.team1 != null && g.team2 != null)
      .map(g => ({ team1: Number(g.team1), team2: Number(g.team2) }));

    const resultCheck = getMatchResult({ ...targetMatch, matchRule, gameScores: cleanedGameScores, forfeitWinnerId: null });
    if (!resultCheck) {
      setDialog({ title: "エラー", message: "まだ勝敗が決まっていません。試合ルールに従って正しくスコアを入力してください。", onClose: () => setDialog(null) });
      return;
    }

    // ルール上ありえない点数（桁の押し間違いなど）は保存しない。入力画面は開いたままにする
    const badGameIndex = cleanedGameScores.findIndex((g, i) => !isPossibleGameScore(g.team1, g.team2, getGameRule(matchRule, i)));
    if (badGameIndex >= 0) {
      const bad = cleanedGameScores[badGameIndex];
      const badRule = getGameRule(matchRule, badGameIndex);
      setDialog({
        title: "点数を確認してください",
        message: `${cleanedGameScores.length > 1 ? `第${badGameIndex + 1}ゲームの` : ''}「${bad.team1} - ${bad.team2}」は、試合ルール（${badRule.points}点・デュース${badRule.deuce ? 'あり' : 'なし'}・MAX${badRule.maxPoints}点）ではありえない点数です。入力し直してください。`,
        onClose: () => setDialog(null)
      });
      return;
    }

    // 決勝トーナメントは、勝敗の変更が後の試合に影響しないことを、保存の前に確認する
    const tournamentChange = getTournamentChangePlan(targetMatch, resultCheck);
    if (tournamentChange.blockedBy) {
      showTournamentChangeBlocked(tournamentChange.blockedBy);
      return;
    }

    // 終了した予選の点数を変える場合は、確認のうえで決勝トーナメントの配置などを初期化する（点数が変わらなければ何もしない）
    const isSameScore = !targetMatch.forfeitWinnerId && JSON.stringify(cleanedGameScores.map(g => [g.team1, g.team2])) ===
      JSON.stringify((targetMatch.gameScores || []).map(g => [Number(g.team1), Number(g.team2)]));
    const leagueImpact = isLeagueCorrection && !isSameScore ? getLeagueChangeImpact(targetMatch) : null;
    const needsInit = !!leagueImpact && leagueImpact.texts.length > 0;
    if (needsInit && confirmed !== true) {
      confirmLeagueChange(targetMatch, leagueImpact, () => drawActionRef.current.saveScore(matchId, gameScores, true));
      return;
    }
    if (!(await ensureMatchExists(targetMatch))) return;
    if (needsInit && !(await clearLeagueDependents(leagueImpact))) {
      showLeagueChangeFailed("決勝トーナメントの配置を初期化できなかったため、予選の結果の修正を中止しました。通信状況を確認して、もう一度お試しください。");
      return;
    }

    // 初めてスコアを確定した時だけスコア入力完了時刻を記録する（後からの「スコア修正」では
    // 上書きしない）。試合受付（in_progress開始）からの所要時間を平均試合時間の算出に使う
    const isFirstCompletion = targetMatch.status !== 'completed';
    const completedAt = isFirstCompletion ? new Date().toISOString() : undefined;

    if (!isFirstCompletion && !(await applyTournamentChange(tournamentChange))) {
      showTournamentChangeFailed();
      return;
    }

    setMatches(prev => prev.map(m => m.id === matchId ? {
      ...m,
      team1Score: null,
      team2Score: null,
      gameScores: cleanedGameScores,
      matchRule,
      forfeitWinnerId: null,
      status: 'completed',
      ...(completedAt ? { completedAt } : {})
    } : m));

    if (isSupabaseConfigured) {
      const { data: savedRows, error } = await supabase.from('matches').update({
        team1_score: null,
        team2_score: null,
        game_scores: cleanedGameScores,
        match_rule: matchRule,
        forfeit_winner_id: null,
        status: 'completed',
        ...(completedAt ? { completed_at: completedAt } : {})
      }).eq('id', matchId).select('id');
      if (!error && savedRows && savedRows.length === 0) {
        showMatchGone(targetMatch, true);
        return;
      }
      if (error && isLeagueCorrection) {
        restoreMatch(targetMatch);
        showLeagueChangeFailed("予選の結果の修正を保存できませんでした。通信状況を確認して、もう一度お試しください。");
        return;
      }
      if (error) {
        restoreMatch(targetMatch);
        showResultSaveFailed();
        return;
      }
    }

    const resultMatch = { ...targetMatch, matchRule, gameScores: cleanedGameScores };
    const result = getMatchResult(resultMatch);

    if (targetMatch.courtNumber !== null && result) {
      const winnerName = getTeamNameWithClub(result.winnerId);
      const loserName = getTeamNameWithClub(result.loserId);

      setLastCourtReferees(prev => ({
        ...prev,
        [targetMatch.courtNumber]: {
          main: winnerName,
          mainId: result.winnerId,
          line: loserName,
          lineId: result.loserId
        }
      }));
    }

    // 決勝トーナメントの試合なら、勝ち組を次ラウンドの枠へ勝ち上がらせる（敗者の枠は空ける。
    // 残したままだと、次ラウンドの対戦カード生成時に敗者同士が組まれてしまうため。表示は対戦カードの記録から復元する）
    if (isFirstCompletion && !(await applyTournamentChange(tournamentChange))) {
      showAdvanceFailed();
      return;
    }

    setScoreModal(null);

    const changeNote = needsInit ? `【${targetMatch.cls}】の${leagueImpact.texts.join('、')}も初期化しました。` : getTournamentChangeNote(tournamentChange);
    // スコア入力表から行の組を左にして入力した場合は、入力した向き（行の組の点数が先）で表示する
    const isRowSwapped = !!scoreModal && scoreModal.match.id === matchId && scoreModal.rowTeamId != null && String(scoreModal.rowTeamId) === String(targetMatch.team2Id);
    const displayMatch = isRowSwapped ? { ...resultMatch, gameScores: cleanedGameScores.map(g => ({ team1: g.team2, team2: g.team1 })) } : resultMatch;
    setDialog({
      title: "スコア保存完了",
      message: (
        <div className="text-left space-y-3">
           <div className="bg-emerald-50 text-emerald-800 p-3 rounded-lg font-bold text-sm flex items-center gap-2">
              <IconCheckCircle /> 試合結果を保存しました（{getScoreDisplayText(displayMatch)}）
           </div>
           {changeNote && <p className="text-sm text-gray-700">{changeNote}</p>}
        </div>
      ),
      onClose: () => setDialog(null)
    });
  };

  // 棄権による不戦勝処理。スコアではなくforfeitWinnerIdで結果を記録し、
  // 勝敗数には反映するが得失点差には影響させない（スコア解除でいつでも元に戻せる）
  // openedMatch：確認を表示した時点の試合。確認している間に、他の端末で結果が変わっていれば中止する
  const handleForfeitMatch = async (matchId, loserId, confirmed = false, openedMatch = null) => {
    if (!ensureAdminLoggedIn()) return;
    const targetMatch = matches.find(m => m.id === matchId);
    if (!targetMatch) {
      if (openedMatch) showMatchGone(openedMatch, true);
      return;
    }
    if (openedMatch && signatureOf(openedMatch) !== signatureOf(targetMatch)) {
      showMatchGone(targetMatch, false, true);
      return;
    }
    const winnerId = String(targetMatch.team1Id) === String(loserId) ? targetMatch.team2Id : targetMatch.team1Id;

    // 終了した予選の結果を棄権に変えるのも、点数の修正と同じ扱いにする
    const isLeagueCorrection = targetMatch.matchType === 'league' && targetMatch.status === 'completed';
    const startedMatch = isLeagueCorrection ? getStartedTournamentMatch(targetMatch.cls) : null;
    if (startedMatch) {
      showLeagueResultLocked(startedMatch);
      return;
    }
    const leagueImpact = isLeagueCorrection && String(targetMatch.forfeitWinnerId) !== String(winnerId) ? getLeagueChangeImpact(targetMatch) : null;
    const needsInit = !!leagueImpact && leagueImpact.texts.length > 0;
    if (needsInit && confirmed !== true) {
      confirmLeagueChange(targetMatch, leagueImpact, () => drawActionRef.current.forfeit(matchId, loserId, true, openedMatch));
      return;
    }
    if (!(await ensureMatchExists(targetMatch))) return;
    if (needsInit && !(await clearLeagueDependents(leagueImpact))) {
      showLeagueChangeFailed("決勝トーナメントの配置を初期化できなかったため、予選の結果の修正を中止しました。通信状況を確認して、もう一度お試しください。");
      return;
    }

    const tournamentChange = getTournamentChangePlan(targetMatch, { winnerId, loserId });
    if (tournamentChange.blockedBy) {
      showTournamentChangeBlocked(tournamentChange.blockedBy);
      return;
    }

    const isFirstCompletion = targetMatch.status !== 'completed';
    // 棄権でも、コートが空いた時刻が分かるよう、終了時刻を記録する（試合の所要時間の計算には、棄権は含めない）
    const completedAt = isFirstCompletion ? new Date().toISOString() : undefined;
    if (!isFirstCompletion && !(await applyTournamentChange(tournamentChange))) {
      showTournamentChangeFailed();
      return;
    }

    setMatches(prev => prev.map(m => m.id === matchId ? {
      ...m,
      team1Score: null,
      team2Score: null,
      gameScores: [],
      forfeitWinnerId: winnerId,
      status: 'completed',
      ...(completedAt ? { completedAt } : {})
    } : m));

    if (isSupabaseConfigured) {
      const { data: savedRows, error } = await supabase.from('matches').update({
        team1_score: null,
        team2_score: null,
        game_scores: [],
        forfeit_winner_id: winnerId,
        status: 'completed',
        ...(completedAt ? { completed_at: completedAt } : {})
      }).eq('id', matchId).select('id');
      if (!error && savedRows && savedRows.length === 0) {
        showMatchGone(targetMatch, true);
        return;
      }
      if (error && isLeagueCorrection) {
        restoreMatch(targetMatch);
        showLeagueChangeFailed("予選の結果の修正を保存できませんでした。通信状況を確認して、もう一度お試しください。");
        return;
      }
      if (error) {
        restoreMatch(targetMatch);
        showResultSaveFailed();
        return;
      }
    }

    if (targetMatch.courtNumber !== null) {
      setLastCourtReferees(prev => ({
        ...prev,
        [targetMatch.courtNumber]: {
          main: getTeamNameWithClub(winnerId),
          mainId: winnerId,
          line: getTeamNameWithClub(loserId),
          lineId: loserId
        }
      }));
    }

    // 決勝トーナメントの試合なら、不戦勝側を次ラウンドの枠へ勝ち上がらせる（棄権側の枠は空ける）
    if (isFirstCompletion && !(await applyTournamentChange(tournamentChange))) {
      showAdvanceFailed();
      return;
    }

    setScoreModal(null);

    const changeNote = needsInit ? `【${targetMatch.cls}】の${leagueImpact.texts.join('、')}も初期化しました。` : getTournamentChangeNote(tournamentChange);
    setDialog({
      title: "棄権処理完了",
      message: (
        <div className="text-left space-y-3">
           <div className="bg-amber-50 text-amber-800 p-3 rounded-lg font-bold text-sm flex items-center gap-2">
              <IconCheckCircle /> {getTeamNameWithClub(loserId)} の棄権により、{getTeamNameWithClub(winnerId)} の不戦勝として記録しました。
           </div>
           {changeNote && <p className="text-sm text-gray-700">{changeNote}</p>}
        </div>
      ),
      onClose: () => setDialog(null)
    });
  };

  drawActionRef.current.saveScore = handleSaveScore;
  drawActionRef.current.forfeit = handleForfeitMatch;

  // 棄権処理は取り返しがつきにくいため、確定前に必ず確認ダイアログを挟む
  const confirmForfeitMatch = (match, loserId) => {
    const winnerId = String(match.team1Id) === String(loserId) ? match.team2Id : match.team1Id;
    setDialog({
      title: "棄権による不戦勝処理",
      message: `${getTeamNameWithClub(loserId)} を棄権とし、${getTeamNameWithClub(winnerId)} の不戦勝として記録します。よろしいですか？（後からでも「スコア解除」で取り消せます）`,
      confirmText: "不戦勝で確定する",
      confirmBg: "bg-orange-500 hover:bg-orange-600",
      onConfirm: () => drawActionRef.current.forfeit(match.id, loserId, false, match),
      onClose: () => setDialog(null)
    });
  };

  const getGroupStandings = (cls, groupName) => {
    const groupEntries = entries.filter(e => e.cls === cls && e.group === groupName);
    const groupMatches = matches.filter(m => m.cls === cls && m.group === groupName && m.status === 'completed');

    const stats = groupEntries.map(ent => {
      let wins = 0;
      let losses = 0;
      let pointsFor = 0;
      let pointsAgainst = 0;
      groupMatches.forEach(m => {
        if (m.team1Id !== ent.id && m.team2Id !== ent.id) return;
        // 棄権による不戦勝・不戦敗は勝敗数のみに反映し、得失点差には影響させない
        if (m.forfeitWinnerId) {
          if (String(m.forfeitWinnerId) === String(ent.id)) wins++; else losses++;
          return;
        }
        const result = getMatchResult(m);
        if (!result) return;
        const totals = getTotalPoints(m);
        const isTeam1 = m.team1Id === ent.id;
        pointsFor += isTeam1 ? totals.team1 : totals.team2;
        pointsAgainst += isTeam1 ? totals.team2 : totals.team1;
        if (String(result.winnerId) === String(ent.id)) wins++; else losses++;
      });
      return { ...ent, wins, losses, pointsFor, pointsAgainst, pointDiff: pointsFor - pointsAgainst };
    });

    // 勝ち数→得失点差→総得点→（全条件が同じ場合のみ）ジャンケン・抽選の結果順位→ID の順で
    // 決定的に順位付けする。勝ち数だけで比較すると同成績の組が並んだ場合の順序が取得タイミング
    // 依存になり、読み込むたびに決勝進出組が入れ替わってしまうことがあったため
    return stats.sort((a, b) =>
      b.wins - a.wins ||
      b.pointDiff - a.pointDiff ||
      b.pointsFor - a.pointsFor ||
      ((a.tieRank ?? Infinity) - (b.tieRank ?? Infinity)) ||
      String(a.id).localeCompare(String(b.id))
    );
  };

  // 勝敗・得失点差・総得点のすべてが同じ組（＝ジャンケンや抽選で決着をつけるべき組）を
  // グループごとにまとめて返す。tieRank（ジャンケン・抽選の結果順位）が全員分揃っていて
  // 重複がなければ「解決済み」とみなし、そうでなければ「未解決」として返す
  const getTieClusters = (cls, groupName) => {
    const standings = getGroupStandings(cls, groupName);
    const clusters = {};
    standings.forEach(s => {
      const key = `${s.wins}_${s.pointDiff}_${s.pointsFor}`;
      (clusters[key] = clusters[key] || []).push(s);
    });
    return Object.values(clusters).filter(c => c.length > 1).map(members => {
      const ranks = members.map(m => m.tieRank).filter(r => r != null);
      const resolved = ranks.length === members.length && new Set(ranks).size === members.length;
      return { members, resolved };
    });
  };

  const handleSetTieRank = async (entryId, rankValue) => {
    const tieRank = rankValue === '' ? null : parseInt(rankValue, 10);
    setEntries(prev => prev.map(e => e.id === entryId ? { ...e, tieRank } : e));
    if (isSupabaseConfigured) {
      await supabase.from('entries').update({ tie_rank: tieRank }).eq('id', entryId);
    }
  };

  // 同着グループの並び替え（ドラッグ／▲▼）を確定するまでの作業中の順序を保持する
  const [tieOrderDraft, setTieOrderDraft] = useState({});

  // 予選が終了したクラスで、決勝へ進む順位に、抽選などの結果が未入力の同着があるグループ
  const getUnresolvedQualifyingTieGroups = (cls) => {
    if (!isLeagueComplete(cls)) return [];
    const numPerGroup = getNumPerGroup(cls);
    return ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].filter(g => {
      if (!entries.some(e => e.cls === cls && e.group === g)) return false;
      const qualifiedIds = new Set(getGroupStandings(cls, g).slice(0, numPerGroup).map(e => e.id));
      return getTieClusters(cls, g).some(c => !c.resolved && c.members.some(m => qualifiedIds.has(m.id)));
    });
  };
  const getTieWarningText = (groups) => `グループ${groups.join('・')}に、順位が決まっていない同着の組があります。このまま進めると、番号の順で順位が決まります。先に、赤い表示の欄で抽選などの順位を入力して確定してください。`;

  const getTieClusterKey = (cls, group, cluster) => `${cls}-${group}-${cluster.members.map(m => m.id).sort().join('_')}`;

  const getTieOrder = (key, cluster) => {
    if (tieOrderDraft[key]) return tieOrderDraft[key];
    return cluster.members
      .slice()
      .sort((a, b) => (a.tieRank ?? 999) - (b.tieRank ?? 999) || String(a.id).localeCompare(String(b.id)))
      .map(m => m.id);
  };

  const moveTieOrder = (key, order, fromIndex, toIndex) => {
    if (toIndex < 0 || toIndex >= order.length) return;
    const next = order.slice();
    const [item] = next.splice(fromIndex, 1);
    next.splice(toIndex, 0, item);
    setTieOrderDraft(prev => ({ ...prev, [key]: next }));
  };

  const dropTieOrder = (key, order, draggedId, targetId) => {
    if (!draggedId || draggedId === targetId) return;
    // 下へ動かすときは落とした組の下へ、上へ動かすときは落とした組の上へ入れる
    // （常に上へ入れると、下へ動かしたときに1つ手前で止まり、2組の同着では入れ替わらない）
    const movingDown = order.indexOf(draggedId) < order.indexOf(targetId);
    const next = order.filter(id => id !== draggedId);
    const targetIndex = next.indexOf(targetId);
    next.splice(movingDown ? targetIndex + 1 : targetIndex, 0, draggedId);
    setTieOrderDraft(prev => ({ ...prev, [key]: next }));
  };

  const confirmTieOrder = async (key, order) => {
    await Promise.all(order.map((id, idx) => handleSetTieRank(id, String(idx + 1))));
    setTieOrderDraft(prev => { const next = { ...prev }; delete next[key]; return next; });
  };

  // 確定した同着の順位を取り消して、赤い順位表で決め直せるようにする。
  // 決勝の対戦カードができた後は、順位を変えると組み合わせと合わなくなるため、やり直せない
  const resetTieOrder = (cls, group, cluster) => {
    if (matches.some(m => m.cls === cls && m.matchType === 'tournament')) {
      setDialog({
        title: "やり直せません",
        message: `【${cls}】は決勝トーナメントの対戦カードが作られているため、抽選などで決めた順位をやり直せません。`,
        onClose: () => setDialog(null)
      });
      return;
    }
    const order = cluster.members.slice().sort((a, b) => (a.tieRank ?? 999) - (b.tieRank ?? 999)).map(m => m.id);
    const names = order.map(id => getTeamNameWithClub(id)).join('、');
    const hasPlaced = entries.some(e => e.cls === cls && e.tournamentPosition != null);
    setDialog({
      title: "順位をやり直す",
      message: (
        <div className="text-left space-y-2 text-sm">
          <p>グループ{group}の、抽選などで決めた順位（{names}）を取り消して、決め直せるようにします。</p>
          <p>取り消すと、赤い順位表が出ます。今の順序から並べ替えて、もう一度「この順序で確定」を押してください。</p>
          {hasPlaced && <p className="text-amber-800 bg-amber-50 border border-amber-200 rounded-lg p-2">⚠️ 決勝の枠に置いた組は、自動では入れ替わりません。決め直した後、枠の配置を確かめてください。</p>}
        </div>
      ),
      confirmText: "やり直す",
      confirmBg: "bg-orange-500 hover:bg-orange-600",
      onConfirm: async () => {
        setDialog(null);
        // 赤い順位表は、確定していた順序から並べ替えを始められるようにする
        setTieOrderDraft(prev => ({ ...prev, [getTieClusterKey(cls, group, cluster)]: order }));
        await Promise.all(order.map(id => handleSetTieRank(id, '')));
      },
      onClose: () => setDialog(null)
    });
  };

  // 予選リーグの対戦カードが1件以上生成済み、かつ全試合が完了しているか
  const isLeagueComplete = (cls) => {
    const leagueMatches = matches.filter(m => m.cls === cls && m.matchType === 'league');
    return leagueMatches.length > 0 && leagueMatches.every(m => m.status === 'completed');
  };

  // そのクラスの進出条件（各グループから進出する組数）。部ごとの指定があればそれ、無ければ標準の条件
  const getAdvancementCondition = (cls) => advancementOf(config, cls);
  const getNumPerGroup = (cls) => (ADVANCEMENT_OPTIONS.find(o => o.value === getAdvancementCondition(cls)) || { perGroup: 2 }).perGroup;

  // 予選が全試合終了しているクラスについて、グループ順位が進出条件（上位1〜3位）に入っている組だけを返す。
  // 予選が終わっていない、または進出条件外の組は「決勝進出組」として扱わない
  const getTournamentQualifiedEntries = (cls) => {
    if (!isLeagueComplete(cls)) return [];
    const clsEntries = entries.filter(e => e.cls === cls);
    const activeGroups = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].filter(g => clsEntries.some(e => e.group === g));
    const numPerGroup = getNumPerGroup(cls);
    const qualified = [];
    activeGroups.forEach(g => {
      // 予選順位・勝敗を画面表示でも使えるよう、進出組にはグループ内順位(groupRank)を付与しておく
      getGroupStandings(cls, g).slice(0, numPerGroup).forEach((s, idx) => {
        qualified.push({ ...s, groupRank: idx + 1 });
      });
    });
    return qualified;
  };

  // 決勝トーナメントの実際の進出組数（グループ数×進出条件）に応じたブラケットサイズ。
  // グループ数だけで判定すると、進出条件を「各グループ1位のみ」にした場合などに
  // 空き枠だらけのブラケットになってしまうため、実際の進出組数から2の累乗枠数を求める
  const getTournamentSlotCount = (cls) => {
    const clsEntries = entries.filter(e => e.cls === cls);
    if (clsEntries.length === 0) return 0;
    const activeGroups = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].filter(g => clsEntries.some(e => e.group === g));
    const numPerGroup = getNumPerGroup(cls);
    const qualifierCount = activeGroups.length * numPerGroup;
    if (qualifierCount <= 2) return 2;
    if (qualifierCount <= 4) return 4;
    if (qualifierCount <= 8) return 8;
    return TOURNAMENT_MAX_SLOTS;
  };

  // そのクラスの進出組数（グループ数×進出条件）が、扱える枠数の上限を超えていないか
  const getQualifierCount = (cls) => {
    const clsEntries = entries.filter(e => e.cls === cls);
    const groupCount = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].filter(g => clsEntries.some(e => e.group === g)).length;
    return groupCount * getNumPerGroup(cls);
  };

  // 決勝（最終ラウンド）の枠番号を求める（renderTournamentTreeの採番方式と対応させる）
  const getFinalRoundSlots = (cls) => {
    const slotCount = getTournamentSlotCount(cls);
    if (slotCount < 2) return null;
    let levelSize = slotCount;
    let level = 0;
    while (levelSize > 2) {
      levelSize = levelSize / 2;
      level++;
    }
    return [level * 100 + 1, level * 100 + 2];
  };

  // 決勝の対戦カードが完了し、優勝が決まっているか
  const isTournamentComplete = (cls) => {
    const finalSlots = getFinalRoundSlots(cls);
    if (!finalSlots) return false;
    const finalMatch = matches.find(m => m.id === `T-${cls}-${finalSlots[0]}-${finalSlots[1]}`);
    return !!(finalMatch && finalMatch.status === 'completed');
  };

  // 決勝トーナメントの試合のうち、既に始まっている（コートに配置、または結果が入力されている）もの。無ければundefined。
  // 始まった後に予選の結果を変えると、決勝トーナメントの組み合わせと食い違うため、予選の修正・取り消しを禁止する基準として使う
  const getStartedTournamentMatch = (cls) => matches.find(m =>
    m.cls === cls && m.matchType === 'tournament' && (m.status !== 'waiting' || m.courtNumber !== null || isMatchScored(m)));

  // 決勝トーナメントが初期ラウンドより先へ進行しているか（＝いずれかの対戦カードが
  // 消化済み、またはコートに割り当て済みで進行中か）。
  // 進行後に「予選順位からトーナメント位置を自動初期反映」を実行すると、
  // 既に勝ち上がった組の枠まで予選順位で上書き・消去してしまい状態が壊れるため、
  // この状態では自動反映ボタンを実行させない
  const hasTournamentProgressed = (cls) => {
    return matches.some(m => m.cls === cls && m.matchType === 'tournament' && (m.status === 'completed' || m.courtNumber !== null));
  };

  // 決勝進出組のうち、まだトーナメントに配置されていない組（左の「未配置 / 決勝進出組」に並べる組）。
  // 決勝トーナメントで既に試合を終えて負けた組は、枠の位置が空になるが、配置待ちではないため含めない
  const getUnplacedQualifiedEntries = (cls) => getTournamentQualifiedEntries(cls).filter(e =>
    !e.tournamentPosition &&
    !matches.some(m => m.cls === cls && m.matchType === 'tournament' && m.status === 'completed' &&
      (String(m.team1Id) === String(e.id) || String(m.team2Id) === String(e.id)))
  );

  // 準決勝が1試合しかない（もう一方は不戦勝で、負けた組がいない）場合は、準決勝で敗れた1組が、
  // 3位決定戦をしなくても3位に確定する。その組のIDを返す（該当しない場合はnull）
  const getUncontestedThirdPlaceId = (cls) => {
    const slotCount = getTournamentSlotCount(cls);
    const totalLevels = Math.log2(slotCount);
    if (!(totalLevels >= 2)) return null;
    const semifinalLabel = tournamentRoundLabel(totalLevels - 2, slotCount);
    const semifinalMatches = matches.filter(m => m.cls === cls && m.matchType === 'tournament' && m.group === semifinalLabel);
    if (semifinalMatches.length !== 1 || semifinalMatches[0].status !== 'completed') return null;
    const semifinalResult = getMatchResult(semifinalMatches[0]);
    return semifinalResult && semifinalResult.loserId != null ? semifinalResult.loserId : null;
  };

  // 決勝が終了しているクラスの優勝・準優勝ペアを求める（新聞掲載用PDFで使用）。未終了ならnull

  const getClassFinalResult = (cls) => {
    const finalSlots = getFinalRoundSlots(cls);
    if (!finalSlots) return null;
    const finalMatch = matches.find(m => m.id === `T-${cls}-${finalSlots[0]}-${finalSlots[1]}`);
    if (!finalMatch || finalMatch.status !== 'completed') return null;
    const result = getMatchResult(finalMatch);
    if (!result) return null;
    const champion = entries.find(e => e.id === result.winnerId) || null;
    const runnerUp = entries.find(e => e.id === result.loserId) || null;
    if (!champion || !runnerUp) return null;

    // 3位決定戦（任意機能）が生成・完了していれば3位も合わせて返す
    let thirdPlace = null;
    const thirdPlaceMatch = matches.find(m => m.id === `T3-${cls}`);
    if (thirdPlaceMatch && thirdPlaceMatch.status === 'completed') {
      const tpResult = getMatchResult(thirdPlaceMatch);
      if (tpResult) thirdPlace = entries.find(e => e.id === tpResult.winnerId) || null;
    }
    // 3位決定戦が無くても、準決勝の片方が不戦勝で、負けた組が1組だけなら、その組が3位
    if (!thirdPlace && !thirdPlaceMatch) {
      const uncontestedId = getUncontestedThirdPlaceId(cls);
      if (uncontestedId != null) thirdPlace = entries.find(e => String(e.id) === String(uncontestedId)) || null;
    }

    // 表彰状を渡す3位の組。3位決定戦を行った場合はその勝者1組。
    // 3位決定戦を行わなかった場合は、準決勝で敗れた組（2組なら同率3位）
    let thirdPlaces = thirdPlace ? [thirdPlace] : [];
    if (!thirdPlaceMatch) {
      const slotCount = getTournamentSlotCount(cls);
      const totalLevels = Math.log2(slotCount);
      if (totalLevels >= 2) {
        const semifinalLabel = tournamentRoundLabel(totalLevels - 2, slotCount);
        thirdPlaces = matches
          .filter(m => m.cls === cls && m.matchType === 'tournament' && m.group === semifinalLabel && m.status === 'completed')
          .sort((a, b) => (a.matchOrder ?? 0) - (b.matchOrder ?? 0))
          .map(m => getMatchResult(m))
          .map(r => (r && r.loserId != null ? entries.find(e => String(e.id) === String(r.loserId)) : null))
          .filter(Boolean);
      }
    }

    return { champion, runnerUp, thirdPlace, thirdPlaces };
  };

  const filteredReceptionEntries = entries.filter(ent => {
    if (receptionClassFilter !== 'all' && ent.cls !== receptionClassFilter) return false;
    // 受付直後に行が消えて取り消せなくならないよう、並び順と同じく画面を開いた時点の受付状態で判定する
    if (receptionUncheckedOnly && (receptionSortSnapshot[ent.id] ?? ent.checkedIn)) return false;
    if (receptionSearchQuery) {
      const q = receptionSearchQuery.trim().toLowerCase();
      const haystack = [ent.id, ent.cls, ent.club, ent.p1Name, ent.p2Name].filter(Boolean).join(' ').toLowerCase();
      if (!haystack.includes(q)) return false;
    }
    return true;
  }).sort((a, b) => {
    // 画面を開いた時点の受付状態（未を上位）で並べる。その後チェックを入れても、
    // この画面を離れて再度開くまでは順序を変えない
    const aChecked = receptionSortSnapshot[a.id] ?? a.checkedIn;
    const bChecked = receptionSortSnapshot[b.id] ?? b.checkedIn;
    if (aChecked !== bChecked) return aChecked ? 1 : -1;
    return String(a.id).localeCompare(String(b.id));
  });

  // シミュレーション用：クラスの決勝トーナメントの試合数（全体・完了・残り）と、コマ数の計算に使う値を求める。
  // 勝ち抜き戦の実際の試合数は「出場組数 − 1」（不戦勝の枠は試合にならない）。3位決定戦は、対戦カードを生成したら数える
  const getTournamentProgress = (cls) => {
    const classMatches = matches.filter(m => m.cls === cls && m.matchType === 'tournament');
    const thirdPlaceId = `T3-${cls}`;
    const bracketMatches = classMatches.filter(m => m.id !== thirdPlaceId);
    const slotCount = getTournamentSlotCount(cls);

    // 出場組数：対戦カードの作成後は、実際に配置された組（枠にいる組と、対戦カードに載っている組）。
    // 作成前は、各グループから進出する見込みの組数（グループの組数が進出順位より少なければ、その組数まで）
    let teamCount;
    if (bracketMatches.length > 0) {
      const teamIds = new Set();
      entries.forEach(e => { if (e.cls === cls && e.tournamentPosition) teamIds.add(String(e.id)); });
      bracketMatches.forEach(m => [m.team1Id, m.team2Id].forEach(id => { if (id != null) teamIds.add(String(id)); }));
      teamCount = teamIds.size;
    } else {
      const numPerGroup = getNumPerGroup(cls);
      teamCount = Math.min(TOURNAMENT_MAX_SLOTS, ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].reduce(
        (sum, g) => sum + Math.min(numPerGroup, entries.filter(e => e.cls === cls && e.group === g).length), 0));
      // グループ分けの前は進出組数が分からないため、枠数を出場組数とみなす
      if (teamCount === 0) teamCount = slotCount;
    }

    const bracketTotal = Math.max(teamCount - 1, bracketMatches.length, 0);
    const total = bracketTotal + (classMatches.length - bracketMatches.length);
    const completed = classMatches.filter(m => m.status === 'completed').length;
    const remaining = Math.max(total - completed, 0);

    const thirdPlace = classMatches.find(m => m.id === thirdPlaceId);
    const bracket = {
      teamCount,
      completed: bracketMatches.filter(m => m.status === 'completed').length,
      thirdPlacePending: !!thirdPlace && thirdPlace.status !== 'completed'
    };

    return { total, completed, remaining, bracket };
  };

  // シミュレーションで使う1ゲームの時間（分）
  const simGameMinutes = simCalculatedGame ? simCalculatedGame.minutes : (config.avgGameDuration || 15);
  // 「計算値」ボタン：これまでの試合の実績から計算した1ゲームの時間に置き換える。もう一度押すと設定値に戻す。
  // シミュレーションの表示だけで使い、マスタ設定は変えない
  const handleToggleSimGameMinutes = () => {
    if (simCalculatedGame) {
      setSimCalculatedGame(null);
      return;
    }
    const stats = getGameDurationStats(matches);
    if (stats.average === null) {
      setDialog({ title: "対象なし", message: "所要時間を算出できる試合結果がまだありません（試合受付とスコア入力の両方が記録された試合が必要です）。", onClose: () => setDialog(null) });
      return;
    }
    setSimCalculatedGame({ minutes: Math.max(1, Math.round(stats.average)), matchCount: stats.matchCount, gameCount: stats.gameCount });
  };

  // 予選リーグと決勝トーナメントの残り試合数から、コート数・1試合平均時間をもとに終了予定時刻を試算する
  const simResult = (() => {
    const classes = config.classes || [];
    const classStats = classes.map(cls => {
      const count = entries.filter(e => e.cls === cls).length;
      const leagueMatches = matches.filter(m => m.cls === cls && m.matchType === 'league');
      const leagueTotal = leagueMatches.length;
      const leagueRemaining = leagueMatches.filter(m => m.status !== 'completed').length;

      // 決勝トーナメントは、終わった試合を差し引き、不戦勝の枠は数えない
      const tournament = getTournamentProgress(cls);
      const tournamentTotal = tournament.total;
      const tournamentRemaining = tournament.remaining;
      const completedMatches = (leagueTotal - leagueRemaining) + tournament.completed;

      // 1試合の時間は「1ゲームの時間 × 試合ルールのゲーム数」。対戦カードがあれば、カードに保存されたルールを使う
      const gameMinutes = simGameMinutes;
      // 予選を別会場で行う部は、予選の試合も、予選の審判も、この会場のコートの計算に入れない（決勝トーナメントは入れる）
      const leagueOffsite = simOffsiteLeagueClasses.includes(cls);
      const leagueTasks = leagueOffsite ? [] : leagueMatches.filter(m => m.status !== 'completed').map(m => ({
        cls,
        duration: gameMinutes * getExpectedGameCount(m.matchRule || getMatchRule(cls, 'league')),
        teams: [m.team1Id, m.team2Id].filter(id => id != null).map(String)
      }));
      // 予選の審判を務められる組（棄権した組は除く）
      const withdrawnIds = getWithdrawnIds();
      const refereePool = leagueOffsite ? [] : entries.filter(e => e.cls === cls && !withdrawnIds.has(String(e.id))).map(e => ({ id: String(e.id), cls }));
      const pendingTournamentMatch = matches.find(m => m.cls === cls && m.matchType === 'tournament' && m.status !== 'completed');
      const tournamentRule = (pendingTournamentMatch && pendingTournamentMatch.matchRule) || getMatchRule(cls, 'tournament');
      const tournamentBracket = { ...tournament.bracket, duration: gameMinutes * getExpectedGameCount(tournamentRule) };

      return {
        cls, count, leagueTotal, leagueRemaining, tournamentTotal, tournamentRemaining, leagueOffsite,
        leagueTasks, tournamentBracket, refereePool,
        completedMatches,
        remainingMatches: leagueRemaining + tournamentRemaining,
        totalMatches: leagueTotal + tournamentTotal
      };
    });

    const sum = (key) => classStats.reduce((acc, s) => acc + s[key], 0);
    const totalRemainingMatches = sum('remainingMatches');
    const courts = Math.max(config.courts || 1, 1);

    // 指定したクラスを、指定した面数のコートで進める場合の所要時間（予選→決勝トーナメントの順）。
    // ・予選は、どの組み合わせからでも消化できる。ただし同じ組は2面で同時に試合できない
    // ・決勝トーナメントは勝ち上がり式のため、コートが空いていても、前の試合の勝者が決まるまで次の試合を始められない
    // 予選が残っている間は決勝トーナメントの組み合わせが確定しないため、予選→決勝トーナメントの順に直列で進むものとして
    // 見積もる（安全側＝長めの試算になる）
    // ・審判をしている組は、その試合の間は試合に出られない（「リーグ戦の審判固定」では、予選の審判を直前の試合の2組にする）
    const estimateMinutes = (list, courtCount) => {
      const league = Math.ceil(runCourtSchedule(list.flatMap(s => s.leagueTasks), courtCount, {
        referees: list.flatMap(s => s.refereePool),
        refereeChain: simLeagueRefereeFixed
      }) - 1e-9);
      const tournamentTasks = buildTournamentTasks(list.map(s => s.tournamentBracket), { partnerReferees: true });
      const tournament = Math.ceil(runCourtSchedule(tournamentTasks, courtCount) - 1e-9);
      // 勝ち上がり待ちで時間が延びているか（全部のコートが埋まり続ける場合より、1試合分以上長い）
      const work = tournamentTasks.reduce((acc, t) => acc + t.duration, 0);
      const longest = Math.max(0, ...tournamentTasks.map(t => t.duration));
      const tournamentWaiting = tournament >= work / courtCount + longest;
      return { league, tournament, tournamentWaiting: tournament > 0 && tournamentWaiting, total: league + tournament };
    };

    // コート共用：全クラスが、全部のコートを自由に使う
    const shared = estimateMinutes(classStats, courts);
    const totalMinutes = shared.total;

    const baseTime = (simTimeMode === 'auto' ? simAutoTime : simCurrentTime) || '08:50';
    const [baseH, baseM] = baseTime.split(':').map(n => parseInt(n, 10) || 0);

    // 昼休みが設定されている場合、終了予定時刻の試算にその休憩時間を加味する。
    // ・基準時間が昼休み中であれば、休憩明けから残り試合の消化を開始するとみなす
    // ・基準時間が昼休み前で、休憩なしの単純計算では休憩時間帯にかかる場合は、
    //   休憩時間をまるごと上乗せする（休憩中は試合が進行しないため）
    const estimateEndTime = (requiredMinutes) => {
      let effectiveStartMin = baseH * 60 + baseM;
      let lunchAdjustMinutes = 0;
      let lunchApplied = false; // 昼休みが終了予定時刻の計算に影響した（差し引く必要があった）かどうか
      if (config.lunchBreakStart && config.lunchBreakEnd) {
        const [lsH, lsM] = config.lunchBreakStart.split(':').map(n => parseInt(n, 10) || 0);
        const [leH, leM] = config.lunchBreakEnd.split(':').map(n => parseInt(n, 10) || 0);
        const lunchStartMin = lsH * 60 + lsM;
        const lunchEndMin = leH * 60 + leM;
        if (lunchEndMin > lunchStartMin) {
          if (effectiveStartMin >= lunchStartMin && effectiveStartMin < lunchEndMin) {
            effectiveStartMin = lunchEndMin;
            lunchApplied = true;
          } else if (effectiveStartMin < lunchStartMin && effectiveStartMin + requiredMinutes >= lunchStartMin) {
            lunchAdjustMinutes = lunchEndMin - lunchStartMin;
            lunchApplied = true;
          }
        }
      }
      const endTotalMin = effectiveStartMin + requiredMinutes + lunchAdjustMinutes;
      const endTimeStr = `${(Math.floor(endTotalMin / 60) % 24).toString().padStart(2, '0')}:${(endTotalMin % 60).toString().padStart(2, '0')}`;
      return { endTimeStr, lunchApplied };
    };
    const { endTimeStr, lunchApplied } = estimateEndTime(totalMinutes);

    // コート固定の場合：各クラスは、マスタ設定の「クラス別メインコート」だけを使い、予選→決勝トーナメントの順に、
    // 他のクラスと並行して進める。メインコートの無いクラスは、どのクラスのメインコートでもないコートを一緒に使う。
    // 全体の終了は、最も時間のかかるクラスで決まる
    const fixed = (() => {
      const courtsOf = (cls) => ((config.mainCourts || {})[cls] || []).filter(n => n >= 1 && n <= courts);
      const ownedCourts = new Set(classStats.flatMap(s => courtsOf(s.cls)));
      const freeCourts = Array.from({ length: courts }, (_, i) => i + 1).filter(n => !ownedCourts.has(n));
      const pooledClasses = classStats.filter(s => courtsOf(s.cls).length === 0 && s.remainingMatches > 0);
      const label = (list) => list.map(n => `第${n}`).join('・');
      const rows = classStats.map(s => {
        const own = courtsOf(s.cls);
        let courtsLabel = own.length > 0 ? label(own) : '-';
        let minutes = 0;
        if (s.remainingMatches > 0) {
          if (own.length > 0) {
            minutes = estimateMinutes([s], own.length).total;
          } else if (freeCourts.length > 0) {
            minutes = estimateMinutes(pooledClasses, freeCourts.length).total;
            courtsLabel = `${label(freeCourts)}（共用）`;
          } else {
            minutes = null;
            courtsLabel = '未割当';
          }
        }
        return { cls: s.cls, courtsLabel, minutes, endTimeStr: minutes ? estimateEndTime(minutes).endTimeStr : null };
      });
      const unassigned = rows.filter(r => r.minutes === null).map(r => r.cls);
      const minutes = unassigned.length > 0 ? null : Math.max(0, ...rows.map(r => r.minutes));
      return {
        rows,
        unassigned,
        minutes,
        slowestClasses: minutes ? rows.filter(r => r.minutes === minutes).map(r => r.cls) : [],
        ...(minutes === null ? { endTimeStr: null, lunchApplied: false } : estimateEndTime(minutes))
      };
    })();

    return {
      classStats,
      totalEntries: sum('count'),
      totalLeagueMatches: sum('leagueTotal'),
      totalLeagueRemaining: sum('leagueRemaining'),
      totalTournamentMatches: sum('tournamentTotal'),
      totalTournamentRemaining: sum('tournamentRemaining'),
      totalCompletedMatches: sum('completedMatches'),
      totalRemainingMatches,
      totalMatches: sum('totalMatches'),
      hours: Math.floor(totalMinutes / 60),
      minutes: totalMinutes % 60,
      baseTime,
      endTimeStr,
      lunchApplied,
      fixed,
      leagueMinutes: shared.league,
      tournamentMinutes: shared.tournament,
      tournamentWaiting: shared.tournamentWaiting // 勝ち上がり待ちで時間が延びているか
    };
  })();

  // 決勝トーナメント表を描画（editable=trueの場合はドラッグ＆ドロップで組を配置・進出させられる）
  const renderTournamentTree = (cls, editable) => {
    const slotCount = getTournamentSlotCount(cls);

    // 勝者が次の枠へ進出済みで、この枠に今は誰もいなくなっている場合でも、
    // ペアの対戦カードの記録から元の参加者を復元し、結果を表示できるようにする
    const getEntryAtSlot = (slot) => {
      const bySlot = entries.find(e => e.cls === cls && e.tournamentPosition === slot);
      if (bySlot) return bySlot;
      const { siblingSlot } = getTournamentSlotInfo(slot);
      const lo = Math.min(slot, siblingSlot);
      const pairMatch = matches.find(m => m.id === `T-${cls}-${lo}-${Math.max(slot, siblingSlot)}`);
      // 対戦カードの記録から参加者を復元するのは、その試合が既に終了している場合のみ。
      // まだ結果が出ていない（waiting等の）対戦カードにまで適用すると、管理者が
      // 一度生成した対戦カードから組を外して未配置に戻したくても、この枠の表示が
      // 消えず操作もできなくなってしまうため
      if (!pairMatch || pairMatch.status !== 'completed') return null;
      const idAtThisSlot = slot === lo ? pairMatch.team1Id : pairMatch.team2Id;
      return entries.find(e => e.id === idAtThisSlot) || null;
    };

    const renderSlot = (slot) => {
      const liveEnt = entries.find(e => e.cls === cls && e.tournamentPosition === slot);
      const ent = getEntryAtSlot(slot);
      const isGhost = !liveEnt && !!ent;
      const isSelected = editable && liveEnt && tapMoveSelection && tapMoveSelection.kind === 'entry' && tapMoveSelection.id === liveEnt.id;
      const isFirstRound = slot < 100; // 手動で置けるのは1回戦の列の枠だけ
      const isDropTarget = editable && isFirstRound && !ent && tapMoveSelection && tapMoveSelection.kind === 'entry';

      // この枠の対戦相手（ペア枠）との試合結果が確定していれば、ゲーム勝敗数（例：2-0）を表示する
      const { siblingSlot } = getTournamentSlotInfo(slot);
      const [lo, hi] = slot < siblingSlot ? [slot, siblingSlot] : [siblingSlot, slot];
      const pairMatch = matches.find(m => m.id === `T-${cls}-${lo}-${hi}`);
      const isDecided = !!(pairMatch && pairMatch.status === 'completed');
      const isLocked = isGhost || isDecided;
      // 操作できる枠：1回戦の列の枠と、2回戦以降で組がいる枠（その組を選んで1回戦の枠へ動かせる）
      const isOperable = editable && !isLocked && (isFirstRound || !!liveEnt);
      let scoreLabel = null;
      let isWinner = false;
      let isLoser = false;
      if (ent && isDecided) {
        const result = getMatchResult(pairMatch);
        if (result) {
          isWinner = String(result.winnerId) === String(ent.id);
          isLoser = !isWinner;
        }
        scoreLabel = getGameWinLossText(pairMatch, ent.id);
      }

      return (
        <div
          key={`slot-${slot}`}
          className={`border rounded-lg px-3 py-2.5 text-sm font-bold w-52 h-12 shrink-0 flex items-center gap-2 ${ent ? 'bg-white border-[#2c5f4e] shadow-xs' : 'bg-gray-50 text-gray-300 border-dashed'} ${isLocked ? 'opacity-70' : ''} ${isSelected ? 'ring-2 ring-indigo-500' : ''} ${isDropTarget ? 'bg-indigo-50 border-indigo-400 text-indigo-400' : ''} ${isOperable ? 'cursor-pointer' : ''}`}
          onDragOver={isOperable && isFirstRound ? handleDragOver : undefined}
          onDrop={isOperable && isFirstRound ? (e) => handleTournamentDrop(e, slot) : undefined}
          onClick={isOperable ? handleTournamentSlotTap(slot, liveEnt) : undefined}
        >
          <span
            className={`truncate flex-1 ${isWinner ? 'text-emerald-700' : ''} ${isLoser ? 'text-gray-400 line-through' : ''}`}
            draggable={editable && !!liveEnt && !isDecided}
            onDragStart={editable && liveEnt && !isDecided ? (e) => handleDragStart(e, liveEnt.id) : undefined}
          >
            {ent ? getTeamNameWithClub(ent.id) : (editable && isFirstRound ? 'タップ/ドロップで配置' : '未定')}
          </span>
          {scoreLabel && (
            <span className={`shrink-0 font-mono text-xs px-1.5 py-0.5 rounded ${isWinner ? 'bg-emerald-100 text-emerald-700' : 'bg-gray-100 text-gray-500'}`}>
               {scoreLabel}
            </span>
          )}
        </div>
      );
    };

    const rounds = [];
    let levelSize = slotCount;
    let level = 0;
    while (levelSize >= 2) {
      rounds.push(Array.from({ length: levelSize }, (_, i) => (level === 0 ? i + 1 : level * 100 + i + 1)));
      levelSize = levelSize / 2;
      level++;
    }

    const roundLabel = (idx) => {
      const remaining = rounds.length - idx;
      if (remaining === 1) return '決勝';
      if (remaining === 2) return '準決勝';
      if (remaining === 3) return '準々決勝';
      return `${idx + 1}回戦`;
    };

    // 決勝（最終ラウンド）の対戦カードが完了していれば、優勝組・準優勝組を求める
    let champion = null;
    let runnerUp = null;
    if (rounds.length > 0) {
      const finalSlots = rounds[rounds.length - 1];
      const [finalLo, finalHi] = [Math.min(...finalSlots), Math.max(...finalSlots)];
      const finalMatch = matches.find(m => m.id === `T-${cls}-${finalLo}-${finalHi}`);
      const finalResult = finalMatch && finalMatch.status === 'completed' ? getMatchResult(finalMatch) : null;
      if (finalResult) {
        champion = entries.find(e => e.id === finalResult.winnerId) || null;
        runnerUp = entries.find(e => e.id === finalResult.loserId) || null;
      }
    }

    // 3位決定戦（任意）：準決勝で敗れた2組の対戦。生成されていれば結果を表示する
    const thirdPlaceMatch = matches.find(m => m.id === `T3-${cls}`);
    const thirdPlaceResult = thirdPlaceMatch && thirdPlaceMatch.status === 'completed' ? getMatchResult(thirdPlaceMatch) : null;
    // 3位決定戦を行わなかった場合の3位（準決勝で敗れた組。2組なら同率3位）。決勝が終わってから表示する
    const noMatchThirdPlaces = !thirdPlaceMatch && champion ? (getClassFinalResult(cls)?.thirdPlaces || []) : [];
    const renderThirdPlaceSlot = (teamId) => {
      const isWinner = thirdPlaceResult && String(thirdPlaceResult.winnerId) === String(teamId);
      const isLoser = thirdPlaceResult && !isWinner;
      const scoreLabel = thirdPlaceResult ? getGameWinLossText(thirdPlaceMatch, teamId) : null;
      return (
        <div className={`border rounded-lg px-3 py-2.5 text-sm font-bold w-52 min-h-[48px] flex items-center gap-2 bg-white border-amber-400 shadow-xs ${thirdPlaceResult ? 'opacity-70' : ''}`}>
          <span className={`truncate flex-1 ${isWinner ? 'text-emerald-700' : ''} ${isLoser ? 'text-gray-400 line-through' : ''}`}>
            {teamId ? getTeamNameWithClub(teamId) : '未定'}
          </span>
          {scoreLabel && (
            <span className={`shrink-0 font-mono text-xs px-1.5 py-0.5 rounded ${isWinner ? 'bg-emerald-100 text-emerald-700' : 'bg-gray-100 text-gray-500'}`}>{scoreLabel}</span>
          )}
        </div>
      );
    };

    // 枠の配置と勝ち上がりの線：枠の高さ48px、1回戦の枠の間隔72px（すき間24px）。r回戦目（0始まり）のk番目の枠の中心の高さ
    const SLOT_HEIGHT = 48;
    const SLOT_UNIT = 72;
    const CONNECTOR_WIDTH = 32;
    const bodyHeight = slotCount * SLOT_UNIT - (SLOT_UNIT - SLOT_HEIGHT);
    const slotCenterY = (r, k) => SLOT_HEIGHT / 2 + (SLOT_UNIT / 2) * (Math.pow(2, r) - 1) + k * SLOT_UNIT * Math.pow(2, r);
    // r回戦目の2枠ずつを結び、次の回戦の枠へつなぐ線（決勝は2枠を結ぶだけ）
    const renderConnector = (r, isFinal) => (
      <div className="shrink-0">
        <div className="h-5 mb-1" />
        <svg width={CONNECTOR_WIDTH} height={bodyHeight} className="block text-gray-400" aria-hidden="true">
          {Array.from({ length: Math.floor(rounds[r].length / 2) }, (_, k) => {
            const y1 = slotCenterY(r, k * 2);
            const y2 = slotCenterY(r, k * 2 + 1);
            const mid = CONNECTOR_WIDTH / 2;
            return (
              <path
                key={`line-${r}-${k}`}
                d={`M0 ${y1} H${mid} V${y2} H0 M${mid} ${(y1 + y2) / 2} H${isFinal ? mid + 10 : CONNECTOR_WIDTH}`}
                fill="none"
                stroke="currentColor"
                strokeWidth="1.5"
              />
            );
          })}
        </svg>
      </div>
    );

    return (
      <div>
        {champion && (
          <div className="flex items-center gap-2 bg-amber-50 border border-amber-300 text-amber-800 font-extrabold text-base px-4 py-3 rounded-lg mb-4">
             🏆 優勝: {getTeamNameWithClub(champion.id)}
          </div>
        )}
        {runnerUp && (
          <div className="flex items-center gap-2 bg-gray-50 border border-gray-300 text-gray-700 font-extrabold text-base px-4 py-3 rounded-lg mb-4">
             🥈 準優勝: {getTeamNameWithClub(runnerUp.id)}
          </div>
        )}
        {thirdPlaceResult && (
          <div className="flex items-center gap-2 bg-orange-50 border border-orange-300 text-orange-800 font-extrabold text-base px-4 py-3 rounded-lg mb-4">
             🥉 3位: {getTeamNameWithClub(thirdPlaceResult.winnerId)}
          </div>
        )}
        {noMatchThirdPlaces.map(team => (
          <div key={`third-${team.id}`} className="flex items-center gap-2 bg-orange-50 border border-orange-300 text-orange-800 font-extrabold text-base px-4 py-3 rounded-lg mb-4">
             🥉 3位: {getTeamNameWithClub(team.id)}
             <span className="text-xs font-bold text-orange-700">{noMatchThirdPlaces.length > 1 ? '（3位決定戦なしの同率3位）' : '（準決勝の片方が不戦勝のため、3位決定戦なしで確定）'}</span>
          </div>
        ))}
        <div className="flex items-start p-4 min-w-max">
          {rounds.map((slots, rIdx) => (
            <React.Fragment key={`round-frag-${rIdx}`}>
              <div className="shrink-0">
                <div className="h-5 mb-1 text-xs font-bold text-gray-500 text-center">{roundLabel(rIdx)}</div>
                <div
                  className="flex flex-col"
                  style={{ paddingTop: `${slotCenterY(rIdx, 0) - SLOT_HEIGHT / 2}px`, gap: `${SLOT_UNIT * Math.pow(2, rIdx) - SLOT_HEIGHT}px` }}
                >
                  {slots.map(slot => renderSlot(slot))}
                </div>
              </div>
              {renderConnector(rIdx, rIdx === rounds.length - 1)}
            </React.Fragment>
          ))}
          {/* 3位決定戦は、勝ち上がりの線と重ならないよう、決勝の右に配置する */}
          {thirdPlaceMatch && rounds.length > 0 && (
            <div className="shrink-0 ml-6">
              <div className="h-5 mb-1 text-xs font-bold text-gray-500 text-center">3位決定戦</div>
              <div className="flex flex-col gap-2" style={{ paddingTop: `${Math.max(0, slotCenterY(rounds.length - 1, 0) - SLOT_HEIGHT / 2)}px` }}>
                {renderThirdPlaceSlot(thirdPlaceMatch.team1Id)}
                {renderThirdPlaceSlot(thirdPlaceMatch.team2Id)}
              </div>
            </div>
          )}
        </div>
      </div>
    );
  };

  // 決勝トーナメント表のA4横・印刷専用レイアウト。画面用（renderTournamentTree）の固定幅カードではなく、
  // 用紙いっぱいに各ラウンドの列を等分して広げ、枠数に応じて文字サイズも大きくする
  // namesHidden=true のときは、組の名前・所属・スコアを書かずに、枠・線・「シード」だけを描く（手書き用）
  const renderTournamentPrintSheet = (cls, { namesHidden = false } = {}) => {
    const slotCount = getTournamentSlotCount(cls);
    const getEntryAtSlot = (slot) => {
      const bySlot = entries.find(e => e.cls === cls && e.tournamentPosition === slot);
      if (bySlot) return bySlot;
      const { siblingSlot } = getTournamentSlotInfo(slot);
      const lo = Math.min(slot, siblingSlot);
      const pairMatch = matches.find(m => m.id === `T-${cls}-${lo}-${Math.max(slot, siblingSlot)}`);
      if (!pairMatch || pairMatch.status !== 'completed') return null;
      return entries.find(e => e.id === (slot === lo ? pairMatch.team1Id : pairMatch.team2Id)) || null;
    };

    const rounds = [];
    let levelSize = slotCount;
    let level = 0;
    while (levelSize >= 2) {
      rounds.push(Array.from({ length: levelSize }, (_, i) => (level === 0 ? i + 1 : level * 100 + i + 1)));
      levelSize = levelSize / 2;
      level++;
    }
    const roundLabel = (idx) => {
      const remaining = rounds.length - idx;
      if (remaining === 1) return '決勝';
      if (remaining === 2) return '準決勝';
      if (remaining === 3) return '準々決勝';
      return `${idx + 1}回戦`;
    };

    // 決勝の勝者（優勝）
    let champion = null;
    const finalSlots = rounds[rounds.length - 1];
    const finalMatch = matches.find(m => m.id === `T-${cls}-${Math.min(...finalSlots)}-${Math.max(...finalSlots)}`);
    const finalResult = finalMatch && finalMatch.status === 'completed' ? getMatchResult(finalMatch) : null;
    if (finalResult) champion = entries.find(e => e.id === finalResult.winnerId) || null;

    const thirdPlaceMatch = matches.find(m => m.id === `T3-${cls}`);
    const nameSize = { 2: 30, 4: 24, 8: 18, 16: 13 }[slotCount] || 18;
    const subSize = Math.max(9, Math.round(nameSize * 0.62));
    const GAP = '7mm';

    // その枠に組が来るか（今いる組・対戦カードの記録・下の回戦の枠から調べる）。組が来ない枠は描かない
    const matchSlots = new Set();
    matches.filter(m => m.cls === cls && m.matchType === 'tournament' && m.id.startsWith(`T-${cls}-`)).forEach(m => {
      const [a, b] = m.id.slice(`T-${cls}-`.length).split('-').map(Number);
      matchSlots.add(a); matchSlots.add(b);
    });
    // 下の回戦の2枠のうち上側の枠（1回戦の列ならnull）
    const lowerSlotOf = (slot) => {
      if (slot < 100) return null;
      const lvl = Math.floor(slot / 100);
      return (lvl - 1 === 0 ? 0 : (lvl - 1) * 100) + (slot - lvl * 100 - 1) * 2 + 1;
    };
    const makeHasTeam = (leafEntries) => {
      const memo = {};
      const has = (slot) => {
        if (memo[slot] != null) return memo[slot];
        let result = matchSlots.has(slot) || entries.some(e => e.cls === cls && e.tournamentPosition === slot) || !!leafEntries[slot];
        const lower = lowerSlotOf(slot);
        if (!result && lower != null) result = has(lower) || has(lower + 1);
        memo[slot] = result;
        return result;
      };
      return has;
    };
    // 対戦カードの生成で、不戦勝の組は最初に試合をする枠へ移り、1回戦の列の元の枠は記録に残らない。
    // 印刷では、その組を、下に組のいない範囲の一番上の1回戦の枠に置いて描き、生成の前と同じ形にする
    const hasTeamWithoutSeeds = makeHasTeam({});
    const seedAtLeaf = {};
    entries.filter(e => e.cls === cls && e.tournamentPosition != null && e.tournamentPosition >= 100).forEach(e => {
      const lower = lowerSlotOf(e.tournamentPosition);
      if (hasTeamWithoutSeeds(lower) || hasTeamWithoutSeeds(lower + 1)) return;
      const lvl = Math.floor(e.tournamentPosition / 100);
      const firstLeaf = (e.tournamentPosition - lvl * 100 - 1) * Math.pow(2, lvl) + 1;
      seedAtLeaf[firstLeaf] = e;
    });
    const hasTeam = makeHasTeam(seedAtLeaf);
    const anyPlaced = entries.some(e => e.cls === cls && e.tournamentPosition != null);
    // 組を置く前は、これまでどおり全部の枠を描く
    const isVisibleSlot = (slot) => !anyPlaced || hasTeam(slot);
    // その回戦で試合をする枠か（自分の側と相手の側の両方に組が来る）
    const isPlayedSlot = (slot) => !anyPlaced || (hasTeam(slot) && hasTeam(getTournamentSlotInfo(slot).siblingSlot));

    // 枠の高さは、名前と所属の2行が入る高さにそろえる（線の位置を枠の中央に合わせるため）
    const BOX_HEIGHT = Math.max(nameSize * 2.2, nameSize * 1.15 + subSize * 1.1 + 8);
    const renderBox = (entToShow, scoreLabelToShow, loserToShow, isSeed = false, dashed = false) => {
      const ent = namesHidden ? null : entToShow;
      const isLoser = namesHidden ? false : loserToShow; // 枠のみの印刷では、負けた組の取り消し線も出さない
      const scoreLabel = namesHidden ? null : scoreLabelToShow;
      return (
      <div
        style={{ border: dashed ? '1.5px dashed #000' : '1.5px solid #000', borderRadius: 4, padding: '2px 6px', height: BOX_HEIGHT, display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 6, background: '#fff', overflow: 'hidden' }}
      >
        <div style={{ minWidth: 0, flex: 1, opacity: isLoser ? 0.5 : 1 }}>
          <div style={{ fontSize: nameSize, fontWeight: 800, lineHeight: 1.15, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis', textDecoration: isLoser ? 'line-through' : 'none' }}>
            {ent ? `${ent.p1Name}・${ent.p2Name}` : '　'}
          </div>
          {ent && ent.club && <div style={{ fontSize: subSize, color: '#444', lineHeight: 1.1, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>（{ent.club}）</div>}
        </div>
        {isSeed && <div style={{ fontSize: subSize, fontWeight: 800, border: '1px solid #000', borderRadius: 3, padding: '0 4px', flexShrink: 0, lineHeight: 1.3 }}>シード</div>}
        {scoreLabel && <div style={{ fontSize: subSize + 2, fontWeight: 800, fontFamily: 'monospace', flexShrink: 0 }}>{scoreLabel}</div>}
      </div>
      );
    };

    const renderSlotBox = (slot) => {
      // 組が来ない枠：1回戦の列は破線の空き枠を描き、2回戦より先は場所だけ空けて何も描かない
      if (!isVisibleSlot(slot)) {
        if (slot < 100) return <div key={`ps-${slot}`}>{renderBox(null, null, false, false, true)}</div>;
        return <div key={`ps-${slot}`} style={{ height: BOX_HEIGHT }} />;
      }
      const ent = getEntryAtSlot(slot) || (slot < 100 ? seedAtLeaf[slot] : null) || null;
      const played = isPlayedSlot(slot);
      // 不戦勝で通り過ぎる枠：組の名前は入らないので、枠は描かずに線だけを横に通す
      if (!played && !ent) {
        return (
          <div key={`ps-${slot}`} style={{ height: BOX_HEIGHT, position: 'relative' }}>
            <div style={{ position: 'absolute', left: 0, right: 0, top: '50%', borderTop: '1.5px solid #000' }} />
          </div>
        );
      }
      const { siblingSlot } = getTournamentSlotInfo(slot);
      const [lo, hi] = slot < siblingSlot ? [slot, siblingSlot] : [siblingSlot, slot];
      const pairMatch = matches.find(m => m.id === `T-${cls}-${lo}-${hi}`);
      let scoreLabel = null, isLoser = false;
      if (ent && pairMatch && pairMatch.status === 'completed') {
        const result = getMatchResult(pairMatch);
        if (result) isLoser = String(result.winnerId) !== String(ent.id);
        scoreLabel = getGameWinLossText(pairMatch, ent.id);
      }
      // シード：この回戦で試合をしない組（1回戦の列に置かれ、相手がいない組）
      const isSeed = anyPlaced && !!ent && !played;
      return <div key={`ps-${slot}`}>{renderBox(ent, scoreLabel, isLoser, isSeed)}</div>;
    };

    const colHeader = (text) => (
      <div style={{ textAlign: 'center', fontSize: 14, fontWeight: 800, borderBottom: '2px solid #000', marginBottom: 4, paddingBottom: 2 }}>{text}</div>
    );

    return (
      <div>
        <div style={{ display: 'flex', gap: GAP, height: thirdPlaceMatch ? '146mm' : '160mm' }}>
          {rounds.map((slots, rIdx) => {
            const pairs = [];
            for (let i = 0; i < slots.length; i += 2) pairs.push([slots[i], slots[i + 1]]);
            return (
              <div key={`pr-${rIdx}`} style={{ flex: 1, minWidth: 0, display: 'flex', flexDirection: 'column' }}>
                {colHeader(roundLabel(rIdx))}
                <div style={{ flex: 1, display: 'flex', flexDirection: 'column' }}>
                  {pairs.map(([a, b], pIdx) => {
                    // 2枠を結ぶ線：両方に組が来るときは括弧、片方だけなら、その枠から中央へ下ろす（上げる）線だけ
                    const hasA = isVisibleSlot(a);
                    const hasB = isVisibleSlot(b);
                    const line = '1.5px solid #000';
                    return (
                      <div key={`pg-${pIdx}`} style={{ flex: 1, position: 'relative', display: 'flex', flexDirection: 'column', justifyContent: 'space-around' }}>
                        {renderSlotBox(a)}
                        {renderSlotBox(b)}
                        {hasA && hasB && (
                          <div style={{ position: 'absolute', right: '-3.5mm', top: '25%', height: '50%', width: '3.5mm', borderTop: line, borderRight: line, borderBottom: line }} />
                        )}
                        {hasA && !hasB && (
                          <div style={{ position: 'absolute', right: '-3.5mm', top: '25%', height: '25%', width: '3.5mm', borderTop: line, borderRight: line }} />
                        )}
                        {!hasA && hasB && (
                          <div style={{ position: 'absolute', right: '-3.5mm', top: '50%', height: '25%', width: '3.5mm', borderBottom: line, borderRight: line }} />
                        )}
                        {(hasA || hasB) && (
                          <div style={{ position: 'absolute', right: '-7mm', top: '50%', width: '3.5mm', borderTop: line }} />
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>
            );
          })}
          <div style={{ flex: 1, minWidth: 0, display: 'flex', flexDirection: 'column' }}>
            {colHeader('優勝')}
            <div style={{ flex: 1, display: 'flex', flexDirection: 'column', justifyContent: 'center' }}>
              {renderBox(champion, null, false)}
            </div>
          </div>
        </div>
        {thirdPlaceMatch && (
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginTop: 6 }}>
            <div style={{ fontSize: 14, fontWeight: 800, whiteSpace: 'nowrap' }}>3位決定戦</div>
            {[thirdPlaceMatch.team1Id, thirdPlaceMatch.team2Id].map((tid, i) => {
              const ent = entries.find(e => e.id === tid) || null;
              const r = thirdPlaceMatch.status === 'completed' ? getMatchResult(thirdPlaceMatch) : null;
              return (
                <React.Fragment key={`tp-${i}`}>
                  {i === 1 && <div style={{ fontSize: 14, fontWeight: 800 }}>vs</div>}
                  <div style={{ flex: 1, minWidth: 0 }}>
                    {renderBox(ent, r ? getGameWinLossText(thirdPlaceMatch, tid) : null, !!r && String(r.winnerId) !== String(tid))}
                  </div>
                </React.Fragment>
              );
            })}
          </div>
        )}
      </div>
    );
  };

  // メールアイコン押下時：PCでメールアプリが未設定だとmailtoリンクが無反応になるため、
  // アドレスの表示・コピー・Gmail/メールアプリでの作成を選べるダイアログを開く
  const handleOpenContactMail = (e) => {
    e.preventDefault();
    const copyAddress = async () => {
      try {
        await navigator.clipboard.writeText(CONTACT_EMAIL);
      } catch (err) {
        const ta = document.createElement('textarea');
        ta.value = CONTACT_EMAIL;
        document.body.appendChild(ta);
        ta.select();
        document.execCommand('copy');
        ta.remove();
      }
      setDialog({ title: "コピーしました", message: `${CONTACT_EMAIL} をクリップボードにコピーしました。`, onClose: () => setDialog(null) });
    };
    setDialog({
      title: "メールでのお問い合わせ",
      message: (
        <div className="text-left space-y-3 text-sm">
          <div className="font-mono font-bold break-all bg-gray-50 border rounded p-2.5 select-all">{CONTACT_EMAIL}</div>
          <div className="flex flex-wrap gap-2">
            <a href={`https://mail.google.com/mail/?view=cm&fs=1&to=${encodeURIComponent(CONTACT_EMAIL)}`} target="_blank" rel="noopener noreferrer" className="px-3 py-1.5 rounded border border-gray-300 hover:bg-gray-50 font-bold text-gray-700">Gmailで作成</a>
            <a href={`mailto:${CONTACT_EMAIL}`} className="px-3 py-1.5 rounded border border-gray-300 hover:bg-gray-50 font-bold text-gray-700">メールアプリで作成</a>
          </div>
        </div>
      ),
      confirmText: "アドレスをコピー",
      confirmBg: "bg-[#2c5f4e] hover:bg-[#1f4236]",
      onConfirm: copyAddress,
      onClose: () => setDialog(null)
    });
  };

  const viewHome = (
    <div className="max-w-4xl mx-auto space-y-8 animate-fade-in">
      <div ref={measureTitleRef} className="bg-[#2c5f4e] text-white rounded-2xl p-8 md:p-12 text-center shadow-lg relative overflow-hidden">
        <button onClick={() => setCurrentTab('guide')} className="absolute top-4 right-4 z-10 text-xs md:text-sm font-bold text-white/80 hover:text-white bg-white/10 hover:bg-white/20 rounded-full px-3 py-1 inline-flex items-center gap-1 whitespace-nowrap">📖 ご利用ガイド</button>
        <h1
          className="font-extrabold mb-4 tracking-wider relative z-10 leading-tight break-words"
          style={{ fontSize: `${titleFontSize}px` }}
        >
          {config.title}
        </h1>
        <div className="mb-8 relative z-10 md:min-h-[88px] md:flex md:items-center md:justify-center">
          <p className="text-xl md:text-2xl font-light">{config.date}</p>
          {/* 左側の空きスペース：Instagram（カラーの大きなアイコン）とメール（アイコンのみ） */}
          <div className="mt-3 md:mt-0 flex items-center justify-center gap-3 md:absolute md:left-0 md:top-1/2 md:-translate-y-1/2">
            <a
              href={`https://www.instagram.com/${CONTACT_INSTAGRAM}/`}
              target="_blank"
              rel="noopener noreferrer"
              aria-label={`Instagram @${CONTACT_INSTAGRAM}`}
              title={`Instagram @${CONTACT_INSTAGRAM}`}
              className="inline-block hover:scale-105 transition-transform"
            >
              <IconInstagram />
            </a>
            <a
              href={`mailto:${CONTACT_EMAIL}`}
              onClick={handleOpenContactMail}
              aria-label={`メール ${CONTACT_EMAIL}`}
              title={CONTACT_EMAIL}
              className="inline-flex items-center justify-center w-[52px] h-[52px] rounded-xl bg-white/15 hover:bg-white/25 text-white hover:scale-105 transition-all"
            >
              <IconMail size={28} />
            </a>
          </div>
          {/* 右側：電話番号 */}
          {config.contactPhone && (
            <div className="mt-2 md:mt-0 md:absolute md:right-0 md:top-1/2 md:-translate-y-1/2">
              <span className="inline-flex items-center gap-1.5 text-sm font-bold text-white/90 bg-white/10 rounded-full px-3 py-1.5 whitespace-nowrap">
                <IconPhone /> {config.contactPhone}
              </span>
            </div>
          )}
        </div>
        <div className="flex flex-col md:flex-row md:flex-wrap justify-center gap-4 relative z-10">
          <button onClick={() => {
            const periodCheck = checkEntryPeriod(config);
            if (!periodCheck.ok) {
              setDialog({ title: "受付期間外です", message: periodCheck.message, onClose: () => setDialog(null) });
              return;
            }
            // 修正の途中でトップへ戻った場合なども、前の人の登録内容を残さない
            if (editMode || currentEditId !== null) discardEditForm();
            furiganaDirtyRef.current = { p1LastName: false, p1FirstName: false, p2LastName: false, p2FirstName: false };
            setCurrentTab('entry');
          }} className="bg-orange-500 hover:bg-orange-600 text-white font-bold py-4 px-8 rounded-full shadow-lg flex items-center justify-center gap-2 text-base whitespace-nowrap md:shrink-0"><IconUser /> 大会にエントリー</button>
          <button onClick={() => { setEntrySearchName(''); setEntrySearchClub(''); setCurrentTab('search'); }} className="bg-white text-[#2c5f4e] hover:bg-gray-100 font-bold py-4 px-8 rounded-full shadow-lg border-2 border-[#2c5f4e] flex items-center justify-center gap-2 text-base whitespace-nowrap md:shrink-0">🔍 確認</button>
          <button onClick={() => {
            if (isEntryDeadlinePassed(config)) {
              setDialog({ title: "受付期間終了", message: ENTRY_DEADLINE_PASSED_MESSAGE(config), onClose: () => setDialog(null) });
              return;
            }
            setCurrentTab('editLogin');
          }} className="bg-white text-[#2c5f4e] hover:bg-gray-100 font-bold py-4 px-8 rounded-full shadow-lg border-2 border-[#2c5f4e] flex items-center justify-center gap-2 text-base whitespace-nowrap md:shrink-0"><IconSettings /> 修正・取消</button>
          <button onClick={() => setCurrentTab('dashboard')} className="bg-blue-600 hover:bg-blue-700 text-white font-bold py-4 px-8 rounded-full shadow-lg flex items-center justify-center gap-2 text-base whitespace-nowrap md:shrink-0"><IconSmartphone /> 当日の進行状況・対戦表</button>
        </div>
      </div>

      {config.announcement && (
        <div className="bg-white text-gray-800 rounded-xl p-4 text-sm md:text-base text-left shadow-md border-l-4 border-[#2c5f4e] whitespace-pre-wrap">
          <span className="font-bold text-[#2c5f4e]">📢 お知らせ：</span>{config.announcement}
        </div>
      )}

      <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100 space-y-6">
        <div>
           <h2 className="text-2xl font-bold border-b-2 border-[#2c5f4e] pb-2 mb-6 text-[#2c5f4e] flex items-center gap-2"><IconCheckCircle /> 大会要項</h2>
           <div className="grid grid-cols-1 md:grid-cols-2 gap-y-4 gap-x-8 text-gray-700 text-lg">
             <div><strong className="block text-base text-gray-500">日程</strong>{config.date}</div>
             <div><strong className="block text-base text-gray-500">タイムスケジュール</strong>開館:{config.timeOpen} / 受付:{config.timeReception}〜 / 試合開始:{config.timeStart}</div>
             <div className="md:col-span-2"><strong className="block text-base text-gray-500">会場</strong>{config.venue}</div>
             <div className="md:col-span-2"><strong className="block text-base text-gray-500">参加費（1組あたり）</strong>{Object.entries(config.fees).map(([feeName, feePrice]) => `${feeName}: ${feePrice}円`).join(' / ')}</div>
             <div className="md:col-span-2"><strong className="block text-base text-gray-500">申込期間</strong><span className="text-red-500 font-bold">{config.entryStartDate ? `${formatPeriodDate(config.entryStartDate, config)} 〜 ` : ''}{formatPeriodDate(config.deadline, config)}</span></div>
             <div className="md:col-span-2">
               <strong className="block text-base text-gray-500">エントリー状況（登録済み）</strong>
               <div className="flex flex-wrap gap-x-5 gap-y-1">
                 {config.classes.map(cls => (
                   <span key={cls}>{cls}: <strong>{entries.filter(e => e.cls === cls).length}</strong>組</span>
                 ))}
                 <span className="font-bold text-[#2c5f4e]">合計: {entries.length}組</span>
               </div>
             </div>
             <div className="md:col-span-2 bg-yellow-50 border-l-4 border-yellow-400 p-3 text-base mt-2 whitespace-pre-wrap"><strong className="block mb-1">注意事項</strong>{config.notes}</div>
           </div>
        </div>

        <div className="bg-slate-50 border border-slate-200 rounded-xl p-5 space-y-3">
           <h3 className="text-lg font-bold text-slate-800 flex items-center gap-2 border-b border-slate-200 pb-2">
              🏸 試合ルール（クラス別）
           </h3>
           <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
              {config.classes.map(cls => (
                <div key={cls} className="bg-white p-3 rounded-lg border shadow-2xs">
                   <div className="font-bold text-emerald-800 text-base mb-1">{cls}</div>
                   <div className="text-xs text-slate-500 font-bold mb-0.5">予選</div>
                   <p className="text-sm text-slate-700 whitespace-pre-line mb-2">{getParticipantAnnouncement(getMatchRule(cls, 'league'))}</p>
                   <div className="text-xs text-slate-500 font-bold mb-0.5">決勝</div>
                   <p className="text-sm text-slate-700 whitespace-pre-line">{getParticipantAnnouncement(getMatchRule(cls, 'tournament'))}</p>
                </div>
              ))}
           </div>
        </div>

        <div className="bg-slate-50 border border-slate-200 rounded-xl p-5 space-y-3">
           <h3 className="text-lg font-bold text-slate-800 flex items-center gap-2 border-b border-slate-200 pb-2">
              🏸 審判割り当て ＆ スコア提出の流れ
           </h3>
           <p className="text-sm text-slate-600 font-bold">
              ※原則として、審判は同一クラス内のペアが担当します。予選リーグと決勝トーナメントで分担の決め方が異なります。
           </p>
           <div className="grid grid-cols-1 md:grid-cols-2 gap-3 text-sm text-slate-700 pt-1">
              <div className="bg-white p-3 rounded-lg border shadow-2xs space-y-1">
                 <div className="font-bold text-emerald-800 text-base">1. 予選リーグの審判</div>
                 <p className="leading-relaxed">直前試合の<strong>【勝者組】が主審・副審</strong>を務め、<strong>【敗者組】が線審</strong>を務めます。</p>
                 <p className="text-xs text-gray-500 pt-0.5">※初戦（そのコートで最初の試合）は、同クラスの空いているペアが審判を担当します（グループは問いません）。</p>
              </div>
              <div className="bg-white p-3 rounded-lg border shadow-2xs space-y-1">
                 <div className="font-bold text-emerald-800 text-base">1'. 決勝トーナメントの審判</div>
                 <p className="leading-relaxed"><strong>決勝トーナメントで既に敗退したペア</strong>の中から、直前に敗退した順に主審・副審／線審を割り当てます。決勝進出者は審判を担当しません。</p>
                 <p className="text-xs text-gray-500 pt-0.5">※予選敗退（決勝トーナメントに進出できなかった）ペアは対象外です。1回戦は2試合ずつ組になり、まだ試合が始まっていない相方の試合の2ペアが互いに審判し合います。決勝は結果的に、直前の準決勝で敗れた2ペアが担当します。</p>
              </div>
              <div className="bg-white p-3 rounded-lg border shadow-2xs space-y-1">
                 <div className="font-bold text-emerald-800 text-base">2. 試合後の受渡</div>
                 <p className="leading-relaxed">試合終了後、主審は結果を記入したスコア用紙を<strong>【勝者ペアの代表者】</strong>に渡します。</p>
              </div>
              <div className="bg-white p-3 rounded-lg border shadow-2xs space-y-1">
                 <div className="font-bold text-emerald-800 text-base">3. 事務局への提出</div>
                 <p className="leading-relaxed">勝者・敗者両ペアの代表者が一緒にスコア用紙を持って事務局本部へ提出します。</p>
              </div>
              <div className="bg-white p-3 rounded-lg border shadow-2xs space-y-1">
                 <div className="font-bold text-emerald-800 text-base">4. 次試合の指示・他クラス応援</div>
                 <p className="leading-relaxed">事務局は勝者ペアに次試合のスコア用紙を渡し、敗者ペアには線審に入るよう案内します。</p>
                 <p className="text-xs text-gray-500 pt-0.5">※組数が少なく同一クラス内から審判が出せない場合は、他クラスの空きペアに応援を依頼します。</p>
              </div>
           </div>
        </div>
      </div>

      {config.sponsors.length > 0 && (
        <div className="bg-gradient-to-br from-amber-50 to-orange-50 rounded-xl shadow-md p-6 border-2 border-amber-300">
          <h2 className="text-lg md:text-xl font-extrabold text-amber-800 text-center mb-4">ご協賛企業の皆様（五十音順）</h2>
          <div className="flex flex-wrap justify-center gap-3">
            {config.sponsors.map((sponsor, i) => (
              <div key={i} className="bg-white border border-amber-300 rounded-lg px-5 py-2.5 text-amber-900 font-bold text-base shadow-sm">
                {sponsor}
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );

  const viewParticipantGuide = (
    <div className="max-w-3xl mx-auto space-y-6 animate-fade-in">
      <div className="flex justify-between items-center">
        <h2 className="text-2xl font-extrabold text-slate-800 flex items-center gap-2">📖 ご利用ガイド（参加者向け）</h2>
        <button onClick={() => setCurrentTab('home')} className="text-sm font-bold text-gray-500 hover:text-gray-800">トップへ戻る</button>
      </div>

      <div className="bg-white border-2 rounded-xl p-6 shadow-sm space-y-3">
        <h3 className="font-extrabold text-lg text-gray-800">① 大会にエントリーする</h3>
        <p className="text-sm text-gray-600 leading-relaxed">トップ画面の「大会要項」には、参加費の区分と、クラスごとの登録済みの組数（エントリー状況）が表示されます。</p>
        <p className="text-sm text-gray-600 leading-relaxed">トップ画面の「大会にエントリー」から、出場クラス・所属クラブ・ペアのお名前（姓・名）とふりがな・連絡先を入力して登録します。メールアドレスの入力は任意です。</p>
        <ul className="text-sm text-gray-600 list-disc pl-5 space-y-1">
          <li>お名前を漢字で入力すると、ふりがな欄にはひらがなの読みが自動で入ります（自動入力後も自由に修正できます）。</li>
          <li>エントリーは「申込期間」内のみ受け付けています。期間外は登録できません。</li>
          <li>登録完了時に表示・発行される合言葉（パスワード）は、内容の修正・取消に必要です。必ず控えてください。</li>
          <li>トップ画面の「確認」で、お名前や所属クラブ名から、登録状況を検索できます。プライバシー保護のため、お名前は、名（下の名前）の先頭の1文字が「○」で表示されます（例：山田○郎）。</li>
        </ul>
      </div>

      <div className="bg-white border-2 rounded-xl p-6 shadow-sm space-y-3">
        <h3 className="font-extrabold text-lg text-gray-800">② 登録内容を修正・取消する</h3>
        <p className="text-sm text-gray-600 leading-relaxed">トップ画面の「修正・取消」から、エントリー時の受付IDと合言葉（パスワード）でログインすると、登録内容の修正や取消ができます。</p>
        <ul className="text-sm text-gray-600 list-disc pl-5 space-y-1">
          <li>修正・取消ができるのは申込締切までです。締切後にパートナーの変更などが必要になった場合は、事務局へご連絡ください（事務局側で修正できます）。</li>
          <li>ペアのお名前を修正すると、組み合わせ表や審判表示にもそのまま反映されます。</li>
        </ul>
      </div>

      <div className="bg-white border-2 rounded-xl p-6 shadow-sm space-y-3">
        <h3 className="font-extrabold text-lg text-gray-800">③ 当日の進行状況・対戦表を見る</h3>
        <p className="text-sm text-gray-600 leading-relaxed">トップ画面の「当日の進行状況・対戦表」から、以下の内容をリアルタイムで確認できます。パスワードの入力を求められた場合は、事務局からお知らせするパスワードを入力してください（一度入力すると、その端末では次から入力は不要です）。</p>
        <ul className="text-sm text-gray-600 list-disc pl-5 space-y-1">
          <li><strong>コート進行</strong>：どのコートで、どの試合が行われているか、スコアを確認できます。</li>
          <li><strong>予選リーグ表</strong>：グループ内の対戦カードと結果を一覧で確認できます。</li>
          <li><strong>決勝トーナメント</strong>：予選終了後、グループ順位と決勝トーナメントの組み合わせ・結果を確認できます。</li>
        </ul>
      </div>

      <div className="bg-white border-2 rounded-xl p-6 shadow-sm space-y-3">
        <h3 className="font-extrabold text-lg text-gray-800">④ 試合ルールを確認する</h3>
        <p className="text-sm text-gray-600 leading-relaxed">トップ画面の「試合ルール（クラス別）」欄に、クラスごとの予選・決勝それぞれのルール（セット数・各ゲームの点数・MAX点数・デュースの有無）が表示されます。マスタ設定が変更されても、既に行われた試合・組まれた試合のルールは変わりません。</p>
      </div>

      <div className="bg-white border-2 rounded-xl p-6 shadow-sm space-y-3">
        <h3 className="font-extrabold text-lg text-gray-800">⑤ 審判の担当・スコア提出の流れ</h3>
        <p className="text-sm text-gray-600 leading-relaxed">トップ画面下部の「審判割り当て＆スコア提出の流れ」をご確認ください。直前の試合の勝者ペアが主審・副審、敗者ペアが線審を担当し、試合終了後は勝者・敗者両ペアの代表者が一緒にスコア用紙を事務局本部へ提出します。</p>
      </div>

      <div className="bg-white border-2 rounded-xl p-6 shadow-sm space-y-3">
        <h3 className="font-extrabold text-lg text-gray-800">⑥ お問い合わせ</h3>
        <p className="text-sm text-gray-600 leading-relaxed">大会事務局への連絡は、トップ画面の次の方法をご利用ください。</p>
        <ul className="text-sm text-gray-600 list-disc pl-5 space-y-1">
          <li><strong>電話</strong>：トップ画面の日付の右に表示されている電話番号へおかけください。</li>
          <li><strong>メール</strong>：トップ画面のメールのアイコンを押すと、アドレスのコピー、メールの作成（Gmail／お使いのメールアプリ）ができます。</li>
          <li><strong>Instagram</strong>：トップ画面のInstagramのアイコンから、大会の公式アカウントを開けます。</li>
        </ul>
      </div>

      <div className="bg-white border-2 rounded-xl p-6 shadow-sm space-y-3">
        <h3 className="font-extrabold text-lg text-gray-800">⑦ よくある質問</h3>
        <div className="space-y-3">
          {[
            ['予選リーグで勝敗・得失点差・総得点まで全く同じ組が出たら？', 'その場合は当日、事務局によるジャンケンまたは抽選で順位を決定します。決定次第、順位表・決勝トーナメントに反映されます。'],
            ['合言葉（パスワード）を忘れてしまった', '事務局本部までお声がけください。'],
            ['受付IDを忘れてしまった', 'トップ画面の「確認」で、お名前や所属クラブ名から検索すると、受付IDを確認できます。'],
            ['申込締切後にパートナーが変わることになった', '締切後は「修正・取消」からは変更できません。事務局へご連絡ください。事務局側でペアのお名前を修正すると、組み合わせ表などにも反映されます。'],
            ['エントリーしたのに「受付期間外です」と表示される', '申込期間（トップ画面の大会要項に記載）の前後はエントリーできません。期間内に改めてお試しください。'],
          ].map(([q, a]) => (
            <div key={q} className="border-l-4 border-[#2c5f4e] bg-gray-50 rounded-r-lg p-3">
              <div className="font-bold text-sm text-gray-800">Q. {q}</div>
              <div className="text-xs text-gray-600 mt-1">A. {a}</div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );

  const viewDashboard = (
    <div className="max-w-6xl mx-auto animate-fade-in space-y-6">
      <div className="flex justify-between items-center">
         <h2 className="text-2xl font-bold flex items-center gap-2"><IconSmartphone /> 進行状況ダッシュボード</h2>
         <button onClick={() => setCurrentTab('home')} className="text-sm text-gray-500 hover:text-gray-800 underline">ホームへ戻る</button>
      </div>

      <div className="bg-emerald-50 border border-emerald-200 text-emerald-900 p-3 rounded-lg text-xs flex flex-col sm:flex-row justify-between items-start sm:items-center gap-2">
         <div>
            <span className="font-bold bg-emerald-700 text-white px-2 py-0.5 rounded text-[10px] mr-2">審判ルール</span>
            <strong>予選：直前試合の勝者組➔主審・副審／敗者組➔線審　決勝T：直前に敗退したペアが担当（予選敗退ペアは対象外）</strong>
            <span className="text-[11px] text-emerald-800 ml-2">（※候補が見つからない場合は他クラス応援→本部スタッフの順で自動フォールバック）</span>
         </div>
         <span className="text-[11px] text-emerald-700">※両ペアでスコア用紙を持って事務局へ提出</span>
      </div>

      <div className="flex border-b border-gray-300">
         <button onClick={() => setDashTab('matches')} className={`px-4 py-3 font-bold ${dashTab === 'matches' ? 'text-[#2c5f4e] border-b-4 border-[#2c5f4e]' : 'text-gray-400'}`}>コート進行</button>
         <button onClick={() => setDashTab('league')} className={`px-4 py-3 font-bold ${dashTab === 'league' ? 'text-[#2c5f4e] border-b-4 border-[#2c5f4e]' : 'text-gray-400'}`}>予選リーグ表</button>
         <button onClick={() => setDashTab('tournament')} className={`px-4 py-3 font-bold ${dashTab === 'tournament' ? 'text-[#2c5f4e] border-b-4 border-[#2c5f4e]' : 'text-gray-400'}`}>決勝トーナメント</button>
      </div>

      {dashTab !== 'matches' && (
        <div className="flex gap-2 overflow-x-auto pb-2">
          {config.classes.map(cls => (
            <button key={cls} onClick={() => setSelectedClass(cls)} className={`px-6 py-2 rounded-full font-bold whitespace-nowrap shadow-sm ${selectedClass === cls ? 'bg-[#2c5f4e] text-white' : 'bg-white text-gray-600'}`}>{cls}</button>
          ))}
        </div>
      )}

      <div className="min-h-[400px]">
        {dashTab === 'matches' && (
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
             {Array.from({length: config.courts}).map((_, i) => {
                const courtNum = i + 1;
                const activeMatch = getActiveMatchForCourt(courtNum);
                
                let badgeClass = 'bg-gray-100 text-gray-500';
                if (activeMatch) {
                  if (activeMatch.status === 'calling') { badgeClass = 'bg-yellow-100 text-yellow-800 border border-yellow-300'; }
                  else if (activeMatch.status === 'recepted' || activeMatch.status === 'in_progress') { badgeClass = 'bg-blue-100 text-blue-800 border border-blue-300'; }
                  else if (activeMatch.status === 'completed') { badgeClass = 'bg-green-100 text-green-700 border border-green-300'; }
                }

                return (
                  <div key={`court-${i}`} className="bg-white rounded-xl shadow-sm border border-gray-200">
                     <div className="bg-gray-100 px-3 py-2 flex justify-between items-center border-b rounded-t-xl">
                        <div className="flex items-center gap-2">
                           <span className="font-extrabold text-sm text-gray-700">第 {courtNum} コート</span>
                           {activeMatch && activeMatch.status !== 'calling' && (
                              <span className="text-red-600 font-bold text-xs">
                                 {activeMatch.status === 'completed' ? '試合済' : (activeMatch.status === 'recepted' ? 'コール済' : '試合中')}
                              </span>
                           )}
                        </div>

                        {activeMatch && (() => {
                           const ref = getRefereeForMatch(activeMatch);
                           const hasSub = ref.substitutionNotes && ref.substitutionNotes.length > 0;
                           const tooltipKey = `dash-${courtNum}`;
                           const isOpen = refTooltipOpenKey === tooltipKey;
                           return (
                              <div className="relative group inline-block">
                                 <span
                                   onClick={(e) => { e.stopPropagation(); setRefTooltipOpenKey(refTooltipOpenKey === tooltipKey ? null : tooltipKey); }}
                                   className={`text-[10px] px-2 py-0.5 rounded cursor-pointer font-bold shadow-xs transition-colors ${hasSub ? 'bg-amber-500 text-white hover:bg-amber-600' : 'bg-[#2c5f4e] text-white hover:bg-[#1f4236]'}`}
                                 >
                                    審判 {hasSub ? '⚠️' : 'ℹ️'}
                                 </span>
                                 <div
                                   className={`absolute right-0 w-64 bg-slate-800 text-white text-[11px] p-2.5 rounded-lg shadow-2xl z-50 pointer-events-none transition-all ${isOpen ? 'block' : 'hidden group-hover:block'}`}
                                   style={{ bottom: '100%', top: 'auto', marginBottom: '8px' }}
                                 >
                                    <div className="font-bold border-b border-slate-600 pb-1 mb-1.5 text-emerald-400 flex justify-between">
                                       <span>審判割り当て</span>
                                       <span className="text-[9px] text-slate-300">({activeMatch.cls})</span>
                                    </div>
                                    <div className="truncate my-0.5"><span className="text-gray-400 font-bold">主・副審:</span> {ref.main}</div>
                                    <div className="truncate my-0.5"><span className="text-gray-400 font-bold">線審:</span> {ref.line}</div>
                                    {hasSub && (
                                       <div className="mt-1.5 pt-1.5 border-t border-slate-600 text-amber-300 space-y-0.5">
                                          {ref.substitutionNotes.map((note, i) => <div key={i} className="leading-snug">⚠️ {note}</div>)}
                                       </div>
                                    )}
                                 </div>
                              </div>
                           );
                        })()}
                     </div>

                     <div className="p-4 flex flex-col min-h-32 justify-between text-center">
                       {activeMatch ? (
                          <div>
                             {typeof activeMatch.matchNo === 'number' && (
                                <span className="font-mono font-extrabold bg-slate-700 text-white px-1.5 py-0.5 rounded mb-1 inline-flex items-baseline gap-0.5">
                                   <span className="text-[8px]">第</span><span className="text-sm text-red-400">{activeMatch.matchNo}</span><span className="text-[8px]">試合</span>
                                </span>
                             )}
                             <span className={`text-sm font-bold px-2.5 py-0.5 rounded-full mb-2 block ${badgeClass}`}>
                                ({activeMatch.cls}) {activeMatch.matchType === 'tournament' ? activeMatch.group : `グループ${activeMatch.group}`}
                             </span>
                             <div className="text-sm font-bold truncate w-full">{getTeamNameWithClub(activeMatch.team1Id)}</div>
                             <div className={activeMatch.status === 'completed' ? 'text-base font-extrabold text-gray-800 my-1' : 'text-sm text-gray-400 my-1'}>
                                {activeMatch.status === 'completed' ? getScoreDisplayText(activeMatch) : 'vs'}
                             </div>
                             <div className="text-sm font-bold truncate w-full">{getTeamNameWithClub(activeMatch.team2Id)}</div>
                          </div>
                       ) : (<span className="text-gray-300 font-bold text-lg my-auto">空き</span>)}
                     </div>
                  </div>
                );
             })}
          </div>
        )}
        {dashTab === 'league' && (
          <div>
             <h3 className="text-xl font-bold mb-4">{selectedClass} - 予選リーグ</h3>
             <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
               {['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].map(group => {
                 const groupEntries = entries.filter(e => e.cls === selectedClass && e.group === group);
                 if (groupEntries.length === 0) return null;

                 // 未消化の試合も含めて全試合を対象にし、対戦マスに試合番号を表示できるようにする
                 const groupMatches = matches.filter(m => m.cls === selectedClass && m.group === group);

                 return (
                   <div key={`group-${group}`} className="bg-white p-4 rounded-xl shadow-sm border border-gray-200 overflow-x-auto">
                      <h4 className="font-bold text-lg mb-3 border-l-4 border-[#2c5f4e] pl-2">グループ {group}</h4>
                      <table className="min-w-full w-max text-sm text-center border-collapse whitespace-nowrap">
                         <thead>
                            <tr className="text-gray-500">
                               <th className="border p-2 bg-gray-50 text-left min-w-[110px]">ペア (所属)</th>
                               {groupEntries.map((e2, i) => (
                                  <th key={`th-${i}`} className="border p-2 bg-gray-50">
                                     <div>{i + 1}</div>
                                     <div className="text-xs font-bold text-gray-600 truncate max-w-[56px] mx-auto">{e2.p1LastName || e2.p1Name}</div>
                                     <div className="text-xs font-bold text-gray-600 truncate max-w-[56px] mx-auto">{e2.p2LastName || e2.p2Name}</div>
                                  </th>
                               ))}
                               <th className="border p-2 bg-blue-50">勝敗</th>
                            </tr>
                         </thead>
                         <tbody>
                            {groupEntries.map((ent, i) => {
                               let wins = 0;
                               let losses = 0;

                               return (
                                 <tr key={ent.id}>
                                    <td className="border p-2 text-left font-bold max-w-[130px]">
                                       <div className="truncate"><span className="text-gray-400 text-xs mr-1">{i+1}</span>{ent.p1Name}・{ent.p2Name}</div>
                                       {ent.club && <div className="text-xs text-gray-500 font-normal truncate">({ent.club})</div>}
                                    </td>
                                    {groupEntries.map((opp, j) => {
                                       if (i === j) return <td key={`td-${j}`} className="border p-2 bg-gray-100 font-bold">-</td>;
                                       const match = groupMatches.find(m => (m.team1Id === ent.id && m.team2Id === opp.id) || (m.team1Id === opp.id && m.team2Id === ent.id));

                                       if (!match) return <td key={`td-${j}`} className="border p-2 text-gray-300">-</td>;

                                       const isDecided = match.status === 'completed';
                                       let scoreText = '';
                                       if (isDecided) {
                                         scoreText = getGameWinLossText(match, ent.id);
                                         const result = getMatchResult(match);
                                         if (result) {
                                           if (String(result.winnerId) === String(ent.id)) wins++; else losses++;
                                         }
                                       }

                                       return (
                                         <td key={`td-${j}`} className="border p-2 text-xs font-bold">
                                            {isDecided ? (
                                               <span className="text-sm">{scoreText}</span>
                                            ) : typeof match.matchNo === 'number' ? (
                                               <span className="font-bold whitespace-nowrap">
                                                  <span className="text-[9px]">第</span>
                                                  <span className="text-sm text-red-600">{match.matchNo}</span>
                                                  <span className="text-[9px]">試合</span>
                                               </span>
                                            ) : (
                                               <span className="text-gray-300 font-normal">-</span>
                                            )}
                                         </td>
                                       );
                                    })}
                                    <td className="border p-2 font-bold text-blue-700">{wins}勝{losses}敗</td>
                                 </tr>
                               );
                            })}
                         </tbody>
                      </table>
                   </div>
                 );
               })}
             </div>
          </div>
        )}
        {dashTab === 'tournament' && (
          <div>
            <h3 className="text-xl font-bold mb-4">{selectedClass} - 決勝トーナメント</h3>
            {isLeagueComplete(selectedClass) ? (
              <div className="space-y-6">
                 <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
                    {['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].map(group => {
                       const groupEntries = entries.filter(e => e.cls === selectedClass && e.group === group);
                       if (groupEntries.length === 0) return null;

                       const standings = getGroupStandings(selectedClass, group);
                       const hasTiedWins = standings.some((ent, i) => i > 0 && ent.wins === standings[i - 1].wins);
                       const tieClusters = getTieClusters(selectedClass, group);
                       const unresolvedClusters = tieClusters.filter(c => !c.resolved);
                       const unresolvedIds = new Set(unresolvedClusters.flatMap(c => c.members.map(m => m.id)));

                       return (
                          <div key={`standings-${group}`} className="bg-white rounded-xl border border-gray-200 p-4">
                             <h4 className="font-bold text-lg mb-3 border-l-4 border-[#2c5f4e] pl-2">グループ {group} 順位表</h4>
                             <table className="w-full text-sm text-center border-collapse">
                                <thead>
                                   <tr className="text-gray-500">
                                      <th className="border p-2 bg-gray-50">順位</th>
                                      <th className="border p-2 bg-gray-50 text-left">ペア (所属)</th>
                                      <th className="border p-2 bg-blue-50">勝敗</th>
                                      <th className="border p-2 bg-blue-50">得失点差</th>
                                   </tr>
                                </thead>
                                <tbody>
                                   {standings.map((ent, i) => {
                                      const isTied = hasTiedWins && standings.some((other, k) => k !== i && other.wins === ent.wins);
                                      const isUnresolved = unresolvedIds.has(ent.id);
                                      return (
                                         <tr key={ent.id} className={isUnresolved ? 'bg-red-50' : ''}>
                                            <td className="border p-2 font-bold">{i + 1}</td>
                                            <td className="border p-2 text-left font-bold truncate max-w-[220px]">{getTeamNameWithClub(ent.id)}</td>
                                            <td className="border p-2 font-bold text-blue-700">{ent.wins}勝{ent.losses}敗</td>
                                            <td className={`border p-2 font-bold ${isUnresolved ? 'text-red-600 bg-red-50' : isTied ? 'text-orange-600 bg-orange-50' : 'text-gray-600'}`}>
                                               {ent.pointDiff > 0 ? `+${ent.pointDiff}` : ent.pointDiff}
                                            </td>
                                         </tr>
                                      );
                                   })}
                                </tbody>
                             </table>
                             {hasTiedWins && (
                                <p className="text-xs text-orange-600 font-bold mt-2">※ 勝敗数が同じ組は得失点差で順位を決定しています</p>
                             )}
                             {unresolvedClusters.length > 0 && (
                                <div className="mt-3 p-3 bg-red-50 border border-red-300 rounded-lg">
                                   <p className="text-xs text-red-700 font-bold">⚠️ 勝敗・得失点差・総得点のすべてが同じ組があります。順位は事務局にて決定次第、更新されます。</p>
                                </div>
                             )}
                          </div>
                       );
                    })}
                 </div>
                 <div className="bg-white rounded-xl border border-gray-200 overflow-x-auto">
                    {renderTournamentTree(selectedClass, false)}
                 </div>
              </div>
            ) : (
              <div className="bg-white rounded-xl border border-gray-200 py-16 text-center text-gray-400 font-bold">
                 予選リーグ終了後に表示されます
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );

  const viewEntryForm = (
    <div className="max-w-2xl mx-auto bg-white p-6 md:p-8 rounded-xl shadow-md animate-fade-in border-t-4 border-[#2c5f4e]">
      <div className="flex justify-between items-center mb-6 border-b pb-4">
         <h2 className="text-2xl font-bold flex items-center gap-2">{editMode ? '登録内容の修正・取消' : '大会エントリー'}</h2>
         <button onClick={() => { setCurrentTab('home'); if (editMode || currentEditId !== null) discardEditForm(); }} className="text-sm text-gray-500 hover:text-gray-800">キャンセル</button>
      </div>
      <form onSubmit={editMode ? handleEditSubmit : handleEntrySubmit} className="space-y-6">
        <div className="bg-gray-50 p-4 rounded-lg border space-y-4">
          <div>
            <label className="block text-sm font-bold text-gray-700 mb-2">出場クラス <span className="text-red-500">*</span></label>
            <select className="w-full p-3 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={entryForm.cls || (config.classes.length > 0 ? config.classes[0] : '')} onChange={(e) => setEntryForm({...entryForm, cls: e.target.value})} required>
              {config.classes.map(c => <option key={c} value={c}>{c}</option>)}
            </select>
          </div>
          <div>
            <label className="block text-sm font-bold text-gray-700 mb-2">所属クラブ名 (学校名) <span className="text-red-500">*</span></label>
            <input type="text" placeholder="例: 紀北バドミントンクラブ / ○○高校" className="w-full p-3 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={entryForm.club} onChange={(e) => setEntryForm({...entryForm, club: e.target.value})} required />
          </div>

          <div>
            <label className="block text-sm font-bold text-gray-700 mb-2">クラブ内順位（同一所属から同一クラスに複数ペアが出場する場合のみ）</label>
            <select
              className="w-full p-3 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none"
              value={entryForm.clubRank ?? ''}
              onChange={(e) => setEntryForm({...entryForm, clubRank: e.target.value})}
            >
              <option value="">未選択（該当しない場合）</option>
              {Array.from({ length: 5 }, (_, i) => i + 1).map(n => (
                <option key={n} value={n}>{n}（{n}番手）</option>
              ))}
            </select>
            <p className="text-xs text-gray-500 mt-1">※同じ出場クラスに同じ所属から複数ペアが参加する場合のみ、そのクラス内での強さ順（1番手、2番手…）を入力してください。予選リーグのグループ分けの際に、同じ所属同士が同じグループにならないよう配慮します。</p>
          </div>

          <div>
            <label className="block text-sm font-bold text-gray-700 mb-2">参加区分 (1組あたりの料金) <span className="text-red-500">*</span></label>
            <div className="flex flex-wrap gap-6 p-3 border rounded bg-white">
              {Object.keys(config.fees).map(feeType => (
                <label key={`fee-${feeType}`} className="flex items-center gap-2 cursor-pointer font-bold text-gray-800">
                  <input 
                    type="radio" 
                    name="feeCategory" 
                    value={feeType} 
                    checked={(entryForm.feeCategory || entryForm.p1Fee || '一般') === feeType} 
                    onChange={e => setEntryForm({...entryForm, feeCategory: e.target.value})} 
                  />
                  <span>{feeType} ({config.fees[feeType].toLocaleString()}円/組)</span>
                </label>
              ))}
            </div>
            <p className="text-xs text-gray-500 mt-1">※ペアのどちらか1人でも一般が含まれる場合は「一般」を選択してください。ただし、大人と中学生までの親子ペアは「親子ペア(大人＋中学生まで)」を選択してください。</p>
          </div>
        </div>

        <div>
           <label className="block text-sm font-bold text-gray-700 mb-1">代表者連絡先（携帯番号） <span className="text-red-500">*</span></label>
           <input type="tel" placeholder="090-XXXX-XXXX" className="w-full p-2 border rounded" required value={entryForm.contact}
             // 全角入力の変換中に書き換えると、文字が消えたり重複したりするため、変換が終わってから整える
             onChange={e => { const typed = e.target.value; const isComposing = e.nativeEvent.isComposing; setEntryForm(prev => ({ ...prev, contact: isComposing ? typed : formatPhoneNumber(typed) })); }}
             onCompositionEnd={e => { const typed = e.target.value; setEntryForm(prev => ({ ...prev, contact: formatPhoneNumber(typed) })); }}
             onBlur={e => { const typed = e.target.value; setEntryForm(prev => ({ ...prev, contact: formatPhoneNumber(typed) })); }}
           />
           <p className="text-xs text-gray-500 mt-1">※「-」の入力は不要です。数字だけ入力すると自動的にハイフンが入ります。</p>
        </div>
        <div className="grid grid-cols-2 gap-4 border p-4 rounded bg-blue-50">
           <div className="col-span-2 font-bold text-blue-800">選手 1</div>
           <input type="text" placeholder="姓" className="p-2 border rounded" required value={entryForm.p1LastName} onChange={e => setEntryForm({...entryForm, p1LastName: e.target.value})} onCompositionUpdate={makeFuriganaAutofillHandler('p1LastName', 'p1LastFurigana')} onCompositionEnd={makeFuriganaAutofillHandler('p1LastName', 'p1LastFurigana')} />
           <input type="text" placeholder="名" className="p-2 border rounded" required value={entryForm.p1FirstName} onChange={e => setEntryForm({...entryForm, p1FirstName: e.target.value})} onCompositionUpdate={makeFuriganaAutofillHandler('p1FirstName', 'p1FirstFurigana')} onCompositionEnd={makeFuriganaAutofillHandler('p1FirstName', 'p1FirstFurigana')} />
           <input type="text" placeholder="ふりがな（せい）" className="p-2 border rounded text-sm" required value={entryForm.p1LastFurigana} onChange={e => { furiganaDirtyRef.current.p1LastName = true; setEntryForm({...entryForm, p1LastFurigana: e.target.value}); }} />
           <input type="text" placeholder="ふりがな（めい）" className="p-2 border rounded text-sm" required value={entryForm.p1FirstFurigana} onChange={e => { furiganaDirtyRef.current.p1FirstName = true; setEntryForm({...entryForm, p1FirstFurigana: e.target.value}); }} />
        </div>
        <div className="grid grid-cols-2 gap-4 border p-4 rounded bg-green-50">
           <div className="col-span-2 font-bold text-green-800">選手 2</div>
           <input type="text" placeholder="姓" className="p-2 border rounded" required value={entryForm.p2LastName} onChange={e => setEntryForm({...entryForm, p2LastName: e.target.value})} onCompositionUpdate={makeFuriganaAutofillHandler('p2LastName', 'p2LastFurigana')} onCompositionEnd={makeFuriganaAutofillHandler('p2LastName', 'p2LastFurigana')} />
           <input type="text" placeholder="名" className="p-2 border rounded" required value={entryForm.p2FirstName} onChange={e => setEntryForm({...entryForm, p2FirstName: e.target.value})} onCompositionUpdate={makeFuriganaAutofillHandler('p2FirstName', 'p2FirstFurigana')} onCompositionEnd={makeFuriganaAutofillHandler('p2FirstName', 'p2FirstFurigana')} />
           <input type="text" placeholder="ふりがな（せい）" className="p-2 border rounded text-sm" required value={entryForm.p2LastFurigana} onChange={e => { furiganaDirtyRef.current.p2LastName = true; setEntryForm({...entryForm, p2LastFurigana: e.target.value}); }} />
           <input type="text" placeholder="ふりがな（めい）" className="p-2 border rounded text-sm" required value={entryForm.p2FirstFurigana} onChange={e => { furiganaDirtyRef.current.p2FirstName = true; setEntryForm({...entryForm, p2FirstFurigana: e.target.value}); }} />
        </div>

        <div>
           <label className="block text-sm font-bold text-gray-700 mb-1">メールアドレス（任意）</label>
           <input type="email" placeholder="example@example.com" className="w-full p-2 border rounded" value={entryForm.email} onChange={e => setEntryForm({...entryForm, email: e.target.value})} />
        </div>

        <div className="flex flex-col gap-3">
          <button type="submit" disabled={!editMode && isEntrySubmitting} className="w-full bg-orange-500 text-white font-bold py-4 rounded-lg shadow-lg text-lg hover:bg-orange-600 transition-colors disabled:bg-gray-400 disabled:cursor-wait">
            {editMode ? '変更を保存する' : isEntrySubmitting ? '送信中です…' : 'エントリーを確定する'}
          </button>
          {editMode && (
            <button 
              type="button" 
              onClick={() => handleDeleteSelfEntry(currentEditId, entryForm.p1Name)}
              className="w-full bg-red-100 hover:bg-red-200 text-red-700 font-bold py-3 rounded-lg border border-red-300 transition-colors"
            >
              このエントリーを取り消す（削除）
            </button>
          )}
        </div>
      </form>
    </div>
  );

  const entrySearchHasQuery = entrySearchName.trim() !== '' || entrySearchClub.trim() !== '';
  // 姓と名の間に空白を入れて入力しても見つかるよう、空白と全角・半角、大文字・小文字の違いを無視する
  const normalizeSearchText = (text) => String(text || '').normalize('NFKC').replace(/\s+/g, '').toLowerCase();
  const entrySearchResults = entrySearchHasQuery ? entries.filter(ent => {
    const nameQ = normalizeSearchText(entrySearchName);
    const clubQ = normalizeSearchText(entrySearchClub);
    const nameMatch = !nameQ || [ent.p1Name, ent.p2Name].map(normalizeSearchText).join('').includes(nameQ);
    const clubMatch = !clubQ || normalizeSearchText(ent.club).includes(clubQ);
    return nameMatch && clubMatch;
  }) : [];

  const viewEntrySearch = (
    <div className="max-w-2xl mx-auto bg-white p-6 md:p-8 rounded-xl shadow-md border-t-4 border-[#2c5f4e] animate-fade-in">
      <div className="flex justify-between items-center mb-6">
        <h2 className="text-2xl font-bold">エントリー確認</h2>
        <button onClick={() => setCurrentTab('home')} className="text-sm text-gray-500 hover:text-gray-800">トップへ戻る</button>
      </div>
      <p className="text-sm text-gray-600 mb-4">お名前または所属クラブ名の一部を入力して検索できます（部分一致）。ご自身のエントリーが正しく登録されているかご確認いただけます。</p>
      <p className="text-xs text-gray-500 mb-4">※プライバシー保護のため、検索結果のお名前は、名（下の名前）の先頭の1文字を「○」で伏せて表示します（例：山田太郎さん→山田○郎）。</p>
      <div className="grid grid-cols-1 md:grid-cols-2 gap-3 mb-6">
        <div>
          <label className="block text-sm font-bold text-gray-700 mb-1">お名前（一部でも可）</label>
          <input type="text" className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={entrySearchName} onChange={e => setEntrySearchName(e.target.value)} placeholder="例: 山田" />
        </div>
        <div>
          <label className="block text-sm font-bold text-gray-700 mb-1">所属クラブ名（一部でも可）</label>
          <input type="text" className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={entrySearchClub} onChange={e => setEntrySearchClub(e.target.value)} placeholder="例: 紀北" />
        </div>
      </div>
      {entrySearchHasQuery && (
        entrySearchResults.length > 0 ? (
          <div className="border rounded-lg overflow-x-auto">
            <table className="w-full text-sm text-left whitespace-nowrap">
              <thead className="bg-gray-100 border-b">
                <tr className="text-gray-500 font-bold">
                  <th className="p-3">受付ID</th>
                  <th className="p-3">クラス</th>
                  <th className="p-3">ペア</th>
                  <th className="p-3">所属クラブ</th>
                  <th className="p-3">受付状態</th>
                </tr>
              </thead>
              <tbody>
                {entrySearchResults.map(ent => (
                  <tr key={ent.id} className="border-b last:border-b-0">
                    <td className="p-3 font-mono font-bold text-[#2c5f4e]">{ent.id}</td>
                    <td className="p-3">{ent.cls}</td>
                    <td className="p-3 font-bold">{maskNameForPublic(ent.p1LastName, ent.p1FirstName, ent.p1Name)}・{maskNameForPublic(ent.p2LastName, ent.p2FirstName, ent.p2Name)}</td>
                    <td className="p-3">{ent.club || '-'}</td>
                    <td className="p-3">{ent.checkedIn ? <span className="text-green-700 font-bold">受付済</span> : <span className="text-gray-400">未受付</span>}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        ) : (
          <div className="text-center text-gray-400 py-10 border rounded-lg">該当するエントリーが見つかりませんでした。</div>
        )
      )}
    </div>
  );

  const viewEditLogin = (
    <div className="max-w-md mx-auto bg-white p-8 rounded-xl shadow-md border-t-4 border-blue-500">
      <h2 className="text-2xl font-bold mb-6 text-center">登録内容の修正・取消</h2>
      <form onSubmit={handleEditLogin} className="space-y-4">
        <input type="text" placeholder="受付ID (0001)" className="w-full p-3 border rounded bg-gray-50" required value={editLogin.id} onChange={e => setEditLogin({...editLogin, id: e.target.value})} />
        <input 
          type="password" 
          inputMode="numeric"
          placeholder="パスワード（数字4桁）" 
          className="w-full p-3 border rounded bg-gray-50" 
          required 
          value={editLogin.password} 
          onChange={e => setEditLogin({...editLogin, password: e.target.value.normalize('NFKC').replace(/\D/g, '').slice(0, 4)})} 
        />
        <button type="submit" className="w-full bg-blue-600 text-white font-bold py-3 rounded-lg shadow mt-4">ログイン</button>
        <button type="button" onClick={() => setCurrentTab('home')} className="w-full text-gray-500 hover:text-gray-800 font-bold py-2">キャンセル</button>
      </form>
    </div>
  );

  const handleViewerPasswordSubmit = async (e) => {
    e.preventDefault();
    if (!viewerPasswordInput.trim()) return;
    const ok = await checkDashboardAccess(viewerPasswordInput);
    if (ok === false) setViewerPasswordError('パスワードが違います。');
  };

  const viewDashboardLock = (
    <div className="max-w-md mx-auto bg-white p-8 rounded-xl shadow-md border-t-4 border-blue-600">
      <h2 className="text-2xl font-bold mb-2 text-center">当日の進行状況・対戦表</h2>
      <p className="text-sm text-gray-600 mb-6 text-center leading-relaxed">この画面を見るには、パスワードが必要です。事務局からお知らせするパスワードを入力してください。</p>
      <form onSubmit={handleViewerPasswordSubmit} className="space-y-4">
        <input
          type="password"
          autoComplete="off"
          placeholder="パスワード"
          className="w-full p-3 border rounded bg-gray-50"
          value={viewerPasswordInput}
          onChange={e => { setViewerPasswordInput(e.target.value); setViewerPasswordError(''); }}
          autoFocus
        />
        {viewerPasswordError && <p className="text-sm text-red-600 font-bold text-center">{viewerPasswordError}</p>}
        <button type="submit" className="w-full bg-blue-600 text-white font-bold py-3 rounded-lg shadow">表示する</button>
        <button type="button" onClick={() => setCurrentTab('home')} className="w-full text-gray-500 hover:text-gray-800 font-bold py-2">トップへ戻る</button>
      </form>
    </div>
  );

  const viewAdminLogin = (
    <div className="max-w-md mx-auto bg-white p-8 rounded-xl shadow-md border-t-4 border-gray-800">
      <h2 className="text-xl font-bold mb-6 text-center">管理者ログイン</h2>
      <form onSubmit={handleAdminLogin} className="space-y-4">
        <input 
          type="password" 
          placeholder="パスワードを入力" 
          className="w-full p-3 border rounded" 
          required 
          value={adminPassword} 
          onChange={e => setAdminPassword(e.target.value)} 
        />
        <button type="submit" className="w-full bg-gray-800 text-white font-bold py-3 rounded-lg">ログイン</button>
      </form>
    </div>
  );

  const viewAdmin = (
    <div className="max-w-6xl mx-auto bg-white rounded-xl shadow-md border overflow-clip">
      <div className="flex bg-gray-800 text-white p-4 justify-between">
         <h2 className="text-xl font-bold flex items-center gap-2"><IconSettings /> 管理システム</h2>
         <button onClick={handleAdminLogout} className="text-sm bg-gray-700 px-3 py-1 rounded">ログアウト</button>
      </div>
      <div className="flex flex-col md:flex-row">
        <div className="w-full md:w-48 bg-gray-50 border-b md:border-b-0 md:border-r p-2 md:p-4 flex flex-row md:flex-col gap-2 overflow-x-auto md:overflow-visible">
           <button onClick={() => setAdminTab('settings')} className={`p-2 text-left rounded font-bold whitespace-nowrap shrink-0 ${adminTab === 'settings' ? 'bg-[#2c5f4e] text-white' : 'hover:bg-gray-200'}`}>マスタ設定</button>
           <button onClick={() => setAdminTab('entries')} className={`p-2 text-left rounded font-bold whitespace-nowrap shrink-0 ${adminTab === 'entries' ? 'bg-[#2c5f4e] text-white' : 'hover:bg-gray-200'}`}>エントリー管理</button>
           <button onClick={() => setAdminTab('reception')} className={`p-2 text-left rounded font-bold whitespace-nowrap shrink-0 ${adminTab === 'reception' ? 'bg-[#2c5f4e] text-white' : 'hover:bg-gray-200'}`}>受付処理</button>
           <button onClick={() => setAdminTab('draw')} className={`p-2 text-left rounded font-bold whitespace-nowrap shrink-0 ${adminTab === 'draw' ? 'bg-[#2c5f4e] text-white' : 'hover:bg-gray-200'}`}>ドロー編成</button>
           <button onClick={() => setAdminTab('simulation')} className={`p-2 text-left rounded font-bold whitespace-nowrap shrink-0 ${adminTab === 'simulation' ? 'bg-[#2c5f4e] text-white' : 'hover:bg-gray-200'}`}>シミュレーション</button>
           <button onClick={() => setAdminTab('matches')} className={`p-2 text-left rounded font-bold whitespace-nowrap shrink-0 ${adminTab === 'matches' ? 'bg-[#2c5f4e] text-white' : 'hover:bg-gray-200'}`}>コート進行・スコア</button>
           <button onClick={() => setAdminTab('results')} className={`p-2 text-left rounded font-bold whitespace-nowrap shrink-0 ${adminTab === 'results' ? 'bg-[#2c5f4e] text-white' : 'hover:bg-gray-200'}`}>試合結果明細</button>
           <button onClick={() => setAdminTab('resultsPdf')} className={`p-2 text-left rounded font-bold whitespace-nowrap shrink-0 ${adminTab === 'resultsPdf' ? 'bg-[#2c5f4e] text-white' : 'hover:bg-gray-200'}`}>結果PDF</button>
           <button onClick={() => setAdminTab('certificates')} className={`p-2 text-left rounded font-bold whitespace-nowrap shrink-0 ${adminTab === 'certificates' ? 'bg-[#2c5f4e] text-white' : 'hover:bg-gray-200'}`}>表彰状</button>
           <button onClick={() => setAdminTab('data')} className={`p-2 text-left rounded font-bold whitespace-nowrap shrink-0 ${adminTab === 'data' ? 'bg-[#2c5f4e] text-white' : 'hover:bg-gray-200'}`}>データ管理</button>
           <button onClick={() => setAdminTab('manual')} className={`p-2 text-left rounded font-bold whitespace-nowrap shrink-0 ${adminTab === 'manual' ? 'bg-[#2c5f4e] text-white' : 'hover:bg-gray-200'}`}>マニュアル</button>
        </div>
        <div className="flex-1 p-6 bg-gray-50/50 min-w-0">
          
          {/* この中のconfig・setConfigは、保存済みの設定ではなく、編集中の値（settingsDraft） */}
          {adminTab === 'settings' && ((config, setConfig) => (
            <div className="space-y-6">
              <h3 className="text-xl font-bold border-b pb-2 flex items-center justify-between gap-2">
                 <span className="flex items-center gap-2"><IconSettings /> 大会マスタ設定</span>
                 <button onClick={() => handleSaveSettings()} className="px-5 py-2 bg-[#2c5f4e] hover:bg-[#1f4236] text-white font-bold rounded shadow flex items-center gap-2 text-sm">
                    <IconCheckCircle /> 設定を保存
                 </button>
              </h3>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                <div className="md:col-span-2">
                  <label className="block font-bold text-sm mb-1 text-gray-700">お知らせ（トップ画面のタイトル下に表示）</label>
                  <textarea className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none h-20" value={config.announcement} onChange={e=>setConfig({...config, announcement: e.target.value})} placeholder="例: 荒天時は当日朝7時までにホームページで開催可否をお知らせします。" />
                  <p className="text-xs text-gray-500 mt-1">※空欄の場合は表示されません。</p>
                </div>
                <div className="md:col-span-2"><label className="block font-bold text-sm mb-1 text-gray-700">大会名</label><input type="text" className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={config.title} onChange={e=>setConfig({...config, title: e.target.value})} /></div>
                <div>
                  <label className="block font-bold text-sm mb-1 text-gray-700">開催日</label>
                  <DateDraftInput
                    className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none"
                    value={dateToInputValue(parseJapaneseFullDate(config.date))}
                    onCommit={v => setConfig(prev => ({ ...prev, date: formatJapaneseFullDate(inputValueToDate(v)) }))}
                  />
                  {config.date && <p className="text-xs text-gray-400 mt-1">表示: {config.date}</p>}
                </div>
                <div><label className="block font-bold text-sm mb-1 text-gray-700">会場</label><input type="text" className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={config.venue} onChange={e=>setConfig({...config, venue: e.target.value})} /></div>
                <div>
                  <label className="block font-bold text-sm mb-1 text-gray-700">エントリー受付開始日</label>
                  <DateDraftInput
                    className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none"
                    value={dateToInputValue(getEntryPeriod(config).start)}
                    onCommit={v => setConfig(prev => ({ ...prev, entryStartDate: formatJapaneseFullDate(inputValueToDate(v)) }))}
                  />
                  {config.entryStartDate && <p className="text-xs text-gray-400 mt-1">表示: {formatPeriodDate(config.entryStartDate, config)}</p>}
                  <p className="text-xs text-gray-500 mt-1">※未設定の場合、開始日の制限はかけません。</p>
                </div>
                <div>
                  <label className="block font-bold text-sm mb-1 text-gray-700">申込締切</label>
                  <DateDraftInput
                    className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none"
                    value={dateToInputValue(getEntryPeriod(config).deadline)}
                    onCommit={v => setConfig(prev => ({ ...prev, deadline: formatJapaneseFullDate(inputValueToDate(v)) }))}
                  />
                  {config.deadline && <p className="text-xs text-gray-400 mt-1">表示: {formatPeriodDate(config.deadline, config)}</p>}
                </div>
                {getEntryPeriodWarnings(config).length > 0 && (
                  <div className="md:col-span-2 bg-amber-50 border border-amber-300 rounded p-3 text-xs text-amber-800 font-bold space-y-1">
                    {getEntryPeriodWarnings(config).map((w, i) => <div key={i}>⚠️ {w}</div>)}
                  </div>
                )}
                <div><label className="block font-bold text-sm mb-1 text-gray-700">コート数（面）</label><input type="number" min="1" className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={config.courts} onChange={e=>setConfig({...config, courts: parseInt(e.target.value) || 1})} onFocus={e=>e.target.select()} /></div>
                <div><label className="block font-bold text-sm mb-1 text-gray-700">開館時間</label><input type="time" className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={formatHHMM(config.timeOpen)} onChange={e=>setConfig({...config, timeOpen: e.target.value})} /></div>
                <div><label className="block font-bold text-sm mb-1 text-gray-700">受付開始</label><input type="time" className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={formatHHMM(config.timeReception)} onChange={e=>setConfig({...config, timeReception: e.target.value})} /></div>
                <div><label className="block font-bold text-sm mb-1 text-gray-700">試合開始</label><input type="time" className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={formatHHMM(config.timeStart)} onChange={e=>setConfig({...config, timeStart: e.target.value})} /></div>
                
                <div className="md:col-span-2 border-t pt-4">
                  <h4 className="font-bold text-md text-[#2c5f4e] mb-3">トーナメント・シミュレーション設定</h4>
                </div>

                <div className="md:col-span-2 space-y-2">
                  <label className="block font-bold text-sm text-gray-700">決勝トーナメント進出条件（部ごと）</label>
                  {config.classes.map(cls => {
                    const cond = advancementOf(config, cls);
                    const isLocked = !!getStartedTournamentMatch(cls);
                    return (
                      <div key={`adv-${cls}`} className="flex items-center gap-2 flex-wrap">
                        <span className="w-full sm:w-48 font-bold text-gray-700">{cls}</span>
                        <select
                          className="flex-1 min-w-[16rem] p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none disabled:bg-gray-100 disabled:text-gray-500"
                          value={cond}
                          disabled={isLocked}
                          onChange={e => setConfig({ ...config, advancementByClass: { ...(config.advancementByClass || {}), [cls]: e.target.value } })}
                        >
                          {ADVANCEMENT_OPTIONS.map(o => <option key={o.value} value={o.value}>{o.label}</option>)}
                        </select>
                        {isLocked && <span className="text-xs text-red-600 font-bold">🔒 決勝トーナメントが始まっているため変更できません</span>}
                      </div>
                    );
                  })}
                  <p className="text-xs text-gray-500">※「3位まで進出」は、進出組数（グループ数×3）が16組以内のとき（5グループまで）に使えます。16組を超える部は、決勝トーナメントを自動で配置できません。保存は、画面上部の「設定を保存」で行います。</p>
                </div>

                <div>
                  <label className="block font-bold text-sm mb-1 text-gray-700">1ゲームの平均所要時間 (分)</label>
                  <input type="number" min="1" className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={config.avgGameDuration} onChange={e=>setConfig({...config, avgGameDuration: parseInt(e.target.value) || 15})} onFocus={e=>e.target.select()} placeholder="例: 12" />
                  <p className="text-xs text-gray-500 mt-1">シミュレーションでは、試合ルールのゲーム数をかけて、1試合の時間にします（1ゲームのみ＝1、2セット先取＝2.5（2〜3ゲームの平均）、3ゲーム＝3）。</p>
                </div>

                <div>
                  <label className="block font-bold text-sm mb-1 text-gray-700">昼休み（任意）</label>
                  <div className="flex items-center gap-2">
                    <input type="time" className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={config.lunchBreakStart || ''} onChange={e=>setConfig({...config, lunchBreakStart: e.target.value})} />
                    <span className="text-gray-500">〜</span>
                    <input type="time" className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={config.lunchBreakEnd || ''} onChange={e=>setConfig({...config, lunchBreakEnd: e.target.value})} />
                  </div>
                  <p className="text-xs text-gray-500 mt-1">※設定すると、終了予定時刻の試算にこの時間帯の休憩を加味します。</p>
                </div>

                <div className="md:col-span-2">
                  <label className="block font-bold text-sm mb-1 text-gray-700">出場クラス</label>
                  <div className="space-y-2">
                    {classRows.map((row, idx) => (
                      <div key={idx} className="flex items-center gap-2">
                        <input
                          type="text"
                          className="w-32 p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none"
                          value={row.base}
                          onChange={e => updateClassRow(idx, 'base', e.target.value)}
                          placeholder="例: 1部"
                        />
                        <select
                          className="p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none"
                          value={row.type}
                          onChange={e => updateClassRow(idx, 'type', e.target.value)}
                        >
                          <option value="ダブルス">ダブルス</option>
                          <option value="シングルス">シングルス</option>
                        </select>
                        <span className="text-sm text-gray-500">→ {row.base.trim()}{row.type}</span>
                        <button
                          type="button"
                          onClick={() => removeClassRow(idx)}
                          className="ml-auto text-red-600 hover:text-red-800 p-1"
                          title="このクラスを削除"
                        >
                          <IconTrash />
                        </button>
                      </div>
                    ))}
                  </div>
                  <button
                    type="button"
                    onClick={addClassRow}
                    className="mt-2 flex items-center gap-1 text-sm font-bold text-[#2c5f4e] hover:text-[#1f4236]"
                  >
                    <IconPlus /> クラスを追加
                  </button>
                </div>

                <div className="md:col-span-2 border-t pt-4">
                  <div className="flex items-center justify-between flex-wrap gap-2 mb-1">
                    <label className="block font-bold text-sm text-gray-700">クラス別メインコート（原則の担当コート）</label>
                    <button
                      type="button"
                      onClick={autoAssignMainCourts}
                      className="text-xs bg-gray-700 hover:bg-gray-800 text-white font-bold px-2.5 py-1.5 rounded shadow-xs whitespace-nowrap"
                    >
                      組数に比例して自動配分
                    </button>
                  </div>
                  <p className="text-xs text-gray-500 mb-2">クラスごとに「原則使用するコート」を指定すると、コート進行画面でクラスごとに色分け表示されます。強制ではないため、空いていれば他クラスのコートも利用できます。</p>
                  <div className="overflow-x-auto border rounded-lg">
                    <table className="text-sm w-full">
                      <thead>
                        <tr className="bg-gray-50">
                          <th className="text-left p-2 font-bold text-gray-600 whitespace-nowrap">クラス</th>
                          {Array.from({ length: config.courts }, (_, i) => i + 1).map(courtNum => (
                            <th key={courtNum} className="p-2 font-bold text-gray-600 text-center whitespace-nowrap">第{courtNum}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {config.classes.map(cls => {
                          const color = getClassCourtColor(config.classes, cls);
                          return (
                            <tr key={cls} className="border-t">
                              <td className={`p-2 font-bold whitespace-nowrap ${color.text}`}>
                                <span className={`inline-block w-2.5 h-2.5 rounded-full mr-1.5 align-middle ${color.bg}`}></span>
                                {cls}
                              </td>
                              {Array.from({ length: config.courts }, (_, i) => i + 1).map(courtNum => {
                                const checked = (config.mainCourts?.[cls] || []).includes(courtNum);
                                const ownerCls = config.classes.find(c => c !== cls && (config.mainCourts?.[c] || []).includes(courtNum));
                                return (
                                  <td key={courtNum} className="p-2 text-center">
                                    <input
                                      type="checkbox"
                                      className={`w-4 h-4 cursor-pointer ${color.text}`}
                                      style={{ accentColor: 'currentColor' }}
                                      checked={checked}
                                      onChange={() => toggleMainCourt(cls, courtNum)}
                                      title={ownerCls ? `現在は${ownerCls}のメインコートです（チェックすると付け替わります）` : ''}
                                    />
                                  </td>
                                );
                              })}
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>

                <div className="md:col-span-2 space-y-2">
                  <label className="block font-bold text-sm text-gray-700">参加費の区分（円/組）</label>
                  {Object.entries(config.fees).map(([feeName, feePrice]) => {
                    const isFixedFee = FIXED_FEE_CATEGORIES.includes(feeName);
                    const usedCount = entries.filter(ent => (ent.feeCategory || ent.p1Fee || '一般') === feeName).length;
                    return (
                      <div key={feeName} className="flex items-center gap-2 flex-wrap">
                        <span className="w-full sm:w-64 font-bold text-gray-700">{feeName}</span>
                        <input type="number" min="0" className="w-32 p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={feePrice} onChange={e => setConfig({ ...config, fees: { ...config.fees, [feeName]: parseInt(e.target.value) || 0 } })} onFocus={e => e.target.select()} />
                        <span className="text-sm text-gray-600">円</span>
                        {isFixedFee ? (
                          <span className="text-xs text-gray-400">標準の区分（名前の変更・削除はできません）</span>
                        ) : usedCount > 0 ? (
                          <span className="text-xs text-gray-500">登録済み{usedCount}組が使っているため、削除できません</span>
                        ) : (
                          <button
                            type="button"
                            onClick={() => { const next = { ...config.fees }; delete next[feeName]; setConfig({ ...config, fees: next }); }}
                            className="text-xs bg-red-50 hover:bg-red-100 text-red-600 font-bold px-2.5 py-1 rounded border border-red-200"
                          >
                            削除
                          </button>
                        )}
                      </div>
                    );
                  })}
                  <div className="flex items-center gap-2 flex-wrap pt-1">
                    <input type="text" maxLength={30} placeholder="区分名（例：親子ペア（大人＋中学生まで））" className="w-full sm:w-64 p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={newFeeName} onChange={e => setNewFeeName(e.target.value)} />
                    <input type="number" min="0" placeholder="金額" className="w-32 p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={newFeePrice} onChange={e => setNewFeePrice(e.target.value)} />
                    <span className="text-sm text-gray-600">円</span>
                    <button
                      type="button"
                      onClick={() => {
                        const name = newFeeName.trim();
                        const price = parseInt(newFeePrice, 10);
                        if (!name) { setDialog({ title: "区分を追加できません", message: "区分名を入力してください。", onClose: () => setDialog(null) }); return; }
                        if (Object.prototype.hasOwnProperty.call(config.fees, name)) { setDialog({ title: "区分を追加できません", message: "同じ名前の区分が既にあります。", onClose: () => setDialog(null) }); return; }
                        if (isNaN(price) || price < 0) { setDialog({ title: "区分を追加できません", message: "金額を0以上の数字で入力してください。", onClose: () => setDialog(null) }); return; }
                        setConfig({ ...config, fees: { ...config.fees, [name]: price } });
                        setNewFeeName('');
                        setNewFeePrice('');
                      }}
                      className="bg-[#2c5f4e] hover:bg-[#1f4236] text-white font-bold px-4 py-2 rounded shadow-sm"
                    >
                      区分を追加
                    </button>
                  </div>
                  <p className="text-xs text-gray-500">※追加・変更したあと、画面上部の「設定を保存」で反映されます。区分はペア単位で1つ選びます（エントリー登録・修正の画面と、受付処理の参加費の合計にも反映されます）。</p>
                </div>
                <div className="md:col-span-2"><label className="block font-bold text-sm mb-1 text-gray-700">注意事項</label><textarea className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none h-24" value={config.notes} onChange={e=>setConfig({...config, notes: e.target.value})} /></div>
              </div>

              <div className="border-t pt-4 mt-2">
                <h4 className="font-bold text-lg text-gray-800 mb-1">管理者パスワードの変更</h4>
                <p className="text-xs text-gray-500 mb-3">変更後のパスワードは暗号化（ソルト付きハッシュ）して保存され、パスワード自体は保存されません。{ADMIN_PASSWORD_MIN_LENGTH}文字以上で設定してください。「設定を保存」ボタンとは別に、このボタンで即時に変更されます。</p>
                <div className="grid grid-cols-1 md:grid-cols-3 gap-3 max-w-3xl">
                  <input type="password" autoComplete="current-password" className="p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" placeholder="現在のパスワード" value={pwChangeForm.current} onChange={e => setPwChangeForm({ ...pwChangeForm, current: e.target.value })} />
                  <input type="password" autoComplete="new-password" className="p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" placeholder="新しいパスワード" value={pwChangeForm.next} onChange={e => setPwChangeForm({ ...pwChangeForm, next: e.target.value })} />
                  <input type="password" autoComplete="new-password" className="p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" placeholder="新しいパスワード（確認）" value={pwChangeForm.confirm} onChange={e => setPwChangeForm({ ...pwChangeForm, confirm: e.target.value })} />
                </div>
                <button
                  type="button"
                  onClick={handleChangeAdminPassword}
                  disabled={!pwChangeForm.current || !pwChangeForm.next || !pwChangeForm.confirm}
                  className={`mt-3 font-bold px-5 py-2 rounded shadow-sm ${(!pwChangeForm.current || !pwChangeForm.next || !pwChangeForm.confirm) ? 'bg-gray-200 text-gray-400 cursor-not-allowed' : 'bg-[#2c5f4e] hover:bg-[#1f4236] text-white'}`}
                >
                  パスワードを変更
                </button>
              </div>

              <div className="border-t pt-4 mt-2">
                <h4 className="font-bold text-lg text-gray-800 mb-1">試合ルール設定</h4>
                <p className="text-xs text-gray-500 mb-3">クラス×予選/決勝ごとに、ゲーム数・ゲーム別の点数／MAX点数／デュース有無を設定します。対戦カード生成の時点のルールが各試合に記録されるため、生成後にここを変更しても既存の試合には影響しません。</p>
                <div className="space-y-4">
                  {config.classes.map(cls => (
                    <div key={cls} className="border rounded-lg p-3 bg-gray-50">
                      <div className="font-bold text-sm text-[#2c5f4e] mb-2">{cls}</div>
                      <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                        {['league', 'tournament'].map(matchType => {
                          const rule = getMatchRule(cls, matchType, config);
                          const gamesToWin = rule.gamesToWin;
                          const maxGames = gamesToWin * 2 - 1;
                          const forceAllGames = !!rule.forceAllGames;
                          const formatValue = gamesToWin <= 1 ? '1' : (forceAllGames ? '3f' : '2');
                          return (
                            <div key={matchType} className="bg-white border rounded p-3">
                              <div className="flex items-center justify-between mb-2">
                                <span className="font-bold text-xs text-gray-600">{matchType === 'league' ? '予選' : '決勝'}</span>
                                <select
                                  className="text-xs border rounded p-1"
                                  value={formatValue}
                                  onChange={e => setMatchRuleFormat(cls, matchType, e.target.value)}
                                >
                                  <option value="1">1ゲームのみ</option>
                                  <option value="2">2セット先取</option>
                                  <option value="3f">3ゲーム（先取なし・全消化）</option>
                                </select>
                              </div>
                              <div className="space-y-1.5">
                                {Array.from({ length: maxGames }).map((_, i) => {
                                  const g = rule.games[i] || rule.games[rule.games.length - 1];
                                  return (
                                    <div key={i} className="flex flex-wrap items-center gap-1.5 text-xs">
                                      <span className="w-12 shrink-0 text-gray-500">第{i + 1}G</span>
                                      <NumberDraftInput
                                        className="w-14 border rounded p-1"
                                        value={g.points}
                                        isValid={() => true}
                                        onCommit={n => updateMatchRuleGame(cls, matchType, i, { points: n })}
                                      />
                                      <span className="text-gray-400">点／MAX</span>
                                      <NumberDraftInput
                                        className="w-14 border rounded p-1"
                                        value={g.maxPoints}
                                        isValid={n => n >= g.points}
                                        onCommit={n => updateMatchRuleGame(cls, matchType, i, { maxPoints: n })}
                                      />
                                      <label className="flex items-center gap-1 ml-1 whitespace-nowrap">
                                        <input
                                          type="checkbox"
                                          checked={!!g.deuce}
                                          onChange={e => updateMatchRuleGame(cls, matchType, i, { deuce: e.target.checked })}
                                        />
                                        <span className="text-gray-500">デュース</span>
                                      </label>
                                    </div>
                                  );
                                })}
                              </div>
                              <p className="text-[10px] text-gray-400 mt-2 whitespace-pre-line border-t pt-1.5">{getParticipantAnnouncement({ gamesToWin, forceAllGames, games: rule.games.slice(0, maxGames) })}</p>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              <div className="border-t pt-4 mt-2">
                <label className="block font-bold text-sm mb-1 text-gray-700">問い合わせ先電話番号（トップ画面の日付の右に表示）</label>
                <input type="tel" className="w-full max-w-xs p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={config.contactPhone} onChange={e=>setConfig({...config, contactPhone: e.target.value})} placeholder="例: 0597-XX-XXXX" />
                <p className="text-xs text-gray-500 mt-1">※空欄の場合は表示されません。</p>
              </div>

              <div className="border-t pt-4 mt-2">
                <h4 className="font-bold text-lg text-gray-800 mb-3">表彰状設定</h4>
                <div className="mb-4">
                  <label className="block font-bold text-sm mb-1 text-gray-700">デザイン</label>
                  <select
                    className="w-full md:w-auto p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none"
                    value={config.certTemplate || 'simple'}
                    onChange={e => setConfig({...config, certTemplate: e.target.value})}
                  >
                    <option value="simple">シンプル（金の丸枠・A4横向き）</option>
                    <option value="badminton">バドミントン記念柄（鳳凰・花柄・A4縦向き）</option>
                  </select>
                </div>
                {config.certTemplate === 'badminton' && (
                  <div className="mb-4">
                    <label className="block font-bold text-sm mb-1 text-gray-700">書体（バドミントン記念柄）</label>
                    <select
                      className="w-full md:w-auto p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none"
                      value={config.certFont || 'gothic'}
                      onChange={e => setConfig({...config, certFont: e.target.value})}
                    >
                      <option value="gothic">ゴシック体（Noto Sans JP）</option>
                      <option value="mincho">明朝体（Noto Serif JP）</option>
                      <option value="brush">毛筆体（Yuji Syuku）</option>
                    </select>
                  </div>
                )}
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div>
                    <label className="block font-bold text-sm mb-1 text-gray-700">発行団体名</label>
                    <input type="text" className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={config.orgName} onChange={e=>setConfig({...config, orgName: e.target.value})} placeholder="例: 紀北町体育協会" />
                  </div>
                  <div>
                    <label className="block font-bold text-sm mb-1 text-gray-700">代表者名（「会長」欄に表示）</label>
                    <input type="text" className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={config.chiefName} onChange={e=>setConfig({...config, chiefName: e.target.value})} placeholder="例: ○○ ○○" />
                  </div>
                </div>
                <div className="mt-4">
                  <label className="block font-bold text-sm mb-1 text-gray-700">印鑑画像</label>
                  <div className="flex items-center gap-3">
                    {config.sealImageUrl && (
                      <img src={config.sealImageUrl} alt="印鑑プレビュー" className="w-16 h-16 rounded-full border object-contain bg-white" />
                    )}
                    <input
                      type="file" accept="image/*"
                      onChange={e => handleSealImageSelect(e.target.files && e.target.files[0])}
                      className="text-sm"
                    />
                    {config.sealImageUrl && (
                      <button onClick={() => setConfig({...config, sealImageUrl: ''})} className="text-xs bg-gray-200 hover:bg-gray-300 text-gray-700 font-bold px-2.5 py-1.5 rounded">
                        画像を削除
                      </button>
                    )}
                  </div>
                  <p className="text-xs text-gray-500 mt-1">画像を登録すると、表彰状の印鑑がこの画像に差し替わります。未登録の場合は、印鑑は何も印刷されません（印鑑を押す欄は空きます）。</p>
                </div>
                <p className="text-xs text-gray-500 mt-1">※「表彰状」画面で発行する各クラスの優勝・準優勝・3位の賞状に表示されます。</p>
              </div>

              <div className="border-t pt-4 mt-2">
                <label className="block font-bold text-sm mb-1 text-gray-700">協賛企業（カンマ `,` 区切り、トップ画面の下部に表示）</label>
                <input type="text" className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={sponsorsText} onChange={e=>{ setSponsorsText(e.target.value); setConfig({...config, sponsors: e.target.value.split(/[,、，]/).map(s=>s.trim()).filter(Boolean)}); }} placeholder="例: 株式会社〇〇, 〇〇商店, 〇〇クリニック" />
                <p className="text-xs text-gray-500 mt-1">※半角「,」の入力が難しい場合は、全角「、」「，」でも区切れます。空欄の場合は表示されません。</p>
              </div>

              <div className="border-t pt-4 mt-2">
                <h4 className="font-bold text-md text-[#2c5f4e] mb-1">進行状況・対戦表の閲覧パスワード</h4>
                <p className="text-xs text-gray-500 mb-3">トップ画面の「当日の進行状況・対戦表」を開くときに、入力を求めるパスワードです。参加者へは、会場などでお知らせください。未設定の間は、誰でも見られます。管理者ログイン中は、入力なしで見られます。「設定を保存」とは別に、ボタンを押した時点で、すぐ保存されます。</p>
                <div className="flex items-center gap-3 flex-wrap mb-2">
                  <span className="text-sm font-bold text-gray-700">現在：</span>
                  {viewerPasswordCurrent === null ? (
                    <span className="text-sm text-gray-400">（取得できません。データベースの準備が必要な場合があります）</span>
                  ) : viewerPasswordCurrent === '' ? (
                    <span className="text-sm font-bold text-amber-700 bg-amber-50 border border-amber-200 rounded px-2 py-0.5">未設定（誰でも閲覧できます）</span>
                  ) : (
                    <>
                      <span className="text-sm font-mono font-bold bg-gray-100 border rounded px-2 py-0.5">{viewerPasswordShown ? viewerPasswordCurrent : '●'.repeat(viewerPasswordCurrent.length)}</span>
                      <button type="button" onClick={() => setViewerPasswordShown(v => !v)} className="text-xs text-blue-600 hover:underline">{viewerPasswordShown ? '隠す' : '表示'}</button>
                    </>
                  )}
                </div>
                <div className="flex items-center gap-2 flex-wrap max-w-xl">
                  <input type="text" maxLength={30} placeholder={`新しいパスワード（${VIEWER_PASSWORD_MIN_LENGTH}文字以上）`} className="flex-1 min-w-[12rem] p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none" value={viewerPasswordNew} onChange={e => setViewerPasswordNew(e.target.value)} />
                  <button type="button" onClick={() => saveViewerPassword(viewerPasswordNew)} disabled={!viewerPasswordNew.trim()} className={`font-bold px-4 py-2 rounded shadow-sm ${viewerPasswordNew.trim() ? 'bg-[#2c5f4e] hover:bg-[#1f4236] text-white' : 'bg-gray-200 text-gray-400 cursor-not-allowed'}`}>パスワードを設定</button>
                  {viewerPasswordCurrent && (
                    <button type="button" onClick={() => setDialog({ title: "閲覧パスワードの解除", message: "パスワードを解除して、誰でも「当日の進行状況・対戦表」を見られる状態にします。よろしいですか？", confirmText: "解除する", confirmBg: "bg-red-600 hover:bg-red-700", onConfirm: () => { setDialog(null); saveViewerPassword(''); }, onClose: () => setDialog(null) })} className="text-sm bg-red-50 hover:bg-red-100 text-red-600 font-bold px-3 py-2 rounded border border-red-200">解除</button>
                  )}
                </div>
              </div>

              <div className="border-t pt-4 mt-2">
                <h4 className="font-bold text-md text-[#2c5f4e] mb-3">管理者ログイン設定</h4>
                <div className="max-w-sm">
                  <label className="block font-bold text-sm mb-1 text-gray-700">無操作時の自動ログオフまでの時間 (分)</label>
                  <label className="flex items-center gap-2 mb-2 text-sm font-bold text-gray-700 cursor-pointer">
                    <input type="checkbox" checked={config.adminIdleTimeoutMinutes === 0} onChange={e => setConfig({ ...config, adminIdleTimeoutMinutes: e.target.checked ? 0 : DEFAULT_ADMIN_IDLE_TIMEOUT_MINUTES })} />
                    ログオフしない（自動ログオフを行わない）
                  </label>
                  <input type="number" min="1" disabled={config.adminIdleTimeoutMinutes === 0} className="w-full p-2 border rounded focus:ring-2 focus:ring-[#2c5f4e] outline-none disabled:bg-gray-100 disabled:text-gray-400" value={config.adminIdleTimeoutMinutes === 0 ? '' : config.adminIdleTimeoutMinutes} onChange={e=>setConfig({...config, adminIdleTimeoutMinutes: parseInt(e.target.value) || DEFAULT_ADMIN_IDLE_TIMEOUT_MINUTES})} onFocus={e=>e.target.select()} placeholder="例: 10" />
                  <p className="text-xs text-gray-500 mt-1">※この時間、管理画面で操作がないと自動的にログオフされます。「ログオフしない」にすると、ログアウトするまで管理画面が開いたままになるため、端末の置き忘れ・放置にご注意ください。</p>
                </div>
              </div>
            </div>
          ))(settingsDraft, setSettingsDraft)}

          {adminTab === 'entries' && (
            <div>
              <div className="flex flex-wrap justify-between items-center gap-2 mb-4">
                 <h3 className="text-xl font-bold">エントリー管理</h3>
                 <div className="flex items-center gap-2">
                    <input
                      ref={entryImportFileInputRef}
                      type="file"
                      accept=".xlsx,.xls"
                      className="hidden"
                      onChange={(e) => {
                         const file = e.target.files[0];
                         if (file) handleImportEntriesFile(file);
                         e.target.value = '';
                      }}
                    />
                    <button
                      onClick={handleDownloadImportTemplate}
                      className="text-sm bg-white border border-gray-300 hover:bg-gray-50 text-gray-700 font-bold px-3 py-2 rounded shadow-xs"
                    >
                       📄 インポート用ひな形
                    </button>
                    <button
                      onClick={handleStartImport}
                      className="text-sm bg-white border border-gray-300 hover:bg-gray-50 text-gray-700 font-bold px-3 py-2 rounded shadow-xs"
                    >
                       📥 Excelインポート
                    </button>
                    <button
                      onClick={handleExportEntriesExcel}
                      className="text-sm bg-white border border-gray-300 hover:bg-gray-50 text-gray-700 font-bold px-3 py-2 rounded shadow-xs"
                    >
                       📤 Excelエクスポート
                    </button>
                 </div>
              </div>
              <div className="bg-white rounded border overflow-hidden">
                <table className="w-full text-sm text-left table-fixed">
                  <thead className="bg-gray-100 border-b">
                    <tr className="text-gray-500 font-bold">
                      <th className="p-3 w-16">ID</th>
                      <th className="p-3 w-20">パスワード</th>
                      <th className="p-3 w-24">クラス</th>
                      <th className="p-3 w-28">所属クラブ</th>
                      <th className="p-3 w-20">クラブ内順位</th>
                      <th className="p-3 w-32">ペア</th>
                      <th className="p-3 w-24">区分</th>
                      <th className="p-3 w-32">連絡先</th>
                      <th className="p-3 w-20">操作</th>
                    </tr>
                  </thead>
                  <tbody>
                    {entries.map(ent => (
                      <tr key={ent.id} className="border-b align-top">
                        <td className="p-3 font-mono font-bold text-[#2c5f4e] break-all">{ent.id}</td>
                        <td className="p-3 font-mono font-bold text-orange-600 break-all">{ent.password}</td>
                        <td className="p-3 break-words">{ent.cls}</td>
                        <td className="p-3 break-words">{ent.club || '-'}</td>
                        <td className="p-3 text-center">{typeof ent.clubRank === 'number' ? `${ent.clubRank}番手` : '-'}</td>
                        <td className="p-3 font-bold break-words">
                           <div>{ent.p1Name}</div>
                           <div>{ent.p2Name}</div>
                        </td>
                        <td className="p-3 font-bold text-xs whitespace-nowrap">{ent.feeCategory || ent.p1Fee || '一般'}</td>
                        <td className="p-3 whitespace-nowrap">{ent.contact}</td>
                        <td className="p-3 flex flex-col gap-1">
                           <button onClick={() => { if (!ensureFullEntries()) return; setEntryForm({...ent, feeCategory: ent.feeCategory || ent.p1Fee || '一般'}); setCurrentEditId(ent.id); setEditMode(true); setCurrentTab('entry'); }} className="bg-blue-500 text-white px-2 py-1 rounded text-xs">編集</button>
                           <button onClick={() => handleDeleteEntry(ent.id, ent.p1Name)} className="bg-red-500 text-white px-2 py-1 rounded text-xs">削除</button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {adminTab === 'reception' && (
            <div>
              <div className="flex flex-col sm:flex-row justify-between items-start sm:items-center mb-4 gap-2">
                 <h3 className="text-xl font-bold">当日受付処理</h3>
                 
                 <div className="bg-emerald-50 border border-emerald-300 text-emerald-900 px-4 py-2 rounded-xl font-bold text-sm shadow-sm flex items-center gap-3">
                    <span className="text-xs text-gray-600">受付済: <strong>{entries.filter(e => e.checkedIn).length} / {entries.length} 組</strong></span>
                    <span className="border-l border-emerald-300 h-4"></span>
                    <span>受付済参加費計: <strong className="text-lg text-emerald-700 font-mono ml-1">¥{entries.filter(e => e.checkedIn).reduce((sum, e) => sum + getPairFee(e), 0).toLocaleString()}</strong></span>
                 </div>
              </div>
              
              <div className="bg-gray-100 p-4 rounded-lg mb-4 flex flex-col md:flex-row gap-3 items-center justify-between border">
                 <div className="flex items-center gap-2 w-full md:w-auto">
                    <span className="text-xs font-bold text-gray-600 whitespace-nowrap">クラス絞り込み:</span>
                    <select 
                      className="p-2 border rounded bg-white font-bold text-sm w-full md:w-auto focus:ring-2 focus:ring-[#2c5f4e] outline-none"
                      value={receptionClassFilter}
                      onChange={e => setReceptionClassFilter(e.target.value)}
                    >
                       <option value="all">すべてのクラス ({entries.length}件)</option>
                       {config.classes.map(cls => (
                          <option key={`rec-cls-${cls}`} value={cls}>
                             {cls} ({entries.filter(e => e.cls === cls).length}件)
                          </option>
                       ))}
                    </select>
                    <label className="flex items-center gap-1.5 text-sm font-bold text-gray-700 whitespace-nowrap cursor-pointer ml-2">
                       <input
                         type="checkbox"
                         checked={receptionUncheckedOnly}
                         onChange={e => setReceptionUncheckedOnly(e.target.checked)}
                       />
                       未受付のみ
                    </label>
                 </div>

                 <div className="relative w-full md:w-72">
                    <input 
                      type="text" 
                      placeholder="ID・クラス・クラブ・ペア名で検索..." 
                      className="w-full p-2 pl-9 border rounded bg-white text-sm focus:ring-2 focus:ring-[#2c5f4e] outline-none"
                      value={receptionSearchQuery}
                      onChange={e => setReceptionSearchQuery(e.target.value)}
                    />
                    <div className="absolute left-2.5 top-2.5 text-gray-400">
                       <IconSearch />
                    </div>
                    {receptionSearchQuery && (
                       <button 
                         onClick={() => setReceptionSearchQuery('')}
                         className="absolute right-2.5 top-2 text-xs bg-gray-200 text-gray-600 rounded-full w-4 h-4 flex items-center justify-center font-bold"
                       >
                         ×
                       </button>
                    )}
                 </div>
              </div>

              <div className="bg-white rounded border shadow-sm overflow-x-auto">
                 <table className="min-w-full w-max text-sm text-left whitespace-nowrap">
                    <thead className="bg-gray-100 border-b">
                       <tr className="text-gray-500">
                          <th className="p-3 w-28 text-center">受付状態</th>
                          <th className="p-3 w-20 font-bold">ID</th>
                          <th className="p-3 w-24 font-bold">クラス</th>
                          <th className="p-3 font-bold">所属クラブ (学校)</th>
                          <th className="p-3 font-bold">ペア</th>
                          <th className="p-3 font-bold text-right w-32">参加費</th>
                       </tr>
                    </thead>
                    <tbody>
                       {filteredReceptionEntries.length > 0 ? (
                          filteredReceptionEntries.map(ent => {
                             const pairFee = getPairFee(ent);
                             return (
                               <tr 
                                 key={ent.id} 
                                 className="border-t hover:bg-emerald-50/50 cursor-pointer transition-colors" 
                                 onClick={() => toggleCheckIn(ent.id, ent.checkedIn)}
                               >
                                  <td className="p-3 text-center">
                                     {ent.checkedIn ? (
                                        <span className="bg-green-100 text-green-700 px-3 py-1 rounded-full font-bold text-xs inline-flex items-center gap-1 shadow-sm">
                                           <IconCheckCircle /> 済
                                        </span>
                                     ) : (
                                        <span className="bg-gray-200 text-gray-600 px-3 py-1 rounded-full font-bold text-xs inline-block">
                                           未
                                        </span>
                                     )}
                                  </td>
                                  <td className="p-3 font-mono font-bold text-[#2c5f4e]">{ent.id}</td>
                                  <td className="p-3 font-bold text-gray-700">{ent.cls}</td>
                                  <td className="p-3 text-gray-800 font-medium">{ent.club || '-'}</td>
                                  <td className="p-3 font-bold text-[#2c5f4e]">
                                     {ent.p1Name} / {ent.p2Name}
                                  </td>
                                  <td className="p-3 text-right font-mono font-bold text-gray-700">
                                     ¥{pairFee.toLocaleString()}
                                  </td>
                               </tr>
                             );
                          })
                       ) : (
                          <tr>
                             <td colSpan="6" className="p-8 text-center text-gray-400">
                                該当するエントリーが見つかりません。
                             </td>
                          </tr>
                       )}
                    </tbody>
                 </table>
              </div>
            </div>
          )}

          {adminTab === 'draw' && (() => {
            const isDrawClassLeagueFinished = isLeagueComplete(drawClass);
            return (
            <div className="w-full overflow-clip">
              <div className="bg-amber-50 border border-amber-200 text-amber-900 px-4 py-2.5 rounded-lg mb-4 text-xs font-bold flex items-center justify-between">
                 <span>ℹ️ ドロー編成は受付前（未受付）の組も含め、そのクラスの全エントリーが対象です。未受付の組には「未受付」と表示されます。</span>
                 <span className="bg-amber-200 text-amber-800 px-2 py-0.5 rounded font-mono">
                    {drawClass} 受付済: {entries.filter(e => e.cls === drawClass && e.checkedIn).length} / {entries.filter(e => e.cls === drawClass).length} 組
                 </span>
              </div>

              {drawType === 'tournament' && !isDrawClassLeagueFinished && (
                <div className="bg-red-50 border border-red-200 text-red-800 px-4 py-2.5 rounded-lg mb-4 text-xs font-bold">
                   ⚠️ 【{drawClass}】の予選リーグがまだ終了していません。全試合終了後、決勝進出組が表示されます。
                </div>
              )}

              <div className="flex gap-4 mb-4">
                 <button onClick={() => setDrawType('league')} className={`px-4 py-2 rounded font-bold ${drawType === 'league' ? 'bg-white shadow text-[#2c5f4e]' : 'bg-gray-200'}`}>予選リーグ</button>
                 <button onClick={() => setDrawType('tournament')} className={`px-4 py-2 rounded font-bold ${drawType === 'tournament' ? 'bg-white shadow text-orange-600' : 'bg-gray-200'}`}>決勝トーナメント</button>
              </div>
              <div className="flex flex-wrap gap-3 items-center mb-6 bg-gray-50 p-3 rounded border">
                 <select className="border p-2 rounded font-bold" value={drawClass} onChange={e => setDrawClass(e.target.value)}>
                    {config.classes.map(c => <option key={c} value={c}>{c}</option>)}
                 </select>
                 
                 {drawType === 'league' ? (
                   <>
                     <button
                       onClick={() => handleAutoDraw()}
                       disabled={isLeagueComplete(drawClass) || hasClassMatchStarted(drawClass)}
                       title={isLeagueComplete(drawClass) ? `【${drawClass}】の予選リーグは既に終了しています` : hasClassMatchStarted(drawClass) ? `【${drawClass}】は試合が始まっているため、組分けを変更できません` : undefined}
                       className={`px-4 py-2 rounded font-bold shadow-sm ${(isLeagueComplete(drawClass) || hasClassMatchStarted(drawClass)) ? 'bg-gray-200 text-gray-400 cursor-not-allowed' : 'bg-orange-500 hover:bg-orange-600 text-white'}`}
                     >
                        組を自動ランダム振り分け
                     </button>
                     {!isLeagueComplete(drawClass) && hasClassMatchStarted(drawClass) && (
                        <span className="text-xs text-gray-500 font-bold">※ 試合が始まっているため、組分けは変更できません</span>
                     )}
                     <button
                       onClick={() => handlePrintDrawSheet('league', false)}
                       className="px-4 py-2 rounded font-bold shadow-sm bg-white border border-gray-300 hover:bg-gray-50 text-gray-700"
                     >
                        🖨️ リーグ戦表
                     </button>
                     <button
                       onClick={() => handlePrintDrawSheet('league')}
                       className="px-4 py-2 rounded font-bold shadow-sm bg-white border border-gray-300 hover:bg-gray-50 text-gray-700"
                     >
                        🖨️ リーグ戦表(勝敗付)
                     </button>
                     <button
                       onClick={() => setPaperScoreMode(v => !v)}
                       className={`px-4 py-2 rounded font-bold shadow-sm border ${paperScoreMode ? 'bg-[#2c5f4e] border-[#2c5f4e] text-white' : 'bg-white border-gray-300 hover:bg-gray-50 text-gray-700'}`}
                     >
                        ✏️ スコア入力表
                     </button>
                     {isLeagueComplete(drawClass) && (
                        <span className="text-xs text-gray-500 font-bold">※ 予選リーグは終了済みのため、誤操作防止のためボタンを無効化しています</span>
                     )}
                   </>
                 ) : (
                   <>
                     <button
                       onClick={() => handleAutoDrawTournament()}
                       disabled={isTournamentComplete(drawClass) || hasTournamentProgressed(drawClass)}
                       title={isTournamentComplete(drawClass) ? `【${drawClass}】の決勝トーナメントは既に終了しています` : hasTournamentProgressed(drawClass) ? `【${drawClass}】の決勝トーナメントは既に開始されているため、誤操作防止のためボタンを無効化しています` : undefined}
                       className={`px-4 py-2 rounded font-bold shadow-sm ${(isTournamentComplete(drawClass) || hasTournamentProgressed(drawClass)) ? 'bg-gray-200 text-gray-400 cursor-not-allowed' : 'bg-orange-500 hover:bg-orange-600 text-white'}`}
                     >
                        予選順位からトーナメント位置を自動初期反映
                     </button>
                     <button
                       onClick={() => handleGenerateTournamentClick()}
                       disabled={isTournamentComplete(drawClass)}
                       title={isTournamentComplete(drawClass) ? `【${drawClass}】の決勝トーナメントは既に終了しています` : undefined}
                       className={`px-4 py-2 rounded font-bold shadow-sm flex items-center gap-1 ${isTournamentComplete(drawClass) ? 'bg-gray-200 text-gray-400 cursor-not-allowed' : 'bg-blue-600 hover:bg-blue-700 text-white'}`}
                     >
                        <IconRefresh /> 決勝トーナメント対戦カードを生成
                     </button>
                     <button
                       onClick={() => generateThirdPlaceMatch(drawClass)}
                       className="px-4 py-2 rounded font-bold shadow-sm flex items-center gap-1 bg-amber-500 hover:bg-amber-600 text-white"
                     >
                        🥉 3位決定戦の対戦カードを生成
                     </button>
                     <button
                       onClick={() => handlePrintDrawSheet('tournament')}
                       className="px-4 py-2 rounded font-bold shadow-sm bg-white border border-gray-300 hover:bg-gray-50 text-gray-700"
                     >
                        🖨️ トーナメント表
                     </button>
                     <button
                       onClick={() => handlePrintDrawSheet('tournament', true, true)}
                       title="組の名前・所属・スコアを書かずに、枠と線と「シード」だけを印刷します（手書き用）"
                       className="px-4 py-2 rounded font-bold shadow-sm bg-white border border-gray-300 hover:bg-gray-50 text-gray-700"
                     >
                        🖨️ トーナメント表(枠のみ)
                     </button>
                     {isTournamentComplete(drawClass) && (
                        <span className="text-xs text-gray-500 font-bold">※ 決勝トーナメントは終了済みのため、誤操作防止のためボタンを無効化しています</span>
                     )}
                     {!isTournamentComplete(drawClass) && hasTournamentProgressed(drawClass) && (
                        <span className="text-xs text-gray-500 font-bold">※ 決勝トーナメントは既に開始されているため、「自動初期反映」ボタンのみ誤操作防止のため無効化しています</span>
                     )}
                   </>
                 )}
              </div>

              {tapMoveSelection && (
                <div className="mb-4 bg-indigo-50 border border-indigo-300 text-indigo-900 px-4 py-2.5 rounded-lg text-sm font-bold flex items-center justify-between gap-3">
                   <span>「{tapMoveSelection.label}」を選択中 — 配置先をタップしてください</span>
                   <button onClick={() => setTapMoveSelection(null)} className="text-xs bg-white border border-indigo-300 px-2 py-1 rounded shadow-xs">キャンセル</button>
                </div>
              )}
              {drawType === 'league' && paperScoreMode && (
                <div className="mb-6 bg-white border border-[#2c5f4e] rounded-lg p-4">
                   <div className="font-bold text-[#2c5f4e] mb-1">スコア入力表（紙の記録の入力用）：{drawClass}</div>
                   <p className="text-xs text-gray-600 mb-3">マスを押すと、その試合のスコアを入力できます（押したマスの行の組が左に表示されます）。コートを使わずに「完了」として記録します。コートに配置中の試合は、コート画面から入力してください。</p>
                   <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                     {['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].map(group => {
                       const groupEntries = entries.filter(e => e.cls === drawClass && e.group === group);
                       if (groupEntries.length === 0) return null;
                       const groupMatches = matches.filter(m => m.cls === drawClass && m.matchType === 'league' && m.group === group);
                       return (
                         <div key={`paper-${group}`} className="overflow-x-auto">
                            <div className="font-bold text-sm mb-1.5 border-l-4 border-[#2c5f4e] pl-2">グループ {group}</div>
                            <table className="min-w-full w-max text-sm text-center border-collapse whitespace-nowrap">
                               <thead>
                                  <tr className="text-gray-500">
                                     <th className="border p-2 bg-gray-50 text-left min-w-[110px]">ペア (所属)</th>
                                     {groupEntries.map((e2, i) => (
                                        <th key={`paper-th-${i}`} className="border p-2 bg-gray-50">
                                           <div>{i + 1}</div>
                                           <div className="text-xs font-bold text-gray-600 truncate max-w-[56px] mx-auto">{e2.p1LastName || e2.p1Name}</div>
                                           <div className="text-xs font-bold text-gray-600 truncate max-w-[56px] mx-auto">{e2.p2LastName || e2.p2Name}</div>
                                        </th>
                                     ))}
                                     <th className="border p-2 bg-blue-50">勝敗</th>
                                  </tr>
                               </thead>
                               <tbody>
                                  {groupEntries.map((ent, i) => {
                                     let wins = 0;
                                     let losses = 0;
                                     return (
                                       <tr key={ent.id}>
                                          <td className="border p-2 text-left font-bold max-w-[130px]">
                                             <div className="truncate"><span className="text-gray-400 text-xs mr-1">{i + 1}</span>{ent.p1Name}・{ent.p2Name}</div>
                                             <div className="text-xs font-normal truncate">
                                                {ent.club && <span className="text-gray-500">({ent.club})</span>}
                                                {!ent.checkedIn && <span className="ml-1 text-[10px] font-bold bg-gray-200 text-gray-600 px-1 rounded">未受付</span>}
                                             </div>
                                          </td>
                                          {groupEntries.map((opp, j) => {
                                             if (i === j) return <td key={`paper-td-${j}`} className="border p-2 bg-gray-100 font-bold">-</td>;
                                             const match = groupMatches.find(m => (String(m.team1Id) === String(ent.id) && String(m.team2Id) === String(opp.id)) || (String(m.team1Id) === String(opp.id) && String(m.team2Id) === String(ent.id)));
                                             if (!match) return <td key={`paper-td-${j}`} className="border p-2 text-gray-300">-</td>;
                                             const matchNoLabel = typeof match.matchNo === 'number' ? `第${match.matchNo}試合` : '試合';
                                             if (match.status === 'completed') {
                                               const result = getMatchResult(match);
                                               if (result) {
                                                 if (String(result.winnerId) === String(ent.id)) wins++; else losses++;
                                               }
                                               return (
                                                 <td key={`paper-td-${j}`} className="border p-1">
                                                    <button
                                                      type="button"
                                                      onClick={() => openPaperScoreModal(match, ent.id)}
                                                      title={`${matchNoLabel}：スコアを修正する`}
                                                      className="w-full px-2 py-1.5 rounded text-sm font-bold text-gray-800 hover:bg-gray-100"
                                                    >
                                                       {getGameWinLossText(match, ent.id)}
                                                    </button>
                                                 </td>
                                               );
                                             }
                                             if (match.status === 'waiting' && match.courtNumber == null) {
                                               return (
                                                 <td key={`paper-td-${j}`} className="border p-1">
                                                    <button
                                                      type="button"
                                                      onClick={() => openPaperScoreModal(match, ent.id)}
                                                      title={`${matchNoLabel}：スコアを入力する`}
                                                      className="w-full px-2 py-1.5 rounded border border-emerald-400 bg-emerald-50 hover:bg-emerald-100 text-xs font-bold text-emerald-900"
                                                    >
                                                       {matchNoLabel}
                                                    </button>
                                                 </td>
                                               );
                                             }
                                             return (
                                               <td key={`paper-td-${j}`} className="border p-2 text-xs text-gray-400" title="コートに配置中の試合は、コート画面から入力してください">
                                                  <div className="font-bold">{matchNoLabel}</div>
                                                  <div>{match.courtNumber != null ? `第${match.courtNumber}コート` : 'コート配置中'}</div>
                                               </td>
                                             );
                                          })}
                                          <td className="border p-2 font-bold text-blue-700">{wins}勝{losses}敗</td>
                                       </tr>
                                     );
                                  })}
                               </tbody>
                            </table>
                         </div>
                       );
                     })}
                   </div>
                </div>
              )}
              {drawType === 'league' ? (
                <div ref={drawBoardRef} className="flex gap-3 overflow-x-auto pb-6 w-full cursor-grab active:cursor-grabbing">
                   {(() => {
                     const allGroupLetters = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'];
                     const usedGroupLetters = allGroupLetters.filter(g => entries.some(e => e.cls === drawClass && e.group === g));
                     const lastUsedIndex = usedGroupLetters.length > 0 ? allGroupLetters.indexOf(usedGroupLetters[usedGroupLetters.length - 1]) : -1;
                     // 初期状態ではA〜Cまでを空でも表示する。「＋グループを追加」「削除」で
                     // 手動上書きされた後は、その値（override）を優先する（組が入っている
                     // グループより手前には減らせない）
                     const defaultVisibleCount = 3;
                     const override = visibleEmptyGroupCount[drawClass];
                     const visibleCount = Math.max(lastUsedIndex + 1, override !== undefined ? override : defaultVisibleCount);
                     const visibleGroupLetters = allGroupLetters.slice(0, Math.min(visibleCount, allGroupLetters.length));
                     const lastVisibleGroupLetter = visibleGroupLetters[visibleGroupLetters.length - 1];

                     return (
                       <>
                         {['未割り当て', ...visibleGroupLetters].map(groupName => {
                            const groupTeams = entries.filter(e => e.cls === drawClass && e.group === groupName);
                            const isDropTarget = tapMoveSelection && tapMoveSelection.kind === 'entry';
                            // 空で、かつ一番末尾（これより後ろに表示中のグループが無い）のグループのみ削除できる。
                            // 間のグループを消すと後続グループとの対応がずれるため許可しない
                            const isDeletable = groupName !== '未割り当て' && groupTeams.length === 0 && groupName === lastVisibleGroupLetter;
                            return (
                              <div
                                key={`admin-group-${groupName}`}
                                className={`min-w-[210px] max-w-[210px] rounded-lg p-3 border-2 border-dashed flex-shrink-0 ${groupName === '未割り当て' ? 'sm:sticky sm:left-0 sm:z-10 sm:shadow-lg' : ''} ${isDropTarget ? 'bg-indigo-50 border-indigo-400' : 'bg-gray-100 border-gray-300'}`}
                                onDragOver={handleDragOver}
                                onDrop={(e) => handleDrop(e, groupName)}
                                onClick={handleGroupZoneTap(groupName)}
                              >
                                 <h4 className="font-bold mb-3 border-b-2 pb-2 flex justify-between items-center">
                                    <span>{groupName === '未割り当て' ? '未割り当て' : `グループ ${groupName}`}</span>
                                    <div className="flex items-center gap-1.5">
                                       <span className="text-xs bg-gray-200 px-2 py-0.5 rounded-full font-normal text-gray-600">{groupTeams.length}組</span>
                                       {isDeletable && (
                                          <button
                                            onClick={(e) => { e.stopPropagation(); setVisibleEmptyGroupCount(prev => ({ ...prev, [drawClass]: visibleCount - 1 })); }}
                                            title={`グループ${groupName}を削除`}
                                            className="text-gray-400 hover:text-red-600 font-bold text-xs w-4 h-4 flex items-center justify-center shrink-0"
                                          >
                                             ✕
                                          </button>
                                       )}
                                    </div>
                                 </h4>
                                 <div className="space-y-2 max-h-[450px] overflow-y-auto pr-1">
                                    {groupTeams.map(ent => {
                                      const isSelected = tapMoveSelection && tapMoveSelection.kind === 'entry' && tapMoveSelection.id === ent.id;
                                      return (
                                       <div
                                         key={ent.id}
                                         draggable
                                         onDragStart={(e) => handleDragStart(e, ent.id)}
                                         onClick={toggleTapSelect('entry', ent.id, getTeamNameWithClub(ent.id))}
                                         className={`bg-white p-2.5 rounded shadow-sm border cursor-pointer sm:cursor-move text-sm font-bold hover:border-[#2c5f4e] transition-colors ${isSelected ? 'ring-2 ring-indigo-500 border-indigo-500' : ''}`}
                                       >
                                          <div className="text-xs text-gray-400 font-mono mb-1 flex items-center gap-1.5">
                                             <span>{ent.id}</span>
                                             {!ent.checkedIn && <span className="bg-gray-200 text-gray-500 px-1.5 rounded font-sans font-bold">未受付</span>}
                                          </div>
                                          <div>{ent.p1Name}・{ent.p2Name}</div>
                                          {(ent.club || typeof ent.clubRank === 'number') && (
                                             <div className="text-xs text-gray-500 font-normal mt-0.5 flex items-center gap-1.5">
                                                <span className="truncate">{ent.club}</span>
                                                {typeof ent.clubRank === 'number' && <span className="shrink-0 bg-emerald-50 text-emerald-700 font-bold px-1.5 rounded">{ent.clubRank}番手</span>}
                                             </div>
                                          )}
                                       </div>
                                      );
                                    })}
                                    {groupTeams.length === 0 && (
                                      <div className="text-xs text-gray-400 text-center py-8">ここにドロップ、またはタップで配置</div>
                                    )}
                                 </div>
                              </div>
                            );
                         })}
                         {visibleCount < allGroupLetters.length && (
                           <button
                             onClick={() => setVisibleEmptyGroupCount(prev => ({ ...prev, [drawClass]: visibleCount + 1 }))}
                             className="min-w-[100px] flex-shrink-0 self-start rounded-lg border-2 border-dashed border-gray-300 text-gray-400 hover:border-[#2c5f4e] hover:text-[#2c5f4e] font-bold text-sm py-3 px-3"
                           >
                              ＋ グループ{allGroupLetters[visibleCount]}を追加
                           </button>
                         )}
                       </>
                     );
                   })()}
                </div>
              ) : (
                <div>
                {(() => {
                  // 予選が全試合終了していないクラスは、まだ全員0勝0敗などで判定不能なため、
                  // 同着判定・順位表を出さない（予選進行中に誤って「完全同着」と表示されるのを防ぐ）
                  if (!isLeagueComplete(drawClass)) return null;
                  const activeGroups = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].filter(g => entries.some(e => e.cls === drawClass && e.group === g));
                  const groupsWithTies = activeGroups
                    .map(g => ({ group: g, standings: getGroupStandings(drawClass, g), unresolvedClusters: getTieClusters(drawClass, g).filter(c => !c.resolved) }))
                    .filter(x => x.unresolvedClusters.length > 0);
                  // 抽選などで順位を確定済みの同着（やり直しのボタンを出す）
                  const resolvedTies = activeGroups.flatMap(g => {
                    const standings = getGroupStandings(drawClass, g);
                    return getTieClusters(drawClass, g).filter(c => c.resolved).map(cluster => ({ group: g, standings, cluster }));
                  });
                  if (groupsWithTies.length === 0 && resolvedTies.length === 0) return null;
                  return (
                    <>
                    {resolvedTies.length > 0 && (
                      <div className="mb-4 p-3 bg-gray-50 border border-gray-300 rounded-lg space-y-2">
                        <p className="text-sm font-bold text-gray-700">抽選などで決めた順位（間違えたときは「順位をやり直す」で決め直せます）</p>
                        {resolvedTies.map(({ group, standings, cluster }) => {
                          const ordered = cluster.members.slice().sort((a, b) => a.tieRank - b.tieRank);
                          return (
                            <div key={getTieClusterKey(drawClass, group, cluster)} className="flex flex-wrap items-center gap-2 text-sm bg-white border rounded-lg px-3 py-2">
                              <span className="font-bold text-gray-700">グループ{group}</span>
                              <span className="flex-1 min-w-0 text-gray-700">
                                {ordered.map(m => `${standings.findIndex(x => x.id === m.id) + 1}位 ${getTeamNameWithClub(m.id)}`).join('　')}
                              </span>
                              <button
                                type="button"
                                onClick={() => resetTieOrder(drawClass, group, cluster)}
                                className="px-3 py-1 bg-white border border-orange-400 text-orange-700 hover:bg-orange-50 text-xs font-bold rounded shadow-sm"
                              >
                                順位をやり直す
                              </button>
                            </div>
                          );
                        })}
                      </div>
                    )}
                    {groupsWithTies.length > 0 && (
                    <div className="mb-4 p-4 bg-red-50 border border-red-300 rounded-lg space-y-4">
                      <p className="text-sm text-red-700 font-bold">⚠️ 予選順位が勝敗・得失点差・総得点まで完全に同着の組があります。該当する組にジャンケンまたは抽選で決定した順位を入力してください。</p>
                      {groupsWithTies.map(({ group, standings, unresolvedClusters }) => {
                        // 同着グループのメンバーは、決め打ちの並び順（作業中の順序）に差し替えて表示する。
                        // それ以外の組は通常の順位表の並び順のまま
                        const clusterIndexByMemberId = new Map();
                        unresolvedClusters.forEach((cluster, ci) => {
                          cluster.members.forEach(m => clusterIndexByMemberId.set(m.id, ci));
                        });
                        const visited = new Set();
                        const displayRows = [];
                        standings.forEach(ent => {
                          if (visited.has(ent.id)) return;
                          const ci = clusterIndexByMemberId.get(ent.id);
                          if (ci === undefined) {
                            visited.add(ent.id);
                            displayRows.push({ ent });
                            return;
                          }
                          const cluster = unresolvedClusters[ci];
                          const key = getTieClusterKey(drawClass, group, cluster);
                          const order = getTieOrder(key, cluster);
                          const byId = Object.fromEntries(cluster.members.map(m => [m.id, m]));
                          order.forEach((id, idxInCluster) => {
                            visited.add(id);
                            displayRows.push({
                              ent: byId[id], cluster, key, order, idxInCluster,
                              isLastOfCluster: idxInCluster === order.length - 1
                            });
                          });
                        });

                        return (
                          <div key={group} className="bg-white border rounded-lg p-3">
                            <div className="text-sm font-bold text-gray-700 mb-2">グループ{group} 順位表（同着の組はドラッグまたは▲▼で並べ替えて「この順序で確定」を押してください）</div>
                            <table className="w-full text-sm text-center border-collapse">
                              <thead>
                                <tr className="text-gray-500">
                                  <th className="border p-2 bg-gray-50">順位</th>
                                  <th className="border p-2 bg-gray-50 text-left">ペア (所属)</th>
                                  <th className="border p-2 bg-blue-50">勝敗</th>
                                  <th className="border p-2 bg-blue-50">得失点差</th>
                                  <th className="border p-2 bg-blue-50">総得点</th>
                                  <th className="border p-2 bg-red-100">決定順位</th>
                                </tr>
                              </thead>
                              <tbody>
                                {displayRows.map((row, i) => {
                                  const { ent, cluster, key, order, idxInCluster, isLastOfCluster } = row;
                                  const isUnresolved = !!cluster;
                                  return (
                                    <React.Fragment key={ent.id}>
                                      <tr
                                        className={isUnresolved ? 'bg-red-50 cursor-move hover:bg-red-100' : ''}
                                        draggable={isUnresolved}
                                        onDragStart={isUnresolved ? (e) => e.dataTransfer.setData('text/plain', ent.id) : undefined}
                                        onDragOver={isUnresolved ? (e) => e.preventDefault() : undefined}
                                        onDrop={isUnresolved ? (e) => {
                                          e.preventDefault();
                                          const draggedId = e.dataTransfer.getData('text/plain');
                                          if (order.includes(draggedId)) dropTieOrder(key, order, draggedId, ent.id);
                                        } : undefined}
                                      >
                                        <td className="border p-2 font-bold">{i + 1}</td>
                                        <td className="border p-2 text-left font-bold truncate max-w-[220px]">
                                          {isUnresolved && <span className="text-gray-400 font-black mr-1" aria-hidden="true">⋮⋮</span>}
                                          {getTeamNameWithClub(ent.id)}
                                        </td>
                                        <td className="border p-2 font-bold text-blue-700">{ent.wins}勝{ent.losses}敗</td>
                                        <td className="border p-2 font-bold text-gray-600">{ent.pointDiff > 0 ? `+${ent.pointDiff}` : ent.pointDiff}</td>
                                        <td className="border p-2 font-bold text-gray-600">{ent.pointsFor}</td>
                                        <td className="border p-2 font-bold">
                                          {isUnresolved ? (
                                            <div className="flex items-center justify-center gap-1">
                                              <span className="text-red-500">未決定</span>
                                              <button type="button" onClick={() => moveTieOrder(key, order, idxInCluster, idxInCluster - 1)} disabled={idxInCluster === 0} className="text-xs leading-none px-1 py-0.5 border rounded disabled:opacity-30 hover:bg-white">▲</button>
                                              <button type="button" onClick={() => moveTieOrder(key, order, idxInCluster, idxInCluster + 1)} disabled={idxInCluster === order.length - 1} className="text-xs leading-none px-1 py-0.5 border rounded disabled:opacity-30 hover:bg-white">▼</button>
                                            </div>
                                          ) : (
                                            <span className="text-gray-300">-</span>
                                          )}
                                        </td>
                                      </tr>
                                      {isLastOfCluster && (
                                        <tr>
                                          <td colSpan={6} className="border p-2 bg-red-50 text-center">
                                            <button
                                              type="button"
                                              onClick={() => confirmTieOrder(key, order)}
                                              className="px-4 py-1.5 bg-red-600 hover:bg-red-700 text-white text-xs font-bold rounded shadow-sm"
                                            >
                                              この順序で確定
                                            </button>
                                          </td>
                                        </tr>
                                      )}
                                    </React.Fragment>
                                  );
                                })}
                              </tbody>
                            </table>
                          </div>
                        );
                      })}
                    </div>
                    )}
                    </>
                  );
                })()}
                <div className="flex gap-6">
                   {/* 未配置の欄は画面に固定し、表の下の枠まで送っても、組を選んだり戻したりできるようにする。
                       高さは、ページの一番下まで送ったときの下の余白（約140px）を引き、欄の上端がヘッダーに隠れないようにする */}
                   <div
                     style={{ '--app-header-h': `${appHeaderHeight}px` }}
                     className={`w-1/3 sticky top-[calc(var(--app-header-h)+8px)] self-start flex flex-col min-h-[240px] max-h-[calc(100vh-var(--app-header-h)-150px)] rounded-lg p-3 border-2 border-dashed ${tapMoveSelection && tapMoveSelection.kind === 'entry' ? 'bg-orange-50 border-orange-400' : 'bg-gray-100 border-gray-300'}`}
                     onDragOver={handleDragOver}
                     onDrop={handleRemoveTournamentPosition}
                     onClick={handleUnassignZoneTap}
                   >
                      <h4 className="font-bold mb-3 border-b-2 pb-2">未配置 / 決勝進出組</h4>
                      <div className="space-y-2 flex-1 min-h-0 overflow-y-auto">
                         {getUnplacedQualifiedEntries(drawClass).map(ent => {
                           const isSelected = tapMoveSelection && tapMoveSelection.kind === 'entry' && tapMoveSelection.id === ent.id;
                           return (
                            <div
                              key={ent.id}
                              draggable
                              onDragStart={(e) => handleDragStart(e, ent.id)}
                              onClick={toggleTapSelect('entry', ent.id, getTeamNameWithClub(ent.id))}
                              className={`bg-white p-3 rounded shadow-sm border text-sm font-bold cursor-pointer sm:cursor-move hover:border-orange-500 ${isSelected ? 'ring-2 ring-orange-500 border-orange-500' : ''}`}
                            >
                               <div className="flex justify-between items-center mb-1">
                                  <span className="text-xs text-gray-400 font-mono">{ent.id}</span>
                                  <span className="text-[11px] bg-orange-100 text-orange-700 px-2 py-0.5 rounded-full font-bold">
                                     グループ{ent.group} {ent.groupRank}位・{ent.wins}勝{ent.losses}敗
                                  </span>
                               </div>
                               <div>{getTeamNameWithClub(ent.id)}</div>
                            </div>
                           );
                         })}
                         {isDrawClassLeagueFinished && getUnplacedQualifiedEntries(drawClass).length === 0 && (
                            <div className="text-xs text-gray-400 text-center py-8">決勝進出組はすべて配置済みです</div>
                         )}
                      </div>
                   </div>
                   <div className="w-2/3 bg-gray-50 rounded-lg border overflow-x-auto relative p-4">
                      {renderTournamentTree(drawClass, true)}
                   </div>
                </div>
                </div>
              )}
            </div>
            );
          })()}

          {adminTab === 'simulation' && (
            <div className="space-y-6">
               <div className="flex flex-wrap justify-between items-center border-b pb-3 gap-2">
                  <h3 className="text-xl font-bold flex items-center gap-2 text-slate-800">
                     <IconClock /> 試合数・終了予定時間 リアルタイムシミュレーション
                  </h3>
                  {/* 1ゲームの時間は、見出しの行の右端に置く */}
                  <div className="flex items-center gap-3 bg-violet-50 border border-violet-300 px-4 py-2 rounded-xl shadow-sm ml-auto">
                     <span className="text-sm font-bold text-violet-900">1ゲームの時間（{simCalculatedGame ? '計算値' : '設定値'}）:</span>
                     <span
                       className={`px-3 py-1.5 border-2 border-violet-400 rounded-lg font-mono font-extrabold text-xl text-violet-900 ${simCalculatedGame ? 'bg-violet-100' : 'bg-white'}`}
                       title={simCalculatedGame ? `実績のある${simCalculatedGame.matchCount}試合（${simCalculatedGame.gameCount}ゲーム）の平均です` : 'マスタ設定の「1ゲームの平均所要時間」です'}
                     >
                       {simGameMinutes}分
                     </span>
                     <button
                       type="button"
                       onClick={handleToggleSimGameMinutes}
                       className="px-3 py-2 rounded-lg font-bold text-sm bg-violet-600 hover:bg-violet-700 text-white shadow-sm"
                     >
                       {simCalculatedGame ? '設定値に戻す' : '計算値'}
                     </button>
                  </div>
                  <div className="flex w-full items-center gap-3 flex-wrap">
                     <div className="flex items-center gap-3 bg-emerald-50 border border-emerald-300 px-4 py-2 rounded-xl shadow-sm">
                        <span className="text-sm font-bold text-emerald-900">コートの使い方:</span>
                        <select
                          className="p-1.5 border-2 border-emerald-400 rounded-lg bg-white font-bold text-sm text-emerald-900 outline-none focus:ring-2 focus:ring-[#2c5f4e]"
                          value={simCourtMode}
                          onChange={e => setSimCourtMode(e.target.value)}
                        >
                          <option value="shared">コート共用（空いたコートを自由に使う）</option>
                          <option value="fixed">コート固定（クラス別メインコートのみ使う）</option>
                        </select>
                     </div>
                     <label
                       className="flex items-center gap-2 bg-emerald-50 border border-emerald-300 px-4 py-2 rounded-xl shadow-sm cursor-pointer"
                       title="予選の審判を、同じコートで直前に試合をした2組にして計算します（チェックしない場合は、空いている組が審判を務めます。どちらも、審判をしている組はその間は試合に出られないものとして計算します）"
                     >
                        <input
                          type="checkbox"
                          className="w-4 h-4 accent-[#2c5f4e]"
                          checked={simLeagueRefereeFixed}
                          onChange={e => setSimLeagueRefereeFixed(e.target.checked)}
                        />
                        <span className="text-sm font-bold text-emerald-900">リーグ戦の審判固定</span>
                     </label>
                     <div
                       className="flex flex-wrap items-center gap-x-3 gap-y-1 bg-violet-50 border border-violet-300 px-4 py-2 rounded-xl shadow-sm"
                       title="チェックした部の予選は、別会場で行うものとして、この会場のコートの計算に入れません（決勝トーナメントは入れます）"
                     >
                        <span className="text-sm font-bold text-violet-900">予選を別会場で実施:</span>
                        {(config.classes || []).map(cls => (
                          <label key={cls} className="flex items-center gap-1 cursor-pointer">
                            <input
                              type="checkbox"
                              className="w-4 h-4 accent-[#2c5f4e]"
                              checked={simOffsiteLeagueClasses.includes(cls)}
                              onChange={e => toggleSimOffsiteLeagueClass(cls, e.target.checked)}
                            />
                            <span className="text-sm font-bold text-violet-900">{cls}</span>
                          </label>
                        ))}
                     </div>
                     <div className="flex items-center gap-3 bg-amber-50 border border-amber-300 px-4 py-2 rounded-xl shadow-sm">
                        <span className="text-sm font-bold text-amber-900">基準時間:</span>
                        <select
                          className="p-1.5 border-2 border-amber-400 rounded-lg bg-white font-bold text-sm text-amber-900 outline-none focus:ring-2 focus:ring-[#2c5f4e]"
                          value={simTimeMode}
                          onChange={e => setSimTimeMode(e.target.value)}
                          aria-label="基準時間の決め方"
                        >
                          <option value="manual">手動</option>
                          <option value="auto">自動（現在の時刻）</option>
                        </select>
                        <input
                          type="time"
                          className={`p-1.5 border-2 border-amber-400 rounded-lg font-mono font-extrabold text-xl text-amber-900 outline-none focus:ring-2 focus:ring-[#2c5f4e] ${simTimeMode === 'auto' ? 'bg-amber-100 cursor-not-allowed' : 'bg-white'}`}
                          value={simTimeMode === 'auto' ? simAutoTime : simCurrentTime}
                          disabled={simTimeMode === 'auto'}
                          onChange={e => setSimCurrentTime(e.target.value)}
                        />
                     </div>
                     {config.lunchBreakStart && config.lunchBreakEnd && (
                        <div className="flex items-center gap-2 bg-sky-50 border border-sky-300 px-4 py-2 rounded-xl shadow-sm">
                           <span className="text-sm font-bold text-sky-900">昼休み（マスタ設定）:</span>
                           <span className="font-mono font-extrabold text-sky-900">{config.lunchBreakStart} 〜 {config.lunchBreakEnd}</span>
                        </div>
                     )}
                  </div>
               </div>

               <div className="bg-gradient-to-br from-slate-800 to-slate-900 text-white rounded-2xl p-6 shadow-xl border border-slate-700">
                 <div className="overflow-x-auto mb-6">
                    <table className="min-w-full w-max text-xs text-center border-collapse whitespace-nowrap">
                       <thead>
                          <tr className="bg-slate-700/60 text-slate-200">
                             <th className="p-2.5 text-left">クラス</th>
                             <th className="p-2.5">エントリー組数</th>
                             <th className="p-2.5">予選 (残 / 全)</th>
                             <th className="p-2.5">決勝T (残 / 全)</th>
                             <th className="p-2.5 text-emerald-300">完了試合</th>
                             <th className="p-2.5 text-orange-300 font-bold">残り試合数</th>
                             <th className="p-2.5">総試合数</th>
                             {simCourtMode === 'fixed' && (
                               <>
                                 <th className="p-2.5 text-sky-300">使用コート</th>
                                 <th className="p-2.5 text-sky-300">残り所要時間</th>
                                 <th className="p-2.5 text-sky-300">終了予定</th>
                               </>
                             )}
                          </tr>
                       </thead>
                       <tbody className="divide-y divide-slate-700/50">
                          {simResult.classStats.map(s => (
                             <tr key={s.cls} className="hover:bg-slate-700/30 text-sm">
                                <td className="p-2.5 text-left font-bold text-emerald-400">{s.cls}</td>
                                <td className="p-2.5">{s.count} 組</td>
                                <td className="p-2.5"><span className="text-orange-300 font-bold">{s.leagueRemaining}</span> / {s.leagueTotal}{s.leagueOffsite && <span className="ml-1 text-violet-300 font-bold">（別会場）</span>}</td>
                                <td className="p-2.5"><span className="text-orange-300 font-bold">{s.tournamentRemaining}</span> / {s.tournamentTotal}</td>
                                <td className="p-2.5 text-emerald-400 font-mono font-bold">{s.completedMatches} 試合</td>
                                <td className="p-2.5 font-bold text-orange-400 font-mono">{s.remainingMatches} 試合</td>
                                <td className="p-2.5 text-slate-400 font-mono">{s.totalMatches} 試合</td>
                                {simCourtMode === 'fixed' && simResult.fixed.rows.filter(r => r.cls === s.cls).map(row => (
                                  <React.Fragment key={row.cls}>
                                    <td className={`p-2.5 ${row.minutes === null ? 'text-red-400 font-bold' : 'text-slate-200'}`}>{row.courtsLabel}</td>
                                    <td className="p-2.5 font-mono text-slate-200">{row.minutes === null ? '-' : `${row.minutes}分`}</td>
                                    <td className="p-2.5 font-mono font-bold text-orange-300">{row.minutes === null ? '-' : (row.minutes === 0 ? '終了' : `${row.endTimeStr} 頃`)}</td>
                                  </React.Fragment>
                                ))}
                             </tr>
                          ))}
                          <tr className="bg-slate-800/90 font-bold border-t-2 border-slate-600 text-base">
                             <td className="p-3 text-left text-white">全体合計</td>
                             <td className="p-3 text-white">{simResult.totalEntries} 組</td>
                             <td className="p-3 text-white"><span className="text-orange-400">{simResult.totalLeagueRemaining}</span> / {simResult.totalLeagueMatches}</td>
                             <td className="p-3 text-white"><span className="text-orange-400">{simResult.totalTournamentRemaining}</span> / {simResult.totalTournamentMatches}</td>
                             <td className="p-3 text-emerald-400 font-mono">{simResult.totalCompletedMatches} 試合</td>
                             <td className="p-3 text-orange-400 text-lg font-mono">{simResult.totalRemainingMatches} 試合</td>
                             <td className="p-3 text-slate-300 font-mono">{simResult.totalMatches} 試合</td>
                             {simCourtMode === 'fixed' && <td className="p-3" colSpan={3}></td>}
                          </tr>
                       </tbody>
                    </table>
                 </div>

                 <div className="grid grid-cols-1 md:grid-cols-3 gap-4 bg-slate-800/80 p-5 rounded-xl border border-slate-700">
                    <div className="text-center border-b md:border-b-0 md:border-r border-slate-700 pb-3 md:pb-0">
                       <span className="block text-xs text-slate-400 mb-1">使用コート数</span>
                       <span className="text-2xl font-extrabold text-white">{config.courts} 面</span>
                       <span className="block text-xs text-slate-400 mt-1">{simCourtMode === 'fixed' ? 'コート固定' : 'コート共用'}</span>
                    </div>
                    <div className="text-center border-b md:border-b-0 md:border-r border-slate-700 pb-3 md:pb-0">
                       <span className="block text-xs text-slate-400 mb-1">残り総所要時間 (1ゲーム{simGameMinutes}分換算)</span>
                       {simCourtMode === 'shared' ? (
                         <>
                           <span className="text-2xl font-extrabold text-emerald-400">約 {simResult.hours}時間 {simResult.minutes}分</span>
                           <span className="block text-xs text-slate-400 mt-1">
                              内訳: 予選 {simResult.leagueMinutes}分 + 決勝T {simResult.tournamentMinutes}分
                              {simResult.tournamentWaiting && (
                                 <span className="text-sky-400">（勝ち上がり待ちが律速）</span>
                              )}
                           </span>
                         </>
                       ) : simResult.fixed.minutes === null ? (
                         <span className="block text-sm font-bold text-red-400">算出できません</span>
                       ) : (
                         <>
                           <span className="text-2xl font-extrabold text-emerald-400">約 {Math.floor(simResult.fixed.minutes / 60)}時間 {simResult.fixed.minutes % 60}分</span>
                           {simResult.fixed.slowestClasses.length > 0 && (
                             <span className="block text-xs text-sky-400 mt-1">最も時間がかかる: {simResult.fixed.slowestClasses.join('、')}</span>
                           )}
                           <span className="block text-xs text-slate-400 mt-1">（コート共用の場合: 約 {simResult.hours}時間 {simResult.minutes}分）</span>
                         </>
                       )}
                    </div>
                    <div className="text-center">
                       <span className="block text-xs text-slate-400 mb-1">大会予想終了時刻 ({simResult.baseTime}時点基準)</span>
                       {simCourtMode === 'shared' ? (
                         <>
                           <span className="text-2xl font-extrabold text-orange-400">{simResult.endTimeStr} 頃</span>
                           {simResult.lunchApplied && (
                              <span className="block text-xs text-sky-400 mt-1">（昼休み {config.lunchBreakStart}〜{config.lunchBreakEnd} を考慮済み）</span>
                           )}
                         </>
                       ) : simResult.fixed.minutes === null ? (
                         <span className="block text-sm font-bold text-red-400">{simResult.fixed.unassigned.join('、')}にコートがありません。マスタ設定の「クラス別メインコート」を割り当ててください。</span>
                       ) : (
                         <>
                           <span className="text-2xl font-extrabold text-orange-400">{simResult.fixed.endTimeStr} 頃</span>
                           {simResult.fixed.lunchApplied && (
                             <span className="block text-xs text-sky-400 mt-1">（昼休み {config.lunchBreakStart}〜{config.lunchBreakEnd} を考慮済み）</span>
                           )}
                           <span className="block text-xs text-slate-400 mt-1">（コート共用の場合: {simResult.endTimeStr} 頃）</span>
                         </>
                       )}
                    </div>
                 </div>
              </div>
            </div>
          )}

          {adminTab === 'matches' && (
            <div>
               <div className="flex flex-wrap justify-between items-center mb-6 gap-2">
                  <div className="flex flex-wrap items-center gap-3">
                     <h3 className="text-xl font-bold flex items-center gap-2"><IconMatch /> コート進行・ドラッグ＆ドロップ割当</h3>
                     {/* 1・2部の予選を別会場で行う間に使う切り替え。入れ忘れ・外し忘れに気付けるよう、見出しの横に目立つ色で置く */}
                     <label className={`flex items-center gap-2 text-base font-bold cursor-pointer whitespace-nowrap rounded-lg px-3 py-1.5 border-2 shadow-sm ${excludeUpperClasses ? 'bg-orange-500 border-orange-600 text-white' : 'bg-orange-50 border-orange-400 text-orange-700 hover:bg-orange-100'}`}>
                        <input type="checkbox" className="w-5 h-5 accent-orange-600" checked={excludeUpperClasses} onChange={e => setExcludeUpperClasses(e.target.checked)} />
                        1,2部を除く
                     </label>
                  </div>
                  <button
                    onClick={() => setPrintBlankSheetCount(1)}
                    className="flex items-center gap-1.5 bg-white border rounded-lg px-3 py-1.5 shadow-xs text-xs font-bold text-gray-600 hover:bg-gray-50 whitespace-nowrap"
                    title="選手名・クラス・試合番号などを空欄にした、手書き用のスコアシートを印刷します"
                  >
                     📄 スコアシート(白紙)印刷
                  </button>
               </div>

               {tapMoveSelection && tapMoveSelection.kind === 'match' && (
                 <div className="mb-4 bg-indigo-50 border border-indigo-300 text-indigo-900 px-4 py-2.5 rounded-lg text-sm font-bold flex items-center justify-between gap-3">
                    <span>「{tapMoveSelection.label}」を選択中 — 配置先の空きコートをタップしてください</span>
                    <button onClick={() => setTapMoveSelection(null)} className="text-xs bg-white border border-indigo-300 px-2 py-1 rounded shadow-xs">キャンセル</button>
                 </div>
               )}

               {getHiddenCourtMatches().map(m => (
                 <div key={`hidden-${m.id}`} className="mb-4 bg-red-50 border border-red-300 text-red-800 px-4 py-2.5 rounded-lg text-sm font-bold flex items-center justify-between gap-3 flex-wrap">
                    <span>⚠️ 第{m.courtNumber}コートに試合が重なっています：{m.cls} {typeof m.matchNo === 'number' ? `第${m.matchNo}試合 ` : ''}{getTeamNameWithClub(m.team1Id)} 対 {getTeamNameWithClub(m.team2Id)}（コートに表示されていません）</span>
                    <button onClick={() => handleReleaseCourt(m.id)} className="text-xs bg-white border border-red-300 px-2 py-1 rounded shadow-xs">この試合を待機に戻す</button>
                 </div>
               ))}

               {/* 広い画面（3列表示）では、コート配置状況を画面上部に固定する。下の優先対戦リストをスクロールしても、
                   コートが見えたままになる。画面の高さに収まらない場合は、この枠の中でスクロールする（下に240px分の余地を残す） */}
               <div
                  className="mb-8 lg:sticky lg:top-[var(--app-header-h)] lg:z-30 lg:max-h-[calc(100vh-var(--app-header-h)-240px)] lg:overflow-y-auto lg:bg-white lg:-mx-2 lg:px-2 lg:pt-2 lg:pb-3 lg:mb-5 lg:border-b-2 lg:border-gray-200 lg:shadow-sm"
                  style={{ '--app-header-h': `${appHeaderHeight}px` }}
                  onDragOver={(e) => {
                     // 枠の中でスクロールできる場合、ドラッグ中に上下の端へ寄せると、枠の中をスクロールする
                     const panel = e.currentTarget;
                     if (panel.scrollHeight <= panel.clientHeight) return;
                     const rect = panel.getBoundingClientRect();
                     const edge = 48;
                     if (e.clientY - rect.top < edge) panel.scrollTop -= 14;
                     else if (rect.bottom - e.clientY < edge) panel.scrollTop += 14;
                  }}
               >
                  <h4 className="font-bold text-sm text-gray-700 mb-3 border-l-4 border-[#2c5f4e] pl-2">🏸 コート配置状況 (空きコートにカードをドロップ、またはタップで配置)</h4>
                  <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
                     {Array.from({ length: config.courts }).map((_, i) => {
                        const courtNum = i + 1;
                        const activeMatch = getActiveMatchForCourt(courtNum);
                        
                        let cardBgClass = 'bg-white border-dashed border-gray-300 hover:border-emerald-400';
                        let badgeLabel = '要コール';
                        let badgeBgClass = 'bg-yellow-100 text-yellow-800 border-yellow-300';

                        if (activeMatch) {
                           if (activeMatch.status === 'calling') {
                              cardBgClass = 'bg-yellow-50/80 border-yellow-400 shadow-sm';
                              badgeLabel = 'コール';
                              badgeBgClass = 'bg-yellow-500 text-white animate-pulse';
                           } else if (activeMatch.status === 'recepted' || activeMatch.status === 'in_progress') {
                              cardBgClass = 'bg-blue-50/80 border-blue-400 shadow-sm';
                              badgeLabel = '試合受付';
                              badgeBgClass = 'bg-blue-600 text-white';
                           } else if (activeMatch.status === 'completed') {
                              cardBgClass = 'bg-green-50/80 border-green-500 shadow-sm';
                              badgeLabel = 'スコア済';
                              badgeBgClass = 'bg-green-600 text-white';
                           }
                        }

                        const isDropTarget = !activeMatch && tapMoveSelection && tapMoveSelection.kind === 'match';
                        // このコートの「原則の担当クラス」（クラス別メインコート設定より）
                        const ownerCls = config.classes.find(c => (config.mainCourts?.[c] || []).includes(courtNum));
                        const ownerColor = ownerCls ? getClassCourtColor(config.classes, ownerCls) : null;
                        // ドラッグ中／タップ選択中の試合があれば、そのクラスにとってここが
                        // 担当コートかどうかで色分けし、オペレーターが配置先を判断しやすくする
                        const activeSelectedMatchId = draggingMatchId || (tapMoveSelection && tapMoveSelection.kind === 'match' ? tapMoveSelection.id : null);
                        const activeSelectedMatch = activeSelectedMatchId ? matches.find(x => x.id === activeSelectedMatchId) : null;
                        let dragHighlightClass = '';
                        if (!activeMatch && activeSelectedMatch) {
                           if (ownerCls === activeSelectedMatch.cls) {
                              dragHighlightClass = `${ownerColor.soft} ${ownerColor.border} ring-4 ${ownerColor.ring} ring-offset-1`;
                           } else if (ownerCls) {
                              dragHighlightClass = 'opacity-40';
                           } else if (isDropTarget) {
                              dragHighlightClass = 'bg-indigo-50 border-indigo-400';
                           }
                        }
                        return (
                           <div
                              key={`court-card-${courtNum}`}
                              className={`rounded-xl border-2 p-3 transition-all min-h-[180px] flex flex-col justify-between relative ${cardBgClass} ${dragHighlightClass}`}
                              onDragOver={handleDragOver}
                              onDrop={(e) => handleCourtDrop(e, courtNum)}
                              onClick={!activeMatch ? handleCourtZoneTap(courtNum) : undefined}
                           >
                              {ownerCls && (
                                 <span className={`absolute -top-2 left-3 text-[10px] font-bold px-1.5 py-0.5 rounded shadow-xs ${ownerColor.chipBg} ${ownerColor.chipText}`}>
                                    {ownerCls} 優先
                                 </span>
                              )}
                              <div className="flex justify-between items-center border-b pb-1 mb-2">
                                 <div className="flex items-center gap-2">
                                    <span className="font-extrabold text-base text-gray-700">第 {courtNum} コート</span>
                                    {activeMatch && activeMatch.status !== 'calling' && (
                                       <span className="text-red-600 font-bold text-sm">
                                          {activeMatch.status === 'completed' ? '試合済' : (activeMatch.status === 'recepted' ? 'コール済' : '試合中')}
                                       </span>
                                    )}
                                 </div>
                                 {activeMatch && (
                                    <div className="flex items-center gap-1.5">
                                       {activeMatch.status === 'calling' && (
                                          <button
                                            onClick={() => setCallAnnouncement({ match: activeMatch, courtNum })}
                                            className="text-xs bg-yellow-500 hover:bg-yellow-600 text-white font-bold px-2.5 py-1 rounded shadow-xs"
                                          >
                                             コール
                                          </button>
                                       )}
                                       {activeMatch.status === 'recepted' && (
                                          <button
                                            onClick={() => handleMatchStatusChange(activeMatch.id, 'in_progress')}
                                            className="text-xs bg-blue-600 hover:bg-blue-700 text-white font-bold px-2.5 py-1 rounded shadow-xs"
                                          >
                                             試合受付
                                          </button>
                                       )}
                                       {activeMatch.status === 'in_progress' && (
                                          <button
                                            onClick={() => openScoreModal(activeMatch)}
                                            className="text-xs bg-green-600 hover:bg-green-700 text-white font-bold px-2.5 py-1 rounded shadow-xs"
                                          >
                                             スコア入力
                                          </button>
                                       )}
                                       {activeMatch.status === 'completed' && (
                                          <button
                                            onClick={() => openScoreModal(activeMatch)}
                                            className="text-xs bg-green-600 hover:bg-green-700 text-white font-bold px-2.5 py-1 rounded shadow-xs"
                                          >
                                             スコア修正
                                          </button>
                                       )}
                                       <button
                                         onClick={() => handleStepBackStatus(activeMatch.id)}
                                         title="ひとつ前の状態に戻す"
                                         className="text-xs bg-gray-100 hover:bg-gray-200 text-gray-600 font-bold px-2.5 py-1 rounded shadow-xs flex items-center gap-1"
                                       >
                                          <IconUndo /> 戻る
                                       </button>
                                    </div>
                                 )}
                              </div>

                              {activeMatch ? (
                                 <div 
                                   draggable={activeMatch.status === 'calling'}
                                   onDragStart={(e) => activeMatch.status === 'calling' && handleMatchDragStart(e, activeMatch.id)}
                                   onDragEnd={handleMatchDragEnd}
                                   className={`p-2 rounded border bg-white shadow-xs ${(activeMatch.status === 'in_progress' || activeMatch.status === 'recepted') ? 'cursor-not-allowed border-blue-300' : activeMatch.status === 'calling' ? 'cursor-move' : ''}`}
                                 >
                                    <div className="text-xs font-bold text-gray-500 mb-1 flex items-center gap-1.5">
                                       {typeof activeMatch.matchNo === 'number' && (
                                          <span className="font-mono font-extrabold bg-slate-700 text-white px-1.5 py-0.5 rounded inline-flex items-baseline gap-0.5">
                                             <span className="text-[8px]">第</span><span className="text-sm text-red-400">{activeMatch.matchNo}</span><span className="text-[8px]">試合</span>
                                          </span>
                                       )}
                                       <span>({activeMatch.cls}) {activeMatch.matchType === 'tournament' ? activeMatch.group : `グループ${activeMatch.group}`}</span>
                                    </div>
                                    <div className="font-bold text-base truncate">{getTeamNameWithClub(activeMatch.team1Id)}</div>

                                    <div className="text-sm text-center font-bold my-0.5">
                                       {activeMatch.status === 'completed' ? (
                                          <span className="text-green-700 bg-green-100 px-2 py-0.5 rounded font-extrabold">
                                             {getScoreDisplayText(activeMatch)}
                                          </span>
                                       ) : (
                                          <span className="text-gray-400 text-xs">vs</span>
                                       )}
                                    </div>

                                    <div className="font-bold text-base truncate">{getTeamNameWithClub(activeMatch.team2Id)}</div>

                                    {(() => {
                                       const ref = getRefereeForMatch(activeMatch);
                                       const hasSub = ref.substitutionNotes && ref.substitutionNotes.length > 0;
                                       return (
                                          <div className={`mt-2 pt-2 border-t text-sm space-y-1 ${ref.isManual ? 'bg-indigo-50 -mx-2 px-2 pb-1 rounded-b' : ''}`}>
                                             <div className="flex justify-between items-start gap-1">
                                                <div className="min-w-0">
                                                   <div className="truncate"><span className="text-gray-500 font-bold">👤 主・副審:</span> {ref.main}</div>
                                                   <div className="truncate"><span className="text-gray-500 font-bold">🚩 線審:</span> {ref.line}</div>
                                                   {ref.isManual && <div className="text-indigo-600 font-bold text-xs">✏️ 手動設定</div>}
                                                   {hasSub && ref.substitutionNotes.map((note, i) => (
                                                      <div key={i} className="text-amber-600 font-bold text-xs leading-snug">⚠️ {note}</div>
                                                   ))}
                                                </div>
                                                <button
                                                  onClick={() => setRefereeEditModal({ matchId: activeMatch.id })}
                                                  className="text-[11px] bg-white border border-gray-300 hover:bg-gray-50 text-gray-700 font-bold px-2 py-1 rounded shadow-xs whitespace-nowrap shrink-0"
                                                >
                                                   審判変更
                                                </button>
                                             </div>
                                          </div>
                                       );
                                    })()}
                                 </div>
                              ) : (
                                 <div className="text-center text-sm text-gray-400 py-6 font-medium">
                                    ここに試合をドロップ、またはタップで配置
                                 </div>
                              )}
                           </div>
                        );
                     })}
                  </div>
               </div>

               <div>
                  <div className="flex items-center justify-between gap-2 mb-3">
                     <h4 className="font-bold text-sm text-gray-700 border-l-4 border-blue-500 pl-2">📋 優先対戦リスト (待機中の試合)</h4>
                  </div>
                  <div
                    className="bg-white rounded-xl border p-4 shadow-sm max-h-[500px] overflow-y-auto lg:max-h-none lg:overflow-visible"
                    onDragOver={(e) => {
                      const container = e.currentTarget;
                      const rect = container.getBoundingClientRect();
                      const edge = 48;
                      if (e.clientY - rect.top < edge) {
                        container.scrollTop -= 18;
                      } else if (rect.bottom - e.clientY < edge) {
                        container.scrollTop += 18;
                      }
                    }}
                  >
                     {getListedWaitingMatches().length > 0 ? (
                        <div className="grid grid-cols-1 gap-3">
                           {getListedWaitingMatches().map((m, displayIndex) => {
                              const busyMap = getBusyTeamDetails();
                              const team1Busy = busyMap.get(String(m.team1Id));
                              const team2Busy = busyMap.get(String(m.team2Id));
                              const isAnyBusy = !!(team1Busy || team2Busy);
                              const busyShortLabel = (busy) => busy ? (busy.role === '試合進行中' ? '試合' : '審判') : null;
                              const busyTextClass = (busy) => busy ? (busy.role === '試合進行中' ? 'text-red-500 line-through' : 'text-blue-600 line-through') : 'text-gray-800';
                              const busyBadgeClass = (busy) => busy && busy.role === '試合進行中' ? 'bg-red-100 text-red-700' : 'bg-blue-100 text-blue-700';

                              // ブロックはしないが、次審判予定として青色で情報表示する
                              const predictedMap = getPredictedRefereeDetails();
                              const team1Predicted = !team1Busy ? predictedMap.get(String(m.team1Id)) : null;
                              const team2Predicted = !team2Busy ? predictedMap.get(String(m.team2Id)) : null;

                              const isSelected = tapMoveSelection && tapMoveSelection.kind === 'match' && tapMoveSelection.id === m.id;
                              // 受付が済んでいないペア（コートへ配置できない）。来場しない場合は、配置せずにここから棄権にできる
                              const uncheckedTeamIds = [m.team1Id, m.team2Id].filter(id => {
                                const ent = entries.find(e => String(e.id) === String(id));
                                return ent && !ent.checkedIn;
                              });
                              // 結果が入力されたコート向けに先頭へ並べた候補には、コート番号のラベルを付ける
                              const candidateCourt = getWaitingMatchPlan().courtByMatchId.get(m.id);
                              return (
                                <div
                                  key={m.id}
                                  draggable={!isAnyBusy}
                                  onDragStart={(e) => !isAnyBusy && handleMatchDragStart(e, m.id)}
                                  onDragEnd={handleMatchDragEnd}
                                  onClick={!isAnyBusy ? toggleTapSelect('match', m.id, `${getTeamNameWithClub(m.team1Id)} vs ${getTeamNameWithClub(m.team2Id)}`) : undefined}
                                  className={`border p-2.5 rounded-lg shadow-xs transition-all ${isAnyBusy ? 'bg-gray-100 opacity-60 cursor-not-allowed border-gray-300' : 'bg-gray-50 hover:border-blue-400 cursor-pointer sm:cursor-move hover:shadow-sm'} ${isSelected ? 'ring-2 ring-indigo-500 border-indigo-500' : ''}`}
                                >
                                   <div className="flex items-center gap-3 mb-1 flex-wrap">
                                      <span className="text-base font-mono font-extrabold bg-gray-200 px-1.5 py-0.5 rounded text-gray-700">#{displayIndex + 1}</span>
                                      {candidateCourt && <span className="text-xs font-bold bg-emerald-600 text-white px-2 py-1 rounded whitespace-nowrap">第{candidateCourt}コート向け</span>}
                                      <span className="text-sm font-bold text-blue-800">{m.cls} {m.matchType === 'tournament' ? m.group : `グループ${m.group}`}</span>
                                      {typeof m.matchNo === 'number' && (
                                         <span className="font-mono font-extrabold inline-flex items-baseline gap-0.5">
                                            <span className="text-xs">第</span><span className="text-lg text-red-600">{m.matchNo}</span><span className="text-xs">試合</span>
                                         </span>
                                      )}
                                   </div>
                                   <div className="grid items-center gap-x-2" style={{ gridTemplateColumns: 'minmax(0,1fr) 5.5rem 1.2rem minmax(0,1fr) 5.5rem' }}>
                                      <div className={`font-bold text-base truncate no-underline-children ${team1Predicted ? 'text-emerald-600' : busyTextClass(team1Busy)}`}>
                                         {getTeamNameWithClub(m.team1Id)}
                                      </div>
                                      <div className="flex justify-center">
                                         {team1Busy && <span className={`text-xs no-underline px-1.5 py-1 rounded font-bold whitespace-nowrap ${busyBadgeClass(team1Busy)}`}>{busyShortLabel(team1Busy)}(第{team1Busy.court}C)</span>}
                                         {team1Predicted && <span className="text-xs px-1.5 py-1 rounded font-bold whitespace-nowrap bg-emerald-100 text-emerald-700">次審判予定(第{team1Predicted.court}C)</span>}
                                      </div>
                                      <span className="text-xs text-gray-400 font-bold text-center">vs</span>
                                      <div className={`font-bold text-base truncate ${team2Predicted ? 'text-emerald-600' : busyTextClass(team2Busy)}`}>
                                         {getTeamNameWithClub(m.team2Id)}
                                      </div>
                                      <div className="flex justify-center">
                                         {team2Busy && <span className={`text-xs no-underline px-1.5 py-1 rounded font-bold whitespace-nowrap ${busyBadgeClass(team2Busy)}`}>{busyShortLabel(team2Busy)}(第{team2Busy.court}C)</span>}
                                         {team2Predicted && <span className="text-xs px-1.5 py-1 rounded font-bold whitespace-nowrap bg-emerald-100 text-emerald-700">次審判予定(第{team2Predicted.court}C)</span>}
                                      </div>
                                   </div>
                                   {uncheckedTeamIds.length > 0 && (
                                      <div className="mt-1.5 pt-1.5 border-t border-gray-200 text-xs space-y-1.5">
                                         <div className="font-bold text-amber-700">⚠️ 未受付のペアがいるため、コートへ配置できません（受付処理をするか、来場しない場合は棄権にしてください）</div>
                                         <div className="flex flex-wrap gap-1.5">
                                            {uncheckedTeamIds.map(id => (
                                               <button
                                                 key={`forfeit-${m.id}-${id}`}
                                                 type="button"
                                                 onClick={(e) => { e.stopPropagation(); confirmForfeitMatch(m, id); }}
                                                 className="bg-orange-500 hover:bg-orange-600 text-white font-bold px-2.5 py-1 rounded shadow-xs"
                                               >
                                                  {getTeamNameWithClub(id)} を棄権にする
                                               </button>
                                            ))}
                                         </div>
                                      </div>
                                   )}
                                   {isAnyBusy && (
                                      <div className="mt-1.5 pt-1.5 border-t border-gray-200 text-xs font-bold text-red-600">
                                         ⚠️ {[
                                            team1Busy && `${getTeamNameWithClub(m.team1Id)}が第${team1Busy.court}コートで${team1Busy.role === '試合進行中' ? '試合中' : '審判担当中'}`,
                                            team2Busy && `${getTeamNameWithClub(m.team2Id)}が第${team2Busy.court}コートで${team2Busy.role === '試合進行中' ? '試合中' : '審判担当中'}`
                                         ].filter(Boolean).join('／')}のため配置できません
                                      </div>
                                   )}
                                </div>
                              );
                           })}
                        </div>
                     ) : (
                        <div className="text-center text-gray-400 py-12">
                           {matches.length === 0 ? (
                              <div>
                                 <div>対戦カードがありません。</div>
                                 <button onClick={() => config.classes.forEach(c => generateLeagueMatches(c))} className="mt-2 bg-blue-600 text-white px-4 py-2 rounded text-xs font-bold shadow">
                                    対戦カードを一括生成
                                 </button>
                              </div>
                           ) : excludeUpperClasses && getSortedWaitingMatches().length > 0 ? (
                              <div>1部・2部を除くと、待機中の試合はありません。</div>
                           ) : (
                              <div>すべての試合がコート割り当て済み、または終了しています。</div>
                           )}
                        </div>
                     )}
                  </div>
               </div>
            </div>
          )}

          {adminTab === 'results' && (() => {
            const allTargetMatches = matches.filter(m => m.matchType === 'league' || m.matchType === 'tournament');
            // 「未実施（コート未配置・コール待ち）」の試合は結果として意味を持たず、件数も多く
            // 一覧が埋もれてしまうため、実際に試合が始まった（受付済以降の）ものだけを表示する
            const startedMatches = allTargetMatches.filter(m => m.status !== 'waiting' && m.status !== 'calling');
            const sorted = [...startedMatches].sort((a, b) => {
              const clsDiff = config.classes.indexOf(a.cls) - config.classes.indexOf(b.cls);
              if (clsDiff !== 0) return clsDiff;
              const typeDiff = (a.matchType === 'tournament' ? 1 : 0) - (b.matchType === 'tournament' ? 1 : 0);
              if (typeDiff !== 0) return typeDiff;
              return (a.matchNo || 0) - (b.matchNo || 0);
            });
            const durationStats = getGameDurationStats(allTargetMatches);
            const statusLabelMap = { waiting: '未実施', calling: 'コール済', recepted: 'コール済', in_progress: '試合中', completed: '完了' };
            const fmtTime = (iso) => iso ? new Date(iso).toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' }) : '-';
            // 選手名と所属を2段で表示する（所属は常に2行目に固定し、名前の途中で折り返さない）
            const renderTeamBlock = (teamId) => {
              const ent = entries.find(e => String(e.id) === String(teamId));
              if (!ent) return <div className="truncate text-center">未定</div>;
              return (
                <div className="text-center">
                  <div className="truncate">{ent.p1Name}・{ent.p2Name}</div>
                  {ent.club && <div className="text-xs text-gray-500 truncate">({ent.club})</div>}
                </div>
              );
            };

            return (
              <div>
                <h3 className="text-xl font-bold mb-4">試合結果明細</h3>

                <div className="bg-white border rounded-lg p-4 mb-6 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div className="text-sm text-gray-700">
                    <span className="font-bold">実績からの1ゲームの平均時間（試合受付〜スコア入力）: </span>
                    {durationStats.average !== null ? (
                      <span className="font-mono font-extrabold text-[#2c5f4e] text-base">{durationStats.average.toFixed(1)}分</span>
                    ) : (
                      <span className="text-gray-400">算出可能な試合結果がまだありません</span>
                    )}
                    <span className="text-xs text-gray-500 ml-2">（有効データ {durationStats.matchCount}試合・{durationStats.gameCount}ゲーム、棄権試合は除く）</span>
                  </div>
                  <button
                    onClick={handleApplyAverageMatchDuration}
                    disabled={durationStats.average === null}
                    className={`px-4 py-2 rounded font-bold text-sm shadow-sm whitespace-nowrap ${durationStats.average === null ? 'bg-gray-200 text-gray-400 cursor-not-allowed' : 'bg-[#2c5f4e] hover:bg-[#1f4236] text-white'}`}
                  >
                    この平均値をマスタ設定に反映する
                  </button>
                </div>

                <div className="bg-white rounded border overflow-hidden">
                  <table className="w-full text-sm text-left table-fixed">
                    <thead className="bg-gray-100 border-b">
                      <tr className="text-gray-500 font-bold">
                        <th className="p-3 w-14 text-center">クラス</th>
                        <th className="p-3 w-24 text-center">試合番号</th>
                        <th className="p-3 text-center">対戦カード</th>
                        <th className="p-3 w-20">結果</th>
                        <th className="p-3 w-14">状態</th>
                        <th className="p-3 w-16 text-right">開始</th>
                        <th className="p-3 w-16 text-right">終了</th>
                        <th className="p-3 w-16 text-right">所要</th>
                        <th className="p-3 w-20 text-center">操作</th>
                      </tr>
                    </thead>
                    <tbody>
                      {sorted.length === 0 ? (
                        <tr><td colSpan={9} className="p-6 text-center text-gray-400">まだ開始された試合がありません。</td></tr>
                      ) : sorted.map(m => {
                        const duration = getMatchDurationMinutes(m);
                        let resultText = '-';
                        if (m.status === 'completed') {
                          if (m.forfeitWinnerId) {
                            resultText = `不戦勝: ${getTeamNameWithClub(m.forfeitWinnerId)}`;
                          } else {
                            resultText = getScoreDisplayText(m) || '-';
                          }
                        }
                        return (
                          <tr key={m.id} className="border-b align-top">
                            <td className="p-3 font-bold text-gray-700 text-center break-words">{m.cls}</td>
                            <td className="p-3 font-mono text-center">
                              <div className="truncate">{typeof m.matchNo === 'number' ? `第${m.matchNo}試合` : '-'}</div>
                              <div className="text-xs text-gray-500 truncate">({m.matchType === 'tournament' ? m.group : `グループ${m.group}`})</div>
                            </td>
                            <td className="p-3">
                              <div className="flex items-center justify-center gap-3">
                                {renderTeamBlock(m.team1Id)}
                                <span className="text-gray-400 text-xs shrink-0">vs</span>
                                {renderTeamBlock(m.team2Id)}
                              </div>
                            </td>
                            <td className="p-3 font-bold break-words">{resultText}</td>
                            <td className="p-3 font-bold text-gray-700 break-words">{statusLabelMap[m.status] || m.status}</td>
                            <td className="p-3 text-right font-mono">{fmtTime(m.inProgressAt)}</td>
                            <td className="p-3 text-right font-mono">{fmtTime(m.completedAt)}</td>
                            <td className="p-3 text-right font-mono">{duration !== null ? `${duration.toFixed(1)}分` : '-'}</td>
                            <td className="p-3 text-center">
                              {m.status === 'completed' && (() => {
                                const locked = m.matchType === 'league' && !!getStartedTournamentMatch(m.cls);
                                return locked ? (
                                  <span className="text-xs text-gray-400 font-bold" title={`【${m.cls}】は決勝トーナメントの試合が始まっているため、予選の試合結果は修正できません。`}>修正不可</span>
                                ) : (
                                  <button
                                    onClick={() => openScoreModal(m)}
                                    className="text-xs bg-green-600 hover:bg-green-700 text-white font-bold px-2.5 py-1 rounded shadow-xs whitespace-nowrap"
                                  >
                                    スコア修正
                                  </button>
                                );
                              })()}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            );
          })()}

          {adminTab === 'resultsPdf' && (() => {
            const results = config.classes
              .map(cls => ({ cls, result: getClassFinalResult(cls) }))
              .filter(r => r.result);

            return (
              <div>
                <h3 className="text-xl font-bold mb-4">結果PDF（新聞掲載用）</h3>

                <div className="mb-6 flex items-center gap-4">
                  <button
                    onClick={() => window.print()}
                    disabled={results.length === 0}
                    className={`font-bold px-5 py-2.5 rounded shadow-sm ${results.length === 0 ? 'bg-gray-200 text-gray-400 cursor-not-allowed' : 'bg-[#2c5f4e] hover:bg-[#1f4236] text-white'}`}
                  >
                    🖨️ 印刷 / PDF保存
                  </button>
                  {results.length === 0 && (
                    <p className="text-sm text-gray-500">まだ決勝が終了しているクラスがありません。決勝トーナメントの優勝が決まると、ここに表示されます。</p>
                  )}
                </div>

                <div className="print-area bg-white border rounded-lg p-10 max-w-2xl mx-auto shadow-sm">
                  <div className="text-center mb-8">
                    <div className="text-xl font-bold">{config.title}</div>
                    <div className="text-sm mt-1">{config.date}　{config.venue}</div>
                  </div>
                  <div className="text-center text-lg font-bold border-b-2 border-gray-800 pb-2 mb-6">試合結果</div>

                  {results.length === 0 ? (
                    <p className="text-center text-gray-500">結果が確定しているクラスはまだありません。</p>
                  ) : (
                    <div className="space-y-6">
                      {results.map(({ cls, result }) => (
                        <div key={cls}>
                          <div className="font-bold text-base border-b border-gray-400 pb-1 mb-2">{cls}</div>
                          <div className="pl-4 space-y-1">
                            <div>優勝　{result.champion.p1Name}・{result.champion.p2Name}（{result.champion.club}）</div>
                            <div>準優勝　{result.runnerUp.p1Name}・{result.runnerUp.p2Name}（{result.runnerUp.club}）</div>
                            {/* 3位決定戦を行わなかった部は、準決勝で敗れた2組を同率3位として両方載せる */}
                            {result.thirdPlaces.map(team => (
                              <div key={team.id}>3位　{team.p1Name}・{team.p2Name}（{team.club}）</div>
                            ))}
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </div>
            );
          })()}

          {adminTab === 'certificates' && (() => {
            const certList = [];
            config.classes.forEach(cls => {
              const result = getClassFinalResult(cls);
              if (!result) return;
              certList.push({ cls, rankLabel: '優勝', team: result.champion });
              certList.push({ cls, rankLabel: '準優勝', team: result.runnerUp });
              // 3位決定戦を行わなかった部は、準決勝で敗れた2組の両方に3位（同率）の表彰状を出す
              result.thirdPlaces.forEach(team => certList.push({ cls, rankLabel: '3位', team }));
            });

            const isFullPrintLocked = LOCK_CERT_FULL_PRINT && config.certTemplate === 'badminton';

            // 個別印刷の内容。バドミントン記念柄は「名前等のみ」か「全体」を選べる（全体がロック中は名前等のみ）。それ以外のデザインは全体を印刷する
            const customLayout = config.certTemplate === 'badminton' ? (isFullPrintLocked ? 'overlay' : customCert.layout) : 'all';
            const customCopies = Math.min(10, Math.max(1, parseInt(customCert.copies, 10) || 1));
            const customCertItem = { cls: customCert.clsLabel, rankLabel: customCert.rankLabel, team: { p1Name: customCert.p1Name, p2Name: customCert.p2Name, club: customCert.club } };
            const canPrintCustom = !!(customCert.clsLabel.trim() && customCert.rankLabel.trim() && customCert.p1Name.trim());
            // 表彰状の表示の種類（個別印刷のときは、選んだ印刷の種類で描く）
            const certViewMode = certPrintMode === 'custom' ? customLayout : certPrintMode;

            // 個別印刷で選べる組：そのクラスの決勝トーナメント進出組（決勝の枠に入っている組、または決勝の対戦カードに出てくる組）
            const getQualifiedTeams = (cls) => {
              const inTournament = new Set();
              matches.forEach(m => {
                if (m.cls === cls && m.matchType === 'tournament') { inTournament.add(String(m.team1Id)); inTournament.add(String(m.team2Id)); }
              });
              return entries
                .filter(e => e.cls === cls && ((e.tournamentPosition !== null && e.tournamentPosition !== undefined && e.tournamentPosition !== '') || inTournament.has(String(e.id))))
                .sort((a, b) => String(a.group || '').localeCompare(String(b.group || '')) || String(a.id).localeCompare(String(b.id)));
            };
            // 決勝の結果が出ている組には、選ぶときの目印として順位を添える
            const getResultMark = (cls, id) => {
              const result = getClassFinalResult(cls);
              if (!result) return '';
              if (String(result.champion?.id) === String(id)) return '【優勝】';
              if (String(result.runnerUp?.id) === String(id)) return '【準優勝】';
              if ((result.thirdPlaces || []).some(t => String(t.id) === String(id))) return '【3位】';
              return '';
            };
            const openCustomCert = () => {
              setCustomCert(prev => prev.cls ? prev : { ...prev, cls: config.classes[0] || '', clsLabel: config.classes[0] || '' });
              setCustomCertOpen(true);
            };
            const selectCustomTeam = (id) => {
              const e = entries.find(x => String(x.id) === String(id));
              setCustomCert(prev => e
                ? { ...prev, teamId: String(e.id), p1Name: e.p1Name || '', p2Name: e.p2Name || '', club: e.club || '' }
                : { ...prev, teamId: '' });
            };
            // 印刷する前に画面を閉じる（開いたままだと、画面内の見本が印刷のページ数に影響するため）。入力内容は残る
            const printCustomCert = () => {
              if (!canPrintCustom) return;
              setCustomCertOpen(false);
              setCertPrintMode('custom');
            };

            // 「令和8年12月6日(日)」形式から曜日を除き、数字の前に全角スペースを挟んだ
            // 「令和　8年　12月6日」形式に変換する（バドミントン記念柄テンプレート専用の日付表記）
            const formatBadmintonDate = (dateStr) => {
              const m = (dateStr || '').match(/令和(\d+)年(\d+)月(\d+)日/);
              if (!m) return dateStr || '';
              return `令和　${m[1]}年　${m[2]}月${m[3]}日`;
            };

            // マスタ設定「表彰状設定」の書体選択を、アプリに読み込み済みのWebフォントへ対応させる
            const badmintonCertFontFamily = {
              gothic: "'Noto Sans JP', sans-serif",
              mincho: "'Noto Serif JP', serif",
              brush: "'Yuji Syuku', serif",
            }[config.certFont] || "'Noto Sans JP', sans-serif";

            // 選択書体は数字（半角）以外の全文字に適用する。装飾書体は数字の字形が
            // 崩れて読みにくくなるため、数字部分だけ標準書体のスパンに分けて出力する
            const withStandardDigits = (text) => {
              const parts = String(text ?? '').split(/(\d+)/g);
              return parts.map((part, i) => (
                /^\d+$/.test(part)
                  ? <span key={i} className="cert-badmin-standard-num">{part}</span>
                  : <React.Fragment key={i}>{part}</React.Fragment>
              ));
            };

            const renderBadmintonCert = ({ cls, rankLabel, team }, idx) => (
              <div
                key={`badmin-${cls}-${rankLabel}-${idx}`}
                className={`cert-page-badmin shadow-md mb-8 mx-auto ${certViewMode === 'base' ? 'cert-mode-base' : certViewMode === 'overlay' ? 'cert-mode-overlay' : ''}`}
                style={{ maxWidth: 640, backgroundImage: certViewMode === 'overlay' ? 'none' : `url(${certBadmintonBg})`, '--cert-badmin-font': badmintonCertFontFamily }}
              >
                <div className="cert-badmin-class">{withStandardDigits(cls)}</div>
                <div className="cert-badmin-rank">{rankLabel}</div>
                {/* 個別印刷で2人目の名前を空にしたときは、1人分だけ載せる */}
                <div className="cert-badmin-pair-names">{withStandardDigits(team.p1Name)}<span className="cert-badmin-honorific">様</span>{team.p2Name ? <>・{withStandardDigits(team.p2Name)}<span className="cert-badmin-honorific">様</span></> : null}</div>
                {team.club && <div className="cert-badmin-club">（{withStandardDigits(team.club)}）</div>}
                <hr className="cert-badmin-rule" />
                <p className="cert-badmin-body">
                  貴方は{withStandardDigits(config.title)}<br />
                  において頭著の成績を収められました<br />
                  よってその栄誉をたたえこれを賞します
                </p>
                <div className="cert-badmin-date">{withStandardDigits(formatBadmintonDate(config.date))}</div>
                <div className="cert-badmin-org">{withStandardDigits(config.orgName)}</div>
                <div className="cert-badmin-chief"><span className="cert-badmin-chief-label">会長</span>{withStandardDigits(config.chiefName || '○○　○○')}</div>
                {config.sealImageUrl ? (
                  <img src={config.sealImageUrl} alt="印鑑" className="cert-badmin-seal" style={{ objectFit: 'contain' }} />
                ) : null}
              </div>
            );

            const renderCert = ({ cls, rankLabel, team }, idx) => (
              <div key={`${cls}-${rankLabel}-${idx}`} className="cert-page shadow-md mb-8 mx-auto" style={{ maxWidth: 900 }}>
                <div className="cert-frame-gold">
                  <span className="cert-corner cert-corner-tl"></span>
                  <span className="cert-corner cert-corner-tr"></span>
                  <span className="cert-corner cert-corner-bl"></span>
                  <span className="cert-corner cert-corner-br"></span>
                </div>
                <div className="cert-frame-inner">
                  <h2 className="cert-title">表彰状</h2>
                  <div className="cert-body-block">
                    <p className="cert-recipient">{team.p1Name}{team.p2Name ? `・${team.p2Name}` : ''}{team.club && <span className="cert-club">（{team.club}）</span>}<span className="cert-hon">殿</span></p>
                    <p className="cert-body">
                      あなたがたは {config.title}<br />
                      {cls}において<span className="cert-rank-word">{rankLabel}</span>の栄誉に輝かれました<br />
                      よってここにこれを表彰します
                    </p>
                  </div>
                  <div className="cert-foot">
                    <p className="cert-tournament">主催　{config.orgName}<br />会場　{config.venue}</p>
                    <div className="cert-issuer">
                      <p className="cert-date">{config.date}</p>
                      <p className="cert-org">{config.orgName}</p>
                      <p className="cert-chief">会長　{config.chiefName || '○○　○○'}</p>
                      {config.sealImageUrl ? (
                        <img src={config.sealImageUrl} alt="印鑑" className="cert-seal-svg" style={{ objectFit: 'contain' }} />
                      ) : null}
                    </div>
                  </div>
                </div>
              </div>
            );

            // 表彰状は、ペアの2人にそれぞれ渡すため、同じものを2部ずつ続けて印刷する（画面のプレビューは1部ずつ）。
            // ベース印刷は、名前等を抜くとどの賞状も同じ内容になるため、1部（1枚）だけ出力する
            const CERT_COPIES = 2;
            const printList = certPrintMode === 'custom' ? Array(customCopies).fill(customCertItem)
              // ベース印刷は名前等を抜くので、決勝の結果が出る前でも（中身の無い賞状1件で）印刷できる
              : certPrintMode === 'base' ? [certList[0] || { cls: '', rankLabel: '', team: { p1Name: '', p2Name: '', club: '' } }]
              : certPrintMode ? certList.flatMap(cert => Array(CERT_COPIES).fill(cert))
              : certList;
            const certCountText = `${certList.length}件×${CERT_COPIES}部＝${certList.length * CERT_COPIES}枚`;

            const isFullPrintDisabled = isFullPrintLocked || certList.length === 0;

            return (
              <div>
                <h3 className="text-xl font-bold mb-4">表彰状</h3>
                <div className="mb-6 flex flex-wrap items-center gap-4">
                  <button
                    onClick={() => setCertPrintMode('all')}
                    disabled={isFullPrintDisabled}
                    title={isFullPrintLocked ? '今回はロックしています。「ベース印刷」と「本印刷」を使ってください' : undefined}
                    className={`font-bold px-5 py-2.5 rounded shadow-sm flex items-center gap-2 ${isFullPrintDisabled ? 'bg-gray-200 text-gray-400 cursor-not-allowed' : 'bg-[#2c5f4e] hover:bg-[#1f4236] text-white'}`}
                  >
                    {isFullPrintLocked ? '🔒' : '🖨️'} 印刷 / PDF保存
                  </button>
                  {config.certTemplate === 'badminton' && (
                    <>
                      <button
                        onClick={() => setCertPrintMode('base')}
                        title="クラス名・入賞名・選手名・所属名を抜いた、用紙のベース（背景と定型文）だけを印刷します（決勝の結果が出る前でも印刷できます）"
                        className="font-bold px-5 py-2.5 rounded shadow-sm flex items-center gap-2 bg-white border border-[#2c5f4e] text-[#2c5f4e] hover:bg-gray-50"
                      >
                        🖨️ ベース印刷（名前等なし）
                      </button>
                      <button
                        onClick={() => setCertPrintMode('overlay')}
                        disabled={certList.length === 0}
                        title="ベース印刷した用紙に重ねて、クラス名・入賞名・選手名・所属名だけを印刷します"
                        className={`font-bold px-5 py-2.5 rounded shadow-sm flex items-center gap-2 ${certList.length === 0 ? 'bg-gray-200 text-gray-400 cursor-not-allowed' : 'bg-white border border-[#2c5f4e] text-[#2c5f4e] hover:bg-gray-50'}`}
                      >
                        🖨️ 本印刷（名前等のみ）
                      </button>
                    </>
                  )}
                  {/* 決勝の結果が出る前でも使えるよう、常に押せるようにする */}
                  <button
                    onClick={openCustomCert}
                    title="クラス・順位・組を選び（名前等は手で直せます）、1件だけ印刷します"
                    className="font-bold px-5 py-2.5 rounded shadow-sm flex items-center gap-2 bg-white border border-[#2c5f4e] text-[#2c5f4e] hover:bg-gray-50"
                  >
                    🖨️ 個別印刷（選んで印刷）
                  </button>
                  {certList.length === 0 ? (
                    <p className="text-sm text-gray-500">まだ決勝が終了しているクラスがありません。決勝トーナメントの優勝・準優勝が決まると、ここに表示されます（3位の賞状も追加されます。3位決定戦を実施しなかった部は、準決勝で敗れた2組が同率3位です）。{config.certTemplate === 'badminton' ? '「ベース印刷」は、結果が出る前でも印刷できます。' : ''}「個別印刷」では、クラス・順位・組を選んで（名前等は手で直せます）1件だけ印刷できます。</p>
                  ) : config.certTemplate === 'badminton' ? (
                    <p className="text-sm text-gray-500">A4縦向きで、賞状ごとに改ページして印刷します（{certCountText}）。ペアの2人にそれぞれ渡すため、同じ表彰状を{CERT_COPIES}部ずつ続けて印刷します（画面の表示は1部ずつです）。先に「ベース印刷」で、クラス名・入賞名・選手名・所属名を抜いた用紙をつくり、その用紙に「本印刷」で、抜いた項目だけを重ねて印刷できます。「ベース印刷」は1部（1枚）だけ出力するため、必要な枚数（{certList.length * CERT_COPIES}枚）は印刷の画面の部数で指定してください。デザインはマスタ設定の「表彰状設定」で変更できます。「個別印刷」では、クラス・順位・組を選んで（名前等は手で直せます）1件だけ印刷できます。</p>
                  ) : (
                    <p className="text-sm text-gray-500">A4横向きで、賞状ごとに改ページして印刷します（{certCountText}）。ペアの2人にそれぞれ渡すため、同じ表彰状を{CERT_COPIES}部ずつ続けて印刷します（画面の表示は1部ずつです）。発行団体名・代表者名・印鑑画像はマスタ設定の「表彰状設定」で変更できます。「個別印刷」では、クラス・順位・組を選んで（名前等は手で直せます）1件だけ印刷できます。</p>
                  )}
                </div>
                <div className={`certificate-print-area print-area bg-gray-100 p-6 rounded-lg ${config.certTemplate === 'badminton' ? 'cert-portrait' : ''}`}>
                  {certList.length === 0 && certPrintMode !== 'custom' && certPrintMode !== 'base' ? (
                    <p className="text-center text-gray-400 py-16">結果が確定しているクラスはまだありません。</p>
                  ) : config.certTemplate === 'badminton' ? printList.map(renderBadmintonCert) : printList.map(renderCert)}
                </div>

                {customCertOpen && (() => {
                  const teams = customCert.cls ? getQualifiedTeams(customCert.cls) : [];
                  const inputCls = 'w-full border rounded px-3 py-2 text-base';
                  return (
                    <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4">
                      <div className="bg-white rounded-xl shadow-xl w-full max-w-4xl max-h-[92vh] overflow-y-auto p-6">
                        <h4 className="text-lg font-bold mb-4">🖨️ 表彰状の個別印刷</h4>
                        <div className="flex flex-col md:flex-row gap-6">
                          <div className="flex-1 space-y-4">
                            <div>
                              <div className="text-sm font-bold text-gray-700 mb-1">クラス</div>
                              <select
                                className={inputCls}
                                value={customCert.cls}
                                onChange={e => { const v = e.target.value; setCustomCert(prev => ({ ...prev, cls: v, clsLabel: v, teamId: '' })); }}
                              >
                                {config.classes.map(c => <option key={c} value={c}>{c}</option>)}
                              </select>
                              <input className={`${inputCls} mt-1.5`} value={customCert.clsLabel} placeholder="表彰状に載せるクラス名" onChange={e => { const v = e.target.value; setCustomCert(prev => ({ ...prev, clsLabel: v })); }} />
                            </div>
                            <div>
                              <div className="text-sm font-bold text-gray-700 mb-1">順位</div>
                              <div className="flex gap-2 mb-1.5">
                                {['優勝', '準優勝', '3位'].map(r => (
                                  <button
                                    key={r}
                                    type="button"
                                    onClick={() => setCustomCert(prev => ({ ...prev, rankLabel: r }))}
                                    className={`px-4 py-1.5 rounded border font-bold text-sm ${customCert.rankLabel === r ? 'bg-[#2c5f4e] text-white border-[#2c5f4e]' : 'bg-white text-gray-700 hover:bg-gray-50'}`}
                                  >
                                    {r}
                                  </button>
                                ))}
                              </div>
                              <input className={inputCls} value={customCert.rankLabel} placeholder="表彰状に載せる順位" onChange={e => { const v = e.target.value; setCustomCert(prev => ({ ...prev, rankLabel: v })); }} />
                            </div>
                            <div>
                              <div className="text-sm font-bold text-gray-700 mb-1">組（決勝トーナメント進出組）</div>
                              <select className={inputCls} value={customCert.teamId} onChange={e => selectCustomTeam(e.target.value)}>
                                <option value="">{teams.length ? '選んでください' : 'このクラスには、まだ決勝トーナメントに進んだ組がいません'}</option>
                                {teams.map(e => (
                                  <option key={e.id} value={String(e.id)}>
                                    {getResultMark(customCert.cls, e.id)}{e.group ? `${e.group}グループ　` : ''}{e.p1Name}・{e.p2Name}（{e.club}）
                                  </option>
                                ))}
                              </select>
                              <div className="text-xs text-gray-500 mt-1">組を選ぶと、下の名前・所属に入ります。表彰状に載せる前に、手で直せます（エントリーの登録内容は変わりません）。</div>
                            </div>
                            <div className="grid grid-cols-2 gap-2">
                              <div>
                                <div className="text-sm font-bold text-gray-700 mb-1">選手名（1人目）</div>
                                <input className={inputCls} value={customCert.p1Name} onChange={e => { const v = e.target.value; setCustomCert(prev => ({ ...prev, p1Name: v })); }} />
                              </div>
                              <div>
                                <div className="text-sm font-bold text-gray-700 mb-1">選手名（2人目）</div>
                                <input className={inputCls} value={customCert.p2Name} onChange={e => { const v = e.target.value; setCustomCert(prev => ({ ...prev, p2Name: v })); }} />
                              </div>
                            </div>
                            <div>
                              <div className="text-sm font-bold text-gray-700 mb-1">所属（空にすると載せません）</div>
                              <input className={inputCls} value={customCert.club} onChange={e => { const v = e.target.value; setCustomCert(prev => ({ ...prev, club: v })); }} />
                            </div>
                            <div className="flex flex-wrap items-end gap-4">
                              <div>
                                <div className="text-sm font-bold text-gray-700 mb-1">部数</div>
                                <input type="number" min="1" max="10" className="w-24 border rounded px-3 py-2 text-base" value={customCert.copies} onChange={e => { const v = e.target.value; setCustomCert(prev => ({ ...prev, copies: v })); }} />
                              </div>
                              {config.certTemplate === 'badminton' && (
                                <div className="space-y-1 text-sm">
                                  <label className="flex items-center gap-2 cursor-pointer">
                                    <input type="radio" checked={customLayout === 'overlay'} onChange={() => setCustomCert(prev => ({ ...prev, layout: 'overlay' }))} />
                                    名前等のみ（ベース印刷した用紙に重ねる）
                                  </label>
                                  <label className={`flex items-center gap-2 ${isFullPrintLocked ? 'text-gray-400 cursor-not-allowed' : 'cursor-pointer'}`} title={isFullPrintLocked ? '今回はロックしています' : undefined}>
                                    <input type="radio" disabled={isFullPrintLocked} checked={customLayout === 'all'} onChange={() => setCustomCert(prev => ({ ...prev, layout: 'all' }))} />
                                    全体（背景・定型文も）{isFullPrintLocked ? '🔒' : ''}
                                  </label>
                                </div>
                              )}
                            </div>
                          </div>
                          {config.certTemplate === 'badminton' && (
                            <div className="shrink-0" style={{ width: 300 }}>
                              <div className="text-sm font-bold text-gray-700 mb-1">見本</div>
                              {/* 文字の大きさには下限があり、小さく描くと実際の配置と変わってしまうため、印刷と同じ幅（A4縦＝794px）で描いてから縮める */}
                              <div className="overflow-hidden border rounded" style={{ width: 300, height: Math.round(300 * 1491 / 1055) }}>
                                <div className="cert-preview-full" style={{ width: 794, transform: `scale(${300 / 794})`, transformOrigin: 'top left' }}>
                                  {renderBadmintonCert(customCertItem, 'preview')}
                                </div>
                              </div>
                            </div>
                          )}
                        </div>
                        <div className="flex justify-end gap-3 mt-6">
                          <button type="button" onClick={() => setCustomCertOpen(false)} className="px-5 py-2.5 rounded border font-bold text-gray-700 hover:bg-gray-50">閉じる</button>
                          <button
                            type="button"
                            onClick={printCustomCert}
                            disabled={!canPrintCustom}
                            className={`px-5 py-2.5 rounded font-bold ${canPrintCustom ? 'bg-[#2c5f4e] hover:bg-[#1f4236] text-white' : 'bg-gray-200 text-gray-400 cursor-not-allowed'}`}
                          >
                            🖨️ 印刷（{customCopies}部）
                          </button>
                        </div>
                      </div>
                    </div>
                  );
                })()}
              </div>
            );
          })()}

          {adminTab === 'data' && (
            <div className="space-y-8">
              <h3 className="text-3xl font-extrabold border-b pb-3 flex items-center gap-2 text-slate-800">
                 <IconDatabase /> データ管理
              </h3>

              <div className="bg-white border-2 rounded-xl p-6 shadow-sm space-y-8">
                 {/* 0. 本番DB／テストDBの切替 */}
                 <div>
                    <h4 className="font-extrabold text-xl text-gray-800 mb-2 flex items-center gap-2">
                       🧪 データベースの切替（本番 / テスト）
                    </h4>
                    <p className="text-base text-gray-600 mb-4 font-medium">
                       テスト用のデータベースに切り替えて、エントリー登録・ドロー・試合進行などを本番データに影響なく試せます。切り替えはこの端末（ブラウザ）だけに効き、他の端末や公開サイトの利用者は本番DBのままです。切替後は画面が再読み込みされ、管理者ログインが外れます。
                    </p>
                    <div className="flex items-center gap-4 flex-wrap bg-gray-50 p-5 rounded-lg border">
                       <span className="font-extrabold text-base text-gray-800">現在の接続先：</span>
                       <span className={`font-extrabold text-base px-3 py-1 rounded ${isTestDb ? 'bg-red-100 text-red-700' : 'bg-emerald-100 text-emerald-800'}`}>{isTestDb ? 'テストDB' : '本番DB'}</span>
                       {isSupabaseConfigured ? (
                          <button
                            type="button"
                            onClick={() => handleSwitchDb(!isTestDb)}
                            className={`font-bold text-base py-2 px-5 rounded-lg shadow-md text-white transition-colors ${isTestDb ? 'bg-emerald-700 hover:bg-emerald-800' : 'bg-red-600 hover:bg-red-700'}`}
                          >
                            {isTestDb ? '本番DBに戻す' : 'テストDBに切り替える'}
                          </button>
                       ) : (
                          <span className="text-sm text-gray-500 font-medium">（データベース未接続のため切り替えできません）</span>
                       )}
                    </div>
                 </div>

                 {/* 1. データの退避・復元 (ローカル) */}
                 <div>
                    <h4 className="font-extrabold text-xl text-gray-800 mb-2 flex items-center gap-2">
                       💾 データの退避・復元 (ローカルバックアップ)
                    </h4>
                    <p className="text-base text-gray-600 mb-4 font-medium">
                       現在の設定・エントリー・試合結果・審判割り当てデータをJSONファイルとしてパソコンに保存（退避）したり、保存したファイルから復元できます。
                    </p>

                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-5 bg-gray-50 p-5 rounded-lg border">
                       <div className="bg-white p-5 rounded-lg border shadow-xs space-y-3 flex flex-col justify-between">
                          <div>
                             <span className="font-extrabold text-base text-gray-800 block mb-1">① データをローカルに退避 (ダウンロード)</span>
                             <p className="text-sm text-gray-600 font-medium">現在の全状態をファイル（.json）として保存します。</p>
                          </div>
                          <button
                            onClick={() => handleExportBackup()}
                            className="w-full bg-emerald-700 hover:bg-emerald-800 text-white font-bold text-base py-3 px-4 rounded-lg shadow-md flex items-center justify-center gap-2 transition-colors"
                          >
                             📥 バックアップファイルを保存（退避）
                          </button>
                       </div>

                       <div className="bg-white p-5 rounded-lg border shadow-xs space-y-3 flex flex-col justify-between">
                          <div>
                             <span className="font-extrabold text-base text-gray-800 block mb-1">② 保存ファイルから復元 (アップロード)</span>
                             <p className="text-sm text-gray-600 font-medium">退避したJSONファイルを読み込み、データを全上書き復元します。</p>
                          </div>
                          <label className="w-full bg-blue-600 hover:bg-blue-700 text-white font-bold text-base py-3 px-4 rounded-lg shadow-md flex items-center justify-center gap-2 cursor-pointer transition-colors">
                             📤 バックアップファイルを選択して復元
                             <input
                               type="file"
                               accept=".json"
                               onChange={handleImportBackup}
                               className="hidden"
                             />
                          </label>
                       </div>
                    </div>
                 </div>

                 {/* 2. クラス別テスト自動エントリー生成 */}
                 <div className="border-t-2 pt-6">
                    <h4 className="font-extrabold text-xl text-gray-800 mb-1 flex items-center gap-2">
                       ⚙️ テスト用自動エントリー生成 (クラス別)
                    </h4>
                    <p className="text-base text-gray-600 font-medium mb-1">
                       各クラスごとに指定した人数のテストエントリーを自動生成してデータベースに登録します。
                    </p>
                    <p className="text-sm font-bold text-red-600 mb-4 bg-red-50 p-2.5 rounded border border-red-200">
                       ⚠️ 注意: テストデータを生成すると、現在のエントリーおよび試合結果データは一度すべて自動的にクリア（初期化）されます。
                    </p>
                    <div className="space-y-4 bg-gray-50 p-5 rounded-lg border">
                       <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
                          {config.classes.map(cls => (
                             <div key={`test-gen-${cls}`} className="bg-white p-3.5 rounded-lg border flex flex-col items-center shadow-xs">
                                <span className="font-bold text-base text-[#2c5f4e] mb-1.5">{cls}</span>
                                <div className="flex items-center gap-1.5">
                                   <input
                                     type="number"
                                     min="0"
                                     max="50"
                                     className="w-20 p-2 border-2 border-gray-300 rounded text-center text-xl font-extrabold bg-white focus:ring-2 focus:ring-[#2c5f4e] outline-none"
                                     value={testGenCounts[cls] !== undefined ? testGenCounts[cls] : 12}
                                     onChange={e => setTestGenCounts({ ...testGenCounts, [cls]: parseInt(e.target.value) || 0 })}
                                     onFocus={e => e.target.select()}
                                   />
                                   <span className="text-base font-bold text-gray-700">組</span>
                                </div>
                             </div>
                          ))}
                       </div>
                       <div className="flex justify-end pt-2">
                          <button
                            onClick={() => confirmDestructiveAction(
                              "テストデータ生成の確認",
                              "テストデータを生成すると、現在のエントリーおよび試合結果データは一度すべて自動的にクリア（初期化）されます。",
                              handleGenerateTestData,
                              '生成'
                            )}
                            className="bg-indigo-600 hover:bg-indigo-700 text-white font-bold text-base px-6 py-3 rounded-lg shadow-md flex items-center gap-2 transition-colors"
                          >
                             <IconPlus /> テストデータ生成実行
                          </button>
                       </div>
                    </div>
                 </div>

                 {/* 2.5 表彰状のローカルテスト用：決勝結果のダミー作成 */}
                 <div className="border-t-2 pt-6">
                    <h4 className="font-extrabold text-xl text-gray-800 mb-1 flex items-center gap-2">
                       🏆 表彰状テスト（決勝結果をダミーで作成）
                    </h4>
                    <p className="text-base text-gray-600 font-medium mb-4">
                       実際に予選・決勝トーナメントを進行させなくても、選択したクラスの決勝（準決勝が存在する規模なら3位決定戦も）をランダムな結果で完了扱いにし、「表彰状」画面のデザイン・印刷を確認できます。決勝トーナメントの対戦カードがあるクラスは、実データ保護のため対象外です。作成したダミーは「ダミー結果を取り消す」で削除できます。
                    </p>
                    <div className="flex items-center gap-3 bg-gray-50 p-5 rounded-lg border">
                       <select
                         className="p-2 border-2 border-gray-300 rounded font-bold bg-white"
                         value={certTestClass || config.classes[0] || ''}
                         onChange={e => setCertTestClass(e.target.value)}
                       >
                          {config.classes.map(cls => <option key={cls} value={cls}>{cls}</option>)}
                       </select>
                       <button
                         onClick={() => confirmDestructiveAction(
                           "表彰状テストデータの作成確認",
                           `【${certTestClass || config.classes[0]}】の決勝（・3位決定戦）を、ランダムな結果で完了扱いにします。実際の大会結果ではないダミーデータです。`,
                           () => handleSimulateFinalForCertTest(certTestClass || config.classes[0]),
                           '作成'
                         )}
                         className="bg-purple-600 hover:bg-purple-700 text-white font-bold px-5 py-2.5 rounded-lg shadow-md flex items-center gap-2 transition-colors"
                       >
                          🧪 決勝結果をダミー作成
                       </button>
                       {matches.some(m => m.cls === (certTestClass || config.classes[0]) && isDummyFinalMatch(m)) && (
                         <button
                           onClick={() => handleRemoveDummyFinal(certTestClass || config.classes[0])}
                           className="bg-orange-500 hover:bg-orange-600 text-white font-bold px-5 py-2.5 rounded-lg shadow-md flex items-center gap-2 transition-colors"
                         >
                            ↩️ ダミー結果を取り消す
                         </button>
                       )}
                    </div>
                 </div>

                 {/* 3. 試合結果のみ削除 */}
                 <div className="border-t-2 pt-6">
                    <h4 className="font-extrabold text-xl text-amber-600 mb-2 flex items-center gap-2">
                       🔄 試合結果のみ初期化（削除）
                    </h4>
                    <p className="text-base text-gray-600 mb-4 font-medium">
                       エントリーデータ（登録組・グループ分け）は残したまま、「全試合結果・コート進行状態」と「決勝トーナメントの配置」を削除します。組み合わせをやり直したい時に使用してください。
                    </p>
                    <div className="bg-amber-50 border-2 border-amber-200 p-5 rounded-lg flex flex-col sm:flex-row justify-between items-start sm:items-center gap-4">
                       <span className="text-base font-bold text-amber-800">⚠️ 削除実行後はデータを元に戻せません</span>
                       <button
                         onClick={handleDeleteMatchResultsOnly}
                         className="bg-amber-600 hover:bg-amber-700 text-white font-bold text-base px-6 py-3 rounded-lg shadow-md flex items-center gap-2 whitespace-nowrap transition-colors"
                       >
                          <IconTrash /> 試合結果のみクリア
                       </button>
                    </div>
                 </div>

                 {/* 4. 全データ初期化（削除） */}
                 <div className="border-t-2 pt-6">
                    <h4 className="font-extrabold text-xl text-red-600 mb-2 flex items-center gap-2">
                       🗑️ 全データ初期化（削除）
                    </h4>
                    <p className="text-base text-gray-600 mb-4 font-medium">
                       現在登録されている「すべてのエントリーデータ」および「全試合結果・コート進行状態」を一括削除します。大会やり直し時やテスト終了時に使用してください。
                       <br />
                       <span className="text-sm text-gray-500">※「マスタ設定」（クラス・コート数・昼休み等の大会設定）は削除されず、そのまま残ります。</span>
                    </p>
                    <div className="bg-red-50 border-2 border-red-200 p-5 rounded-lg flex flex-col sm:flex-row justify-between items-start sm:items-center gap-4">
                       <span className="text-base font-bold text-red-800">⚠️ 削除実行後はデータを元に戻せません</span>
                       <button
                         onClick={handleDeleteAllEntries}
                         className="bg-red-600 hover:bg-red-700 text-white font-bold text-base px-6 py-3 rounded-lg shadow-md flex items-center gap-2 whitespace-nowrap transition-colors"
                       >
                          <IconTrash /> 全エントリー・全試合結果クリア
                       </button>
                    </div>
                 </div>
              </div>
            </div>
          )}

          {adminTab === 'manual' && (
            <div className="space-y-10">
              <h3 className="text-3xl font-extrabold border-b pb-3 flex items-center gap-2 text-slate-800">
                 📖 操作マニュアル（管理者向け）
              </h3>
              <p className="text-sm text-gray-500 -mt-6">参加者向けの案内は、トップ画面の「ご利用ガイド」をご覧ください。</p>

              {/* 1. 全体の流れ */}
              <div className="bg-white border-2 rounded-xl p-6 shadow-sm">
                 <h4 className="font-extrabold text-xl text-gray-800 mb-4 flex items-center gap-2">① 大会運営の全体の流れ</h4>
                 <div className="flex flex-wrap items-stretch gap-2">
                    {[
                      { label: '大会前', desc: 'マスタ設定・エントリー受付', color: 'bg-slate-600' },
                      { label: '当日受付', desc: '来場した組を受付処理', color: 'bg-blue-600' },
                      { label: '予選グループ分け', desc: 'ドロー編成でグループ編成', color: 'bg-emerald-600' },
                      { label: '予選リーグ進行', desc: 'コート進行・スコア入力', color: 'bg-emerald-700' },
                      { label: '決勝トーナメント', desc: 'ドロー編成→コート進行', color: 'bg-amber-600' },
                      { label: '大会終了', desc: '結果確認・データ退避', color: 'bg-gray-700' },
                    ].map((step, i, arr) => (
                      <React.Fragment key={step.label}>
                         <div className={`${step.color} text-white rounded-lg px-4 py-3 shadow-sm text-left flex-1 min-w-[130px]`}>
                            <div className="text-[10px] font-bold opacity-80 mb-0.5">STEP {i + 1}</div>
                            <div className="font-extrabold text-sm mb-0.5">{step.label}</div>
                            <div className="text-[11px] opacity-90">{step.desc}</div>
                         </div>
                         {i < arr.length - 1 && (
                            <div className="flex items-center justify-center text-gray-300 font-black text-xl px-0.5">➔</div>
                         )}
                      </React.Fragment>
                    ))}
                 </div>
              </div>

              {/* 2. メニューの役割 */}
              <div className="bg-white border-2 rounded-xl p-6 shadow-sm">
                 <h4 className="font-extrabold text-xl text-gray-800 mb-4 flex items-center gap-2">② 左メニュー各画面の役割</h4>
                 <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    {[
                      ['マスタ設定', '大会名・日程・コート数・決勝進出条件・出場クラス・エントリー受付開始日/締切・お知らせ・協賛企業・試合ルール（クラス×予選/決勝ごとのゲーム数・点数・MAX点数・デュース）など、大会全体の基本設定を行います。お知らせは入力どおりの改行でトップ画面に表示されます。協賛企業は五十音順の枠でトップ画面に表示されます。管理者パスワードの変更もここで行えます（「設定を保存」とは別に、専用のボタンで即時に変更されます）。参加費は区分ごと（一般・高校生まで・親子ペアなど、追加も可能）に金額を設定します。'],
                      ['エントリー管理', '登録されている全エントリーの一覧確認・編集・削除を行います。「Excelエクスポート」で全件をExcel（.xlsx）にダウンロードでき、「Excelインポート」でExcelファイルから一括登録できます（ID・パスワードはシステムが自動採番するため対象外。既存エントリーの更新は「編集」から個別に行います）。インポート時は列見出しの表記ゆれ・並び順の違いを自動判定したうえで「列の対応確認」画面が開くので、対応がおかしければプルダウンで修正してから反映できます。'],
                      ['受付処理', '大会当日、来場した組を「受付済」にします。ドロー編成（組み合わせ）は受付前の組も含む全エントリーが対象のため、受付の有無に関わらず事前に作成できます。「済」→「未」に戻す操作（受付取消）は誤タップ防止のため確認ダイアログが表示されます。「未受付のみ」にチェックを入れると、まだ受付していない組だけに絞り込めます。ドローは未受付でも作れますが、コートへ配置できるのは受付済の組だけです（未受付の組が含まれる試合をコートへ配置しようとすると「未受付エラー」が表示され、配置できません）。'],
                      ['ドロー編成', '予選リーグのグループ分けと、決勝トーナメントの枠配置・対戦カード生成を行います。予選リーグのグループ分けでは、「未割り当て」の列は左に固定され、グループを横スクロールしても常に表示されます（スマートフォンの幅では固定しません）。組をドラッグしたまま、グループの並びの左右の端へ寄せると、その方向へ横スクロールします。未受付の組も含めて組み合わせを作成でき（未受付の組には「未受付」と表示）、組のカードにはペア名・所属（2行）と、同じ所属から複数ペアが出る場合のクラブ内順位（◯番手）が表示されます。印刷は「リーグ戦表」「リーグ戦表(勝敗付)」「トーナメント表」の各ボタンからA4横で行えます（リーグ戦表の右下には、参加者が進行状況・対戦表を見られるポータルのQRコードが「進行状況・対戦表はコチラ」の見出しつきで印刷されます）（トーナメント表は用紙いっぱいに大きく印刷されます）。自動ランダム振り分けは1グループ4組を標準にグループ数を決めます（例：8組→2グループ、12組→3グループ）。予選は最大8グループ、決勝トーナメントは最大16枠に対応しており、予選順位からの自動反映では、枠が余って不戦勝（1回戦の免除）が出る場合、予選の成績（勝率→1試合あたりの得失点差→1試合あたりの総得点の順）が上位の組から優先して免除されます（グループごとに組数が違うため、勝ち数ではなく率で比べます）。5〜8グループでは、同じグループの2組が準決勝より前に当たらない範囲で、1位・2位それぞれの成績順にできるだけ近い配置にします。進出条件を「3位まで」にした部（進出組数が16組以内＝5グループまで）は、1位・2位・3位それぞれの成績順をシード順にして、同様に、同じグループの組が準決勝より前に当たらない範囲で、成績順に近い配置にします（1グループだけの場合は、3組が必ず当たるため、できるだけ後の回戦にします）。自動で配置したあとでも、手動で自由に変更できます（下の「決勝トーナメントの枠を手動で変えたい」を参照）。'],
                      ['シミュレーション', '現在の進行状況から、残り試合数や大会終了予定時刻をリアルタイムに試算します。画面の右端に1ゲームの時間（マスタ設定の値）が表示され、「計算値」ボタンを押すと、これまでの試合の実績（試合受付〜スコア入力の時間÷行ったゲーム数）から計算した値に置き換えて試算します（「設定値に戻す」で戻ります。マスタ設定は変わりません）。1試合の時間は、この1ゲームの時間（通常はマスタ設定の「1ゲームの平均所要時間」）に、試合ルール（クラスごとの予選・決勝）のゲーム数をかけて計算します（1ゲームのみ＝1、2セット先取＝2.5（2〜3ゲームの平均）、3ゲーム＝3。点数の違いは考えません）。基準時間は「手動」と「自動」から選べます。手動は、最初は試合開始時刻で、入力して変更でき、時間が経っても変わりません。自動は、現在の時刻になり、時間の経過に合わせて更新されます（手動に戻すと、手動の値に戻ります）。マスタ設定の昼休み時間帯を考慮するほか、決勝トーナメントは前の回戦の結果が出ないと次に進めない「勝ち上がり待ち」も加味して算出します（コート数を増やしても、この待ち時間より早くは終わりません）。決勝トーナメントの試合数は、終わった試合を差し引き、不戦勝の枠は数えません。3位決定戦は、対戦カードを生成すると数えます。「コートの使い方」で「コート固定」を選ぶと、各クラスがマスタ設定の「クラス別メインコート」だけを使う場合の、クラスごとの所要時間と終了予定、全体の終了予定（最も時間のかかるクラス）を確認できます。共用・固定のどちらも、コートが空くたびに次の試合を入れる形で数え、同じ組は2面で同時に試合できないことと、決勝トーナメントは前の試合の勝者が決まるまで次の試合を始められないことを考えます。メインコートの無いクラスは、どのクラスのメインコートでもないコートを一緒に使います（そのコートも無いと算出できません）。'],
                      ['コート進行・スコア', '各コートへの対戦カード割り当て、試合状況（コール・受付・進行中・完了）の管理、ゲーム別スコア入力・棄権（不戦勝）処理、公式スコアシートの印刷を行います。コールのあと「コール完了（試合受付へ）」を押すと「スコアシートを印刷しますか？」と確認が出て、「はい」を選んだときだけ印刷の画面が開きます（「いいえ」なら印刷せずに進みます）。画面上部の「スコアシート(白紙)印刷」から、選手名等を空欄にした手書き用スコアシートを印刷することもできます。パソコンなどの広い画面では、「コート配置状況」は画面の上部に固定され、下の優先対戦リストをスクロールしても、コートが見えたままになります（画面の高さに収まらないときは、コートの枠の中でスクロールします）。下の「優先対戦リスト」は、両ペアとも受付済で空いている試合が上に並びます。試合結果を入力すると、そのコートで続けて試合できる組（同じクラスの試合を優先し、直前の勝者・敗者＝次の審判予定のペアを含まない試合）が先頭に「第〇コート向け」と表示されます。複数のコートで結果が入っているときは、結果が入力された順に上から並びます。未受付のペアを含む試合や、他のコートで使用中の試合は後ろに下がります。'],
                      ['試合結果明細', '全試合の結果・状態を一覧表示し、試合受付〜スコア入力の実績所要時間と、行ったゲーム数から、1ゲームの平均時間を算出してマスタ設定へ反映できます。完了済みの試合は一覧から直接「スコア修正」ボタンでスコアを修正でき、順位表へ自動的に反映されます（予選を修正すると、確認のうえで、そのクラスの決勝トーナメントの配置を初期化します。決勝トーナメントが始まっているクラスの予選は修正できません）。'],
                      ['結果PDF', '各クラスの優勝・準優勝・3位（3位決定戦を実施しなかった部は、準決勝で敗れた2組を同率3位として両方）を、新聞社等への掲載用にA4形式でまとめます。ブラウザの印刷機能からPDF保存できます。'],
                      ['表彰状', '決勝が終了した各クラスの優勝・準優勝・3位（3位決定戦を実施した場合はその勝者。実施しなかった場合は、準決勝で敗れた2組が同率3位で、2組とも表彰状を出します。準決勝の片方が不戦勝で、負けた組が1組だけのときは、その組が3位）の表彰状を自動生成します（バドミントン記念柄はA4縦向き、それ以外はA4横向き）。ペアの2人にそれぞれ渡すため、「印刷 / PDF保存」と「本印刷」では同じ表彰状を2部ずつ出力します（印刷の画面の部数は1のままにしてください）。「ベース印刷」は1部（1枚）だけ出力するので、必要な枚数を印刷の画面の部数で指定してください。今回の大会では、バドミントン記念柄の「印刷 / PDF保存」はロックしています（🔒の表示。「ベース印刷」と「本印刷」を使ってください）。発行団体名・代表者名はマスタ設定の「表彰状設定」で変更できます。バドミントン記念柄では、「ベース印刷（名前等なし）」でクラス名・入賞名・選手名・所属名を抜いた用紙だけを先に印刷しておき、その用紙に「本印刷（名前等のみ）」で、抜いた項目だけを重ねて印刷することもできます。背景のグラフィックは、印刷の設定にかかわらず印刷されます。印鑑は、マスタ設定で印影画像をアップロードしたときだけ印刷されます（未登録の場合は何も印刷されません）。'],
                      ['データ管理', 'テストデータ生成、データのバックアップ／復元、試合結果や全データの初期化を行います。「表彰状テスト」では、予選・決勝トーナメントを実際に進行させなくても、選択したクラスの決勝結果をランダムなダミーデータで作成し、表彰状のデザイン確認ができます。「データベースの切替（本番 / テスト）」では、この端末だけ本番DBとテストDBを切り替えられます（詳しくは下の「よくある操作・困ったときは」をご覧ください）。'],
                    ].map(([title, desc]) => (
                      <div key={title} className="bg-gray-50 border rounded-lg p-3">
                         <div className="font-bold text-[#2c5f4e] text-sm mb-1">{title}</div>
                         <div className="text-xs text-gray-600 leading-relaxed">{desc}</div>
                      </div>
                    ))}
                 </div>
              </div>

              {/* 3. コートの状態遷移 */}
              <div className="bg-white border-2 rounded-xl p-6 shadow-sm">
                 <h4 className="font-extrabold text-xl text-gray-800 mb-4 flex items-center gap-2">③ 1試合のコート進行の流れ</h4>
                 <div className="flex flex-wrap items-center gap-1.5">
                    {[
                      { label: '空き', sub: '対戦カードを配置', badge: 'bg-gray-100 text-gray-500 border-gray-300' },
                      { label: '要コール', sub: '「コール」ボタンを押す', badge: 'bg-yellow-100 text-yellow-800 border-yellow-300' },
                      { label: '試合受付', sub: '「試合受付」ボタンを押す', badge: 'bg-blue-100 text-blue-800 border-blue-300' },
                      { label: '試合中', sub: '試合終了後スコアを入力', badge: 'bg-blue-100 text-blue-800 border-blue-300' },
                      { label: '試合済', sub: '次の試合を配置すると自動解除', badge: 'bg-green-100 text-green-700 border-green-300' },
                    ].map((s, i, arr) => (
                      <React.Fragment key={s.label}>
                         <div className={`border rounded-lg px-3 py-2 text-center min-w-[110px] ${s.badge}`}>
                            <div className="font-extrabold text-sm">{s.label}</div>
                            <div className="text-[10px] mt-0.5 opacity-80">{s.sub}</div>
                         </div>
                         {i < arr.length - 1 && <span className="text-gray-300 font-black">➔</span>}
                      </React.Fragment>
                    ))}
                 </div>
                 <div className="mt-4 bg-amber-50 border border-amber-200 rounded-lg p-3 text-xs text-amber-800 space-y-1">
                    <div>⚠️ <strong>試合済（スコア入力済）の試合はコート解除できません。</strong>そのコートへ次の試合を配置すると、自動的に解除されます。</div>
                    <div>↩️ コートカード右上の「戻る」ボタンで、状態をひとつ前の段階に戻せます（試合済→試合中はスコアも自動的にクリア、要コール→空きコートはコート解除になります）。誤ってボタンを押し間違えた場合の修正に使えます。</div>
                    <div>💡 コートへの割り当ては、優先対戦リストからのドラッグ＆ドロップ、またはタップでの選択→配置に対応しています（スマホ等タッチ操作可）。</div>
                 </div>
              </div>

              {/* 4. 審判割り当てルール */}
              <div className="bg-white border-2 rounded-xl p-6 shadow-sm">
                 <h4 className="font-extrabold text-xl text-gray-800 mb-4 flex items-center gap-2">④ 審判の自動割り当てルール</h4>
                 <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                    <div className="bg-gray-50 border rounded-lg p-4">
                       <div className="font-bold text-sm text-gray-700 mb-2">予選リーグ</div>
                       <div className="text-xs space-y-1.5">
                          <div className="flex items-center gap-2">
                             <span className="bg-green-100 text-green-700 border border-green-300 px-2 py-1 rounded font-bold">勝者組</span>
                             <span className="text-gray-300 font-black">➔</span>
                             <span className="bg-white border px-2 py-1 rounded">主審・副審</span>
                          </div>
                          <div className="flex items-center gap-2">
                             <span className="bg-red-50 text-red-700 border border-red-200 px-2 py-1 rounded font-bold">敗者組</span>
                             <span className="text-gray-300 font-black">➔</span>
                             <span className="bg-white border px-2 py-1 rounded">線審</span>
                          </div>
                          <div className="text-[11px] text-gray-500 mt-1">※直前試合が無い（そのコートで初めての試合）場合は、同クラスの空いているペア➔他クラスの空きペア➔本部スタッフ、の順で割り当てます。</div>
                       </div>
                    </div>
                    <div className="bg-gray-50 border rounded-lg p-4">
                       <div className="font-bold text-sm text-gray-700 mb-2">決勝トーナメント</div>
                       <div className="flex items-center gap-2 text-xs flex-wrap">
                          <span className="bg-red-50 text-red-700 border border-red-200 px-2 py-1 rounded font-bold">決勝Tで直前に敗退したペア</span>
                          <span className="text-gray-300 font-black">➔</span>
                          <span className="bg-white border px-2 py-1 rounded font-bold">主審・副審／線審</span>
                       </div>
                       <div className="text-[11px] text-gray-500 mt-1.5">2回戦以降は、決勝トーナメントで既に敗退したペアの中から直前に敗退した順に割り当てます（予選敗退ペアは帰宅を想定し対象外）。決勝は結果的に、直前の準決勝で敗れた2ペアが担当します。1回戦はまだ誰も決勝トーナメントで敗退していないため、2試合ずつ組（①②、③④…）にして、まだ試合が始まっていない相方の試合の2ペアが互いに審判し合います（相方の試合が既に始まっている場合は本部スタッフにフォールバック）。決勝進出者は審判を担当しません。</div>
                    </div>
                 </div>
                 <p className="text-xs text-gray-500 mt-3">コート画面の「審判 ℹ️」バッジをクリック（タップ）すると、割り当て内容の詳細を確認できます。⚠️マークが付いている場合は代役が発生していることを示します。</p>
                 <p className="text-xs text-gray-500 mt-1">※予選リーグで「同クラスの空いているペア」を選ぶ際は、既に敗退して次の試合が控えていない組を、これから自分の試合がある組より優先します。</p>
              </div>

              {/* 5. 試合ルールマスタ */}
              <div className="bg-white border-2 rounded-xl p-6 shadow-sm space-y-3">
                 <h4 className="font-extrabold text-xl text-gray-800 mb-1 flex items-center gap-2">⑤ 試合ルールマスタ（ゲーム別点数・MAX点数・デュース）</h4>
                 <p className="text-sm text-gray-600 leading-relaxed">マスタ設定の「試合ルール設定」で、クラス×予選/決勝ごとに、セット数（1ゲームのみ／2セット先取）、各ゲームの点数・MAX点数・デュースの有無を自由な数値で設定できます。「2セット先取」では「先取が決まっても3ゲーム目まで必ず消化する（先取なし）」をあわせて設定することもでき、有効にすると2-0で決着していても3ゲーム目のスコアが入力されるまで試合は完了扱いになりません。</p>
                 <ul className="text-sm text-gray-600 list-disc pl-5 space-y-1">
                    <li>対戦カードを生成した時点のルールがその試合に記録されます。生成後にマスタ設定を変更しても、既に生成済み・進行中・終了済みの試合のルールは変わりません（新たに生成する試合から新ルールが適用されます）。</li>
                    <li>MAX点数に達した場合はデュース中でも即座にその時点の得点が多い側の勝ちとなります。</li>
                    <li>参加者にはトップ画面の「試合ルール（クラス別）」欄に、設定内容が自動的に文章化されて表示されます。</li>
                 </ul>
              </div>

              {/* 6. 予選順位が完全に同着の場合 */}
              <div className="bg-white border-2 rounded-xl p-6 shadow-sm space-y-3">
                 <h4 className="font-extrabold text-xl text-gray-800 mb-1 flex items-center gap-2">⑥ 予選順位が完全に同着の場合</h4>
                 <p className="text-sm text-gray-600 leading-relaxed">勝敗数・得失点差・総得点のすべてが同じ組が出た場合、システムでは順位を自動的に決定できません。「ドロー編成」→「決勝トーナメント」タブを開くと、該当グループの順位表が赤色で表示されます。当日ジャンケンまたは抽選で順位を決定し、同着の組の行をドラッグ（スマホ等タッチ操作の場合は▲▼ボタン）で正しい順に並べ替えたうえで「この順序で確定」ボタンを押してください。確定すると、予選順位表・決勝トーナメントの進出組に自動的に反映されます。確定した順位を間違えた場合は、同じ画面の「抽選などで決めた順位」の欄で「順位をやり直す」を押すと、決め直せます（決勝トーナメントの対戦カードを作った後は、やり直せません）。決勝へ進む順位に未確定の同着があるまま、自動配置や対戦カードの生成をしようとすると、確認画面が出ます。なお「当日の進行状況・対戦表」（参加者向け画面）には、順位確定までの間「順位は事務局にて決定次第、更新されます」という注意書きのみが表示され、参加者側からの入力はできません。</p>
              </div>

              {/* 7. よくある操作・トラブル対応 */}
              <div className="bg-white border-2 rounded-xl p-6 shadow-sm">
                 <h4 className="font-extrabold text-xl text-gray-800 mb-4 flex items-center gap-2">⑦ よくある操作・困ったときは</h4>
                 <div className="space-y-3">
                    {[
                      ['「点数を確認してください」と表示されて、スコアを保存できない', '試合ルール（点数・デュース・MAX点数）ではありえない点数（例：21点・MAX30点のデュースありで 25-10、35-10）は、押し間違いとみなして保存しません。入力し直してください。'],
                      ['スコアを間違えて入力してしまった', '該当試合の「スコア修正」ボタンからいつでもゲーム別に修正できます。「コート進行・スコア」画面のほか、「試合結果明細」画面の各行からも同じボタンで修正できます。ただし、その予選試合のクラスで決勝トーナメントの試合が1つでも始まっている（コートに配置、または結果が入力されている）場合は、組み合わせとの食い違いを防ぐため、予選の修正はできません（試合結果明細では「修正不可」と表示されます）。まだ始まっていなければ、予選の点数を変えるときに、そのクラスの決勝トーナメントの配置を初期化してよいかを確認し、OKなら枠・対戦カード・同じグループの抽選などで決めた順位を初期化して保存します（修正後に、配置と対戦カードの生成をやり直してください）。予選の結果を取り消す（スコア解除・戻る）と、そのクラスの決勝トーナメントの枠と対戦カード、同じグループの抽選などで決めた順位も、確認のうえで初期化します（決勝トーナメントの試合が1つでも始まっていると、予選の結果は取り消せません）。決勝トーナメントの試合は、点数だけの修正はいつでもできます。勝敗が変わる修正や取り消しは、後の試合（次の回戦・3位決定戦）が待機中の場合だけできます。勝者を変えると後の対戦カードの出場組が入れ替わり、取り消すと後の対戦カードが削除されるため、結果を入力し直してから対戦カードを生成し直してください。'],
                      ['当日急にペア（選手）が変わった', 'エントリー管理の「編集」で氏名・所属を変更して保存すれば、グループ分け・対戦カード・決勝トーナメント表・コートの審判表示などへそのまま反映されます（作り直し不要）。受付期間終了後でも、管理者による編集は可能です。'],
                      ['グループ分けをやり直したい', 'そのクラスの試合がまだ1つも始まっていなければ、組をドラッグ／タップで別グループへ移動するか、「組を自動ランダム振り分け」を押すと、確認のうえで対戦カードを作り直します（対戦カードがまだ無いときは、確認は出ません）。コートに置いた・結果が入った試合が1つでもあるクラスは、結果保護のため変更できません。欠場する組は「棄権」で処理してください。'],
                      ['決勝トーナメントの枠（組み合わせ・不戦勝の組）を手動で変えたい', 'ドロー編成の「決勝トーナメント」タブでは、自動配置（「予選順位からトーナメント位置を自動初期反映」）と手動配置のどちらでもできます。手動では、予選が終わると、左の「未配置」に並ぶ決勝進出組を、ドラッグ（またはタップして枠をタップ）して、自由に配置できます（自動のボタンを押さずに、最初から手動で配置しても構いません）。自動で入った配置を、あとから手動で変えることもできます。埋まっている枠へ置くと、元にいた組は「未配置」に戻ります（入れ替えは2回の操作です）。決勝トーナメントの対戦カードを作成済みでも、まだ試合が始まっていなければ、枠を変えたときに確認画面が出て、対戦カードを新しい配置で作り直します（試合番号も振り直されます）。コートに置いた・結果が入った試合が1つでもあるクラスは、枠を変更できません。「予選順位からトーナメント位置を自動初期反映」を押し直した場合も、未開始なら対戦カードを作り直します。未配置の決勝進出組が残ったまま「決勝トーナメント対戦カードを生成」を押すと、確認画面が出ます。'],
                      ['予選リーグのグループを4つ以上に増やしたい／減らしたい', 'グループ一覧の右端にある「＋グループを追加」ボタンを押すと、次のグループ（D、E…）が空の状態で表示され、A〜Cと同様に組をドラッグ／タップで配置できます。組が0件で一番右端のグループには「✕」が表示され、押すとそのグループを非表示に戻せます（間のグループは削除できません）。'],
                      ['対戦カードを全部作り直したい', 'データ管理の「試合結果のみ初期化」で、エントリー情報を残したまま試合結果とコート進行状態だけをリセットできます。'],
                      ['決勝トーナメントの枠数がおかしい', '決勝の枠数（2/4/8/16枠）は「グループ数×進出条件」から自動計算されます。進出条件はマスタ設定の「決勝トーナメント進出条件（部ごと）」で、部ごとに「1位のみ」「2位まで」「3位まで」から選べます。進出組数（グループ数×進出する順位の数）が16組を超える部（「3位まで」で6グループ以上など）は、決勝トーナメントを自動で配置できません。進出条件を変えるか、手動で配置してください。決勝トーナメントの試合が1つでも始まっている（コートに配置、または結果が入力されている）部は、進出条件を変更できません。始まっていなければ、保存のときに確認し、OKなら決勝トーナメントの枠と対戦カードを初期化します。'],
                      ['作業前にバックアップを取りたい', 'データ管理の「①データをローカルに退避」からJSONファイルとして保存できます。ファイルには、大会設定・エントリー・試合結果・審判の割り当てが含まれ、「②保存ファイルから復元」で元に戻せます（途中で失敗した場合は画面で知らせるので、同じファイルでもう一度復元してください）。テストデータ生成前には自動でバックアップの要否を確認するダイアログが出ます。'],
                      ['管理者パスワードを変更したい', 'マスタ設定の「管理者パスワードの変更」で、現在のパスワードと新しいパスワード（8文字以上）を入力して変更できます。変更後のパスワードは暗号化（ソルト付きハッシュ）して保存されます。初回のみ、Supabaseで「ALTER TABLE settings ADD COLUMN IF NOT EXISTS admin_password_hash text;」を実行する必要があります（未実行の場合は、変更時に手順が表示されます）。変更するまでは初期パスワードでログインできます。変更したパスワードは、テストDBに切り替えている間も同じものを使います。'],
                      ['管理者パスワードを忘れた', '現在のパスワードがわからないと画面からは変更できません。Supabaseの SQL Editor で「UPDATE settings SET admin_password_hash = NULL WHERE id = 1;」を実行すると、初期パスワードでログインできるようになります。ログイン後、すぐにマスタ設定の「管理者パスワードの変更」で新しいパスワードを設定してください。'],
                      ['管理者ログインができない（既に他の端末でログイン中）', '同時にログインできるのは2台までです。使い終わったら必ず「ログアウト」してください。3台目は、先にどれかをログアウトするまでログインできません（画面を閉じた端末は、約1分で自動的に枠が空きます）。一定時間操作がない場合は自動的にログオフされます（既定10分、マスタ設定の「管理者ログイン設定」で変更でき、「ログオフしない」を選ぶと自動ログオフを行いません）。2台目のログインを初めて使うときは、Supabaseで表示されるSQL（admin_sessionテーブルに2台目の枠を追加するもの）を一度だけ実行する必要があります。'],
                      ['別会場の予選など、紙に記録したスコアを入力したい', 'ドロー編成の「予選リーグ」で、クラスを選んで「✏️ スコア入力表」を押すと、グループごとの対戦表が表示されます。マス（第N試合）を押すと、コートを使わずにその試合のスコアを入力できます。押したマスの行の組が左に表示されるので、紙のリーグ戦表と同じ向きで入力してください。入力した試合は「完了」になり、順位・リーグ戦表(勝敗付)・決勝トーナメントの自動配置に反映されます（試合受付の時刻が無いため、1ゲームの平均時間の計算には含まれません）。結果が入ったマスを押すと修正できます。未受付の組がいる試合は、確認のうえで入力できます。コートに配置中の試合は、この表からは入力できません。'],
                      ['来場しない組（未受付のまま）を棄権にしたい', '未受付の組を含む試合は、コートへ配置できません。コート進行・スコア画面の下の「優先対戦リスト」で、その試合のカードに表示される「〇〇を棄権にする」を押すと、コートへ置かずに、確認のうえで棄権（相手の不戦勝）として記録できます。受付が済んだ組は、これまでどおり、コートへ置いてスコア入力画面の「棄権」から処理します。誤って棄権にした場合は、試合結果明細の「スコア修正」から取り消せます。'],
                      ['一方の組が欠場・棄権した', 'コート進行画面のスコア入力から「棄権」を選択すると、出場した側の不戦勝として記録されます（得失点差には反映されません）。誤操作の場合は「スコア解除」で取り消せます。'],
                      ['試合結果を新聞社等に提出したい', '「結果PDF」画面で各クラスの優勝・準優勝・3位（3位決定戦を実施しなかった部は同率3位の2組）をまとめて表示し、ブラウザの印刷機能からPDF保存できます。'],
                      ['試合のスコア用紙（得点用紙）を印刷したい', '個別の印刷ボタンはありません。コート進行画面で「試合受付」ボタンを押すと、その試合専用の記入用紙（A4横向き）の印刷ダイアログが自動的に開きます。'],
                      ['選手名の入っていない予備の用紙を用意しておきたい', 'コート進行画面上部の「スコアシート(白紙)印刷」を押すと、選手名・クラス・試合番号・コート番号を空欄にした手書き用のスコアシートを印刷できます（システムが使えない場合の紙運用の備えとして利用できます）。複数枚必要な場合は印刷ダイアログの部数指定で枚数を増やしてください。'],
                      ['試合ルールを変更したのに既存の試合に反映されない', '仕様です。ルール変更は、変更後に新しく生成する試合にのみ適用されます。既に生成済みの試合のルールを変えたい場合は、対象試合を含む対戦カードを作り直してください。'],
                      ['エントリーをExcelで一括登録したい', 'エントリー管理画面の「📄 インポート用ひな形」から、取り込める列見出し・記入例入りのExcelファイルをダウンロードできます（1行目が記入例のため、実際のデータを入力したらその行は削除するか上書きしてください）。入力後、「Excelインポート」を押すと、削除操作と同様にローカルバックアップを取るかどうかを選べる確認ダイアログがまず表示され、選択後にファイル選択画面が開きます。ファイルを選ぶと列見出しを自動判定した「列の対応確認」画面が開くので（ID・パスワードは対象外で、システムが自動採番します）、対応が誤っていればプルダウンで選び直し、「次へ」で内容を確認してから反映します。読み込んだ行は常に新規エントリーとして追加されます（既存エントリーの更新はできません。個別に「編集」から行ってください）。'],
                      ['リーグ戦表・トーナメント表を印刷したい', 'ドロー編成の画面にある「リーグ戦表」「リーグ戦表(勝敗付)」「トーナメント表」の各ボタンを押すと、A4横向きの印刷ダイアログが開きます。リーグ戦表（勝敗付も同じ）の右下には、ポータルへのQRコード（見出し「進行状況・対戦表はコチラ」）が印刷され、スマホで読み取ると、当日の進行状況・対戦表を見られます。「リーグ戦表」は勝敗・順位が空欄の表（手書き用）、「リーグ戦表(勝敗付)」は現在の結果・順位が入った表、「トーナメント表」は決勝トーナメントの組み合わせ表です。PDFで保存したい場合は、印刷ダイアログの送信先で「PDFに保存」を選んでください。'],
                      ['本番データに影響せず練習・動作確認がしたい（テストDB）', 'データ管理の一番上にある「データベースの切替（本番 / テスト）」で「テストDBに切り替える」を押すと、この端末だけテスト用データベースに切り替わります（他の端末や公開サイトの利用者は本番のままです）。接続中は画面上部に赤い帯が表示され、「本番DBに戻す」で戻せます。テストDBでは、エントリー登録・テストデータ生成・全データ削除・ドロー・試合進行などを本番に影響なく試せます。マスタ設定も本番とは別に保存されます。切替の際は画面が再読み込みされ、管理者ログインが外れます（管理者パスワードは本番と共通です）。初回のみ、テスト用テーブルを作るSQLをSupabaseで実行する必要があります（未実行の場合は、切替時にSQLが表示されます）。'],
                      ['今サイトにアクセスしている人数を知りたい', '管理者ログイン中は、画面上部のヘッダーに「👥 アクセス中 〇台」と表示されます（参加者の画面には表示されません）。サイトを開いている端末（タブ）の数で、同じ人が複数のタブを開けば複数と数えます。画面を閉じた端末は、数秒〜数分で数から外れます。スマホは接続が切れやすいため、実際より少なめに出ることがあります。数字にマウスを合わせると、そのうち管理者画面を開いている台数がわかります。テストDBに切り替えている端末は、本番とは別に数えられます。'],
                      ['エントリーを削除したい（対戦カードを作成した後・当日の欠場）', 'エントリー管理の「削除」で、予選の対戦カードがまだ待機中（コート未配置・結果なし）の組は、作成済みの対戦カードも一緒に削除されます（他の組の対戦カードや結果には影響しません）。既に試合が始まっている・結果が入力済み・決勝トーナメントの対戦カードに含まれる組は削除できません。その場合は、「コート進行・スコア」のスコア入力で「棄権」を選ぶと、相手の不戦勝として記録されます。'],
                      ['画面の上にオレンジ色の警告が出た（保存できませんでした／サーバーと通信できません）', '「〇〇をサーバーに保存できませんでした」は、直前の操作がサーバーに保存されなかったことを示します。画面は自動的にサーバーの最新の状態に戻るので、表示を確認して、同じ操作をやり直してください（繰り返し出る場合は、会場のネット接続を確認してください。「閉じる」を押すまで表示が残ります）。起動時に「大会の設定を読み込めません」と出た場合は、誤った設定のまま操作されないよう、読み込めるまで画面を開きません（5秒ごとに自動で再試行します）。「サーバーと通信できません」は、約45秒続けて最新の状態を取得できなかったときに出る警告で、その間の操作は保存されません。通信が戻ると自動で消えます。大会中にこの警告が続く場合は、紙のスコアシートでの運用に切り替え、復旧後に入力してください。'],
                      ['審判の表示が端末ごとに違う／参加者の画面の更新が遅い', '確定した審判は、matchesテーブルの「locked_referee」列に保存され、全端末で同じ表示になります。初めて使うときは、Supabaseの SQL Editor で、表示されるSQL（ALTER TABLE matches ADD COLUMN IF NOT EXISTS locked_referee jsonb; など）を一度だけ実行してください。実行するまでは、審判の表示が端末ごとにずれることがあります（管理者が最初に試合をコートへ配置したときに、案内が表示されます）。データを更新すると、他の端末へすぐ通知され、数秒で表示が更新されます（通知が届かない場合でも、15秒ごとの自動取得で更新されます）。お知らせなどの設定は、参加者の画面で約1分ごとに更新されます。なお、通信量（無料プランの転送量）を抑えるため、更新の通知を受け取れている間は自動取得を30秒ごとに減らし、画面が見えていない（別のタブ・画面オフ）間は取得を止めます（表示に戻ると、すぐ最新になります）。'],
                      ['エントリーの受付期間（受付開始日・申込締切）が正しく効かない／警告が出た', 'マスタ設定の「開催日」「エントリー受付開始日」「申込締切」は、日付の選択欄から選んでください（年も一緒に保存されるため、大会が1月で締切が12月のように年をまたぐ場合も正しく判定されます）。日付として読み取れない値になっている場合や、申込締切が大会日より後、受付開始日が申込締切より後の場合は、設定欄の下に黄色い警告が出ます。読み取れない日付は、受付期間の制限が効かず、期限後も登録内容の修正・取消ができてしまうため、警告が出たら選び直してください。なお、過去に「11月27日(金)」のように年なしで保存した設定も、大会日を基準に年を補って判定します。'],
                      ['コートに置いた試合を、別のコートへ移したい', 'まだコール前（「コール」ボタンが出ている状態）の試合は、コートのカードをドラッグして、別のコートへドロップすると移動できます。移動先のコートで、審判が決め直されます（前のコートで決めた審判や、手動で変えた審判は引き継ぎません）。移動先に、まだ試合が始まっていない別の試合がある場合、その試合は待機中の一覧に戻ります。コール済み・試合中・試合済の試合は、移動できません（コール済み・試合中の試合は、「戻る」で前の状態に戻してから移してください）。'],
                      ['参加費の区分（親子ペアなど）を追加・変更したい', 'マスタ設定の「参加費の区分（円/組）」で、区分名と金額を入力して「区分を追加」を押し、画面上部の「設定を保存」で反映します（例：親子ペア（大人＋中学生まで）3,000円）。追加した区分は、トップ画面の参加費の表示、エントリー登録・修正画面の選択肢、受付処理の参加費の合計に、自動で反映されます。区分はペア単位で1つ選びます。「一般」「高校生まで」は標準の区分のため、金額の変更だけができます（名前の変更・削除はできません）。追加した区分も、登録済みのエントリーが使っている間は削除できません。Excelインポートの「区分」列は、マスタ設定にある区分名とまったく同じ表記だけ受け付け、違う表記の行は、取り込まずに、理由を表示します（空欄は「一般」）。'],
                      ['参加者向けの「エントリー確認」で、名前が「○」で表示される', 'プライバシー保護のため、トップ画面の「確認」の検索結果では、お名前の名（下の名前）の先頭の1文字を「○」で伏せて表示しています（検索自体は、元のお名前の一部でできます）。管理画面のエントリー管理・受付処理では、お名前はそのまま表示されます。'],
                      ['「当日の進行状況・対戦表」を、パスワードを知っている人だけに見せたい', 'マスタ設定の「進行状況・対戦表の閲覧パスワード」に、4文字以上のパスワードを入力して「パスワードを設定」を押すと、トップ画面の「当日の進行状況・対戦表」を開くときに、入力が必要になります（その場で保存されます）。パスワードは、設定画面に表示されるので、あとから確認できます。解除すると、誰でも見られる状態に戻ります。管理者ログイン中は、入力なしで見られます。参加者は、一度入力すると、その端末では次から入力不要です（パスワードを変えると、再入力になります）。全角で入力されても、半角と同じに扱います（大文字・小文字は区別します）。初めて使うときは、Supabaseで表示されるSQL（settingsテーブルに viewer_password 列を追加するもの）を、一度だけ実行する必要があります。なお、これは画面上の入口で、データそのものを守る仕組みではありません（参加者向けの画面の閲覧を、ひと手間かけさせるためのものです）。'],
                      ['コートの状態操作を間違えた（コールし忘れ・受付し忘れ等で先に進みすぎた）', 'コートカード右上の「戻る」ボタンでひとつ前の状態に戻せます。試合済から戻す場合は、確認のうえでスコアも消えます。'],
                      ['受付状態を誤って「未」に戻してしまいそうで心配', '「済」から「未」に変更する操作（受付取消）は、確認ダイアログが表示されてから実行されます。「未」から「済」への通常の受付操作は従来通り即座に反映されます。'],
                    ].map(([q, a]) => (
                      <div key={q} className="border-l-4 border-[#2c5f4e] bg-gray-50 rounded-r-lg p-3">
                         <div className="font-bold text-sm text-gray-800">Q. {q}</div>
                         <div className="text-xs text-gray-600 mt-1">A. {a}</div>
                      </div>
                    ))}
                 </div>
              </div>
            </div>
          )}

        </div>
      </div>
    </div>
  );

  if (loading && settingsLoadFailed) return (
    <div className="min-h-screen flex items-center justify-center p-6 bg-gray-50">
      <div className="max-w-md bg-white border-2 border-orange-300 rounded-xl shadow p-6 text-center space-y-4">
        <div className="text-lg font-bold text-orange-700">⚠️ 大会の設定を読み込めません</div>
        <p className="text-sm text-gray-600 leading-relaxed">通信状況を確認してください。{SETTINGS_RETRY_MS / 1000}秒ごとに自動で再試行しています。読み込めるまで、画面は開きません（誤った設定のまま操作されるのを防ぐためです）。</p>
        <div className="flex flex-wrap justify-center gap-2">
          <button type="button" onClick={() => window.location.reload()} className="bg-[#2c5f4e] hover:bg-[#1f4236] text-white font-bold px-5 py-2 rounded-lg">再読み込み</button>
          {isTestDb && <button type="button" onClick={() => applyDbMode(false)} className="bg-red-600 hover:bg-red-700 text-white font-bold px-5 py-2 rounded-lg">本番DBに戻す</button>}
        </div>
        {isTestDb && <p className="text-xs text-red-600 font-bold">テストDBに接続しています</p>}
      </div>
    </div>
  );
  if (loading) return <div className="min-h-screen flex items-center justify-center font-bold text-xl text-gray-500">データを読み込み中...</div>;

  return (
    <div className={`min-h-screen font-sans bg-gray-50 text-gray-800 pb-20 ${(printMatchId || printBlankSheetCount || printDrawSheet) ? 'printing-score-sheet' : ''}`}>
      {/* 修正: 右上の「エントリー」「修正・取消」ボタンを削除し、「管理」ボタンのみ配置 */}
      <header className="bg-white shadow-sm sticky top-0 z-50">
        {dbWriteError && (
          <div className="bg-orange-600 text-white text-sm font-bold px-4 py-2 flex items-center justify-center gap-3 flex-wrap" title={`${dbWriteError.message}${dbWriteError.code ? `（${dbWriteError.code}）` : ''}`}>
            <span>
              ⚠️ {({ entries: 'エントリー', matches: '試合', settings: '設定' }[dbWriteError.table] || 'データ')}の{({ insert: '登録', update: '更新', upsert: '更新', delete: '削除' }[dbWriteError.method] || '保存')}をサーバーに保存できませんでした
              {dbWriteError.count > 1 ? `（計${dbWriteError.count}件）` : ''}。通信状況を確認して、操作をやり直してください。画面は、サーバーの最新の状態に戻しています。
            </span>
            <button type="button" onClick={() => { fetchEntries(); fetchMatches(); }} className="bg-white text-orange-700 px-3 py-0.5 rounded shadow-sm hover:bg-orange-50">最新の状態に更新</button>
            <button type="button" onClick={() => setDbWriteError(null)} className="bg-orange-700 text-white px-3 py-0.5 rounded shadow-sm hover:bg-orange-800">閉じる</button>
          </div>
        )}
        {connectionLost && (
          <div className="bg-orange-600 text-white text-sm font-bold px-4 py-2 flex items-center justify-center gap-3 flex-wrap">
            <span>⚠️ サーバーと通信できません。表示が最新でない可能性があり、操作は保存されません。通信状況を確認してください（復旧すると自動で消えます）。</span>
          </div>
        )}
        {isTestDb && (
          <div className="bg-red-600 text-white text-sm font-bold px-4 py-1.5 flex items-center justify-center gap-3 flex-wrap">
            <span>テストDB接続中（本番データではありません）</span>
            <button type="button" onClick={() => handleSwitchDb(false)} className="bg-white text-red-700 px-3 py-0.5 rounded shadow-sm hover:bg-red-50">本番DBに戻す</button>
          </div>
        )}
        <div className="max-w-6xl mx-auto px-4 h-16 flex items-center justify-between">
          <div className="font-bold text-[#2c5f4e] text-lg flex items-center gap-2 cursor-pointer" onClick={() => setCurrentTab('home')}>
             <IconTrophy /> 大会運営ポータル
          </div>
          <div className="flex items-center gap-2 md:gap-4">
             {isAdminLoggedIn && onlineCount !== null && (
               <span
                 title={`現在このサイトを開いている端末数（うち管理者画面 ${onlineAdminCount}台）。画面を閉じた端末は暫くして数から外れます`}
                 className="text-xs md:text-sm font-bold text-emerald-700 bg-emerald-50 border border-emerald-200 rounded-full px-3 py-1 whitespace-nowrap"
               >
                 👥 アクセス中 {onlineCount}台
               </span>
             )}
             <button onClick={() => { if(isAdminLoggedIn) { setCurrentTab('admin'); } else { setCurrentTab('adminLogin'); } }} className="text-xs md:text-sm font-bold text-gray-600 hover:text-gray-900 px-3 py-2 flex items-center gap-1"><IconSettings /> 事務局操作</button>
          </div>
        </div>
      </header>

      <main className="p-4 md:p-8">
        {currentTab === 'home' && viewHome}
        {currentTab === 'guide' && viewParticipantGuide}
        {currentTab === 'search' && viewEntrySearch}
        {currentTab === 'entry' && viewEntryForm}
        {currentTab === 'editLogin' && viewEditLogin}
        {currentTab === 'dashboard' && (dashboardAccess === 'open' ? viewDashboard : dashboardAccess === 'locked' ? viewDashboardLock : <div className="text-center text-gray-400 py-20">確認しています...</div>)}
        {currentTab === 'adminLogin' && viewAdminLogin}
        {currentTab === 'admin' && (isAdminLoggedIn ? viewAdmin : viewAdminLogin)}
      </main>

      {scoreModal && (() => {
        const m = scoreModal.match;
        const matchRule = m.matchRule || getMatchRule(m.cls, m.matchType);
        const gamesToWin = matchRule.gamesToWin || 1;
        const visibleCount = getVisibleGameCount(matchRule, scoreModal.gameScores);
        const gameWins = (() => {
          let team1 = 0, team2 = 0;
          scoreModal.gameScores.forEach((g, i) => {
            if (!g || g.team1 === '' || g.team2 === '') return;
            const winner = getGameWinner(g.team1, g.team2, getGameRule(matchRule, i));
            if (winner === 1) team1++; else if (winner === 2) team2++;
          });
          return { team1, team2 };
        })();
        const updateGameScore = (idx, side, value) => {
          const next = scoreModal.gameScores.slice();
          while (next.length <= idx) next.push({ team1: '', team2: '' });
          next[idx] = { ...next[idx], [side]: value === '' ? '' : Math.max(0, parseInt(value, 10) || 0) };
          setScoreModal({ ...scoreModal, gameScores: next });
        };
        const hasExistingScore = m.status === 'completed' || (Array.isArray(m.gameScores) && m.gameScores.length > 0) || m.forfeitWinnerId;
        // 左右の組。スコア入力表から開いた場合は、押したマスの行の組を左にする（紙のリーグ戦表と同じ向き）
        const sides = scoreModal.rowTeamId != null && String(scoreModal.rowTeamId) === String(m.team2Id) ? ['team2', 'team1'] : ['team1', 'team2'];
        const teamIdOf = (side) => (side === 'team1' ? m.team1Id : m.team2Id);
        const sideColors = [
          { name: 'text-blue-900', box: 'bg-blue-50', input: 'border-blue-400 focus:ring-blue-500' },
          { name: 'text-red-900', box: 'bg-red-50', input: 'border-red-400 focus:ring-red-500' }
        ];

        return (
        <div className="fixed inset-0 bg-black/60 flex items-center justify-center p-4 z-[100] animate-fade-in">
           <div className="bg-white rounded-xl shadow-2xl p-6 max-w-md w-full max-h-[90vh] overflow-y-auto">
              <h3 className="text-xl font-bold mb-1 text-gray-800 text-center">試合結果の入力</h3>
              {typeof m.matchNo === 'number' && (
                <p className="text-center mb-1"><span className="inline-block bg-[#2c5f4e] text-white text-xs font-extrabold px-2.5 py-0.5 rounded-full">第{m.matchNo}試合</span></p>
              )}
              <p className="text-xs text-gray-500 text-center mb-1">({m.cls}) {m.matchType === 'tournament' ? m.group : `グループ${m.group}`}</p>
              {scoreModal.offCourt && (
                <p className="text-center mb-1"><span className="inline-block bg-amber-100 text-amber-800 border border-amber-300 text-xs font-bold px-2.5 py-0.5 rounded-full">紙の記録から入力（コートを使わない）</span></p>
              )}
              <p className="text-[11px] text-gray-400 text-center mb-4 whitespace-pre-line">{getParticipantAnnouncement(matchRule)}</p>

              {m.forfeitWinnerId && (
                <div className="bg-amber-50 border border-amber-300 text-amber-800 text-xs font-bold rounded-lg px-3 py-2 mb-4 text-center">
                   現在、{getTeamNameWithClub(m.forfeitWinnerId)} の不戦勝として記録されています。
                </div>
              )}

              <div className="grid grid-cols-2 gap-4 mb-2">
                 {sides.map((side, k) => (
                   <div key={side} className={`font-bold text-sm ${sideColors[k].name} truncate text-center`}>{getTeamNameWithClub(teamIdOf(side))}</div>
                 ))}
              </div>

              {gamesToWin > 1 && (
                <p className="text-center text-xs font-bold text-gray-500 mb-2">ゲーム獲得数：{gameWins[sides[0]]} - {gameWins[sides[1]]}</p>
              )}

              <div className="space-y-3 mb-6">
                {Array.from({ length: Math.max(visibleCount, 1) }).map((_, idx) => {
                  const gameRule = getGameRule(matchRule, idx);
                  const g = scoreModal.gameScores[idx] || { team1: '', team2: '' };
                  return (
                    <div key={idx} className="border rounded-lg p-3">
                      {gamesToWin > 1 && (
                        <div className="text-xs font-bold text-gray-500 mb-1.5">
                          第{idx + 1}ゲーム
                          <span className="text-gray-400 font-normal ml-2">（{gameRule.points}点・デュース{gameRule.deuce ? 'あり' : 'なし'}・MAX{gameRule.maxPoints}点）</span>
                        </div>
                      )}
                      <div className="grid grid-cols-2 gap-4 items-center">
                         {sides.map((side, k) => (
                           <div key={side} className={`text-center p-2 ${sideColors[k].box} rounded border`}>
                              <input
                                type="number"
                                min="0"
                                max={gameRule.maxPoints}
                                step="1"
                                className={`w-20 p-2 text-center text-2xl font-extrabold border-2 ${sideColors[k].input} rounded focus:ring-2 outline-none`}
                                value={g[side]}
                                onChange={e => updateGameScore(idx, side, e.target.value)}
                                onFocus={e => e.target.select()}
                              />
                           </div>
                         ))}
                      </div>
                    </div>
                  );
                })}
              </div>

              <div className="flex gap-2 justify-between border-t pt-4">
                 {hasExistingScore ? (
                   <button
                     type="button"
                     onClick={() => handleResetScore(m.id)}
                     className="px-4 py-2 bg-red-100 hover:bg-red-200 text-red-700 font-bold rounded border border-red-300 text-sm"
                   >
                      スコア解除
                   </button>
                 ) : <div></div>}

                 <div className="flex gap-2">
                    <button onClick={() => setScoreModal(null)} className="px-4 py-2 bg-gray-200 text-gray-700 font-bold rounded text-sm">キャンセル</button>
                    <button onClick={() => handleSaveScore(m.id, scoreModal.gameScores)} className="px-5 py-2 bg-[#2c5f4e] hover:bg-[#1f4236] text-white font-bold rounded shadow text-sm">確定して保存</button>
                 </div>
              </div>

              <div className="border-t mt-4 pt-3">
                 <p className="text-[11px] text-gray-500 mb-2">出場チームが棄権した場合は、スコアを入力せずこちらから処理してください（相手の不戦勝として記録され、順位表・トーナメントの勝ち上がりに反映されます）。</p>
                 <div className="flex gap-2">
                    {sides.map(side => (
                      <button
                        key={side}
                        type="button"
                        onClick={() => confirmForfeitMatch(m, teamIdOf(side))}
                        className="flex-1 text-xs font-bold px-2 py-2 rounded border border-orange-300 bg-orange-50 text-orange-700 hover:bg-orange-100"
                      >
                         {getTeamNameWithClub(teamIdOf(side))} が棄権
                      </button>
                    ))}
                 </div>
              </div>
           </div>
        </div>
        );
      })()}

      {dialog && (
        <div className="fixed inset-0 bg-black/60 flex items-center justify-center p-4 z-[100] animate-fade-in">
           <div className="bg-white rounded-xl shadow-2xl p-6 max-w-md w-full">
              <h3 className="text-xl font-bold mb-4 text-gray-800">{dialog.title}</h3>
              <div className="text-gray-600 mb-6">{dialog.message}</div>
              <div className="flex justify-end">
                {dialog.onConfirm && (
                  <button 
                    onClick={dialog.onConfirm} 
                    className={`${dialog.confirmBg || 'bg-red-500'} text-white px-6 py-2 rounded-lg font-bold mr-2`}
                  >
                    {dialog.confirmText || '削除する'}
                  </button>
                )}
                <button onClick={dialog.close || dialog.onClose} className="bg-[#2c5f4e] text-[#ffffff] px-6 py-2 rounded-lg font-bold">{dialog.closeText || '閉じる'}</button>
              </div>
           </div>
        </div>
      )}

      {importMapping && (() => {
        const missingRequired = ENTRY_IMPORT_REQUIRED_FIELDS.filter(f => !importMapping.columnMap[f]);
        return (
          <div className="fixed inset-0 bg-black/60 flex items-center justify-center p-4 z-[100] animate-fade-in" onClick={() => setImportMapping(null)}>
             <div className="bg-white rounded-xl shadow-2xl p-6 max-w-2xl w-full max-h-[85vh] overflow-y-auto" onClick={e => e.stopPropagation()}>
                <h3 className="text-lg font-bold mb-1 text-gray-800">列の対応確認</h3>
                <p className="text-xs text-gray-500 mb-4">アップロードされたExcelの列見出しから自動で判定しました。違っていれば右側のプルダウンで選び直してください。</p>
                <div className="space-y-1.5">
                   {Object.entries(ENTRY_IMPORT_FIELD_LABELS).map(([field, label]) => (
                      <div key={field} className="flex items-center gap-2">
                         <div className="w-40 text-sm font-bold text-gray-700 shrink-0">
                            {label}{ENTRY_IMPORT_REQUIRED_FIELDS.includes(field) && <span className="text-red-500 ml-0.5">*</span>}
                         </div>
                         <select
                           className="flex-1 p-1.5 border rounded text-sm bg-white"
                           value={importMapping.columnMap[field] || ''}
                           onChange={e => {
                              const value = e.target.value || undefined;
                              setImportMapping(prev => ({ ...prev, columnMap: { ...prev.columnMap, [field]: value } }));
                           }}
                         >
                            <option value="">（対応列なし）</option>
                            {importMapping.headerRow.map((h, i) => <option key={i} value={h}>{h}</option>)}
                         </select>
                      </div>
                   ))}
                </div>
                {missingRequired.length > 0 && (
                   <div className="mt-3 bg-red-50 border border-red-200 rounded p-2 text-red-700 text-xs">
                      必須項目（<span className="font-bold">*</span>）に対応する列を選んでください: {missingRequired.map(f => ENTRY_IMPORT_FIELD_LABELS[f]).join('、')}
                   </div>
                )}
                <div className="flex justify-end gap-2 mt-4">
                   <button onClick={() => setImportMapping(null)} className="text-sm text-gray-500 hover:underline px-3 py-2">キャンセル</button>
                   <button
                     disabled={missingRequired.length > 0}
                     onClick={proceedImportWithMapping}
                     className={`text-sm font-bold px-4 py-2 rounded shadow-xs ${missingRequired.length > 0 ? 'bg-gray-200 text-gray-400 cursor-not-allowed' : 'bg-[#2c5f4e] hover:bg-[#1f4236] text-white'}`}
                   >
                      次へ（内容を確認）
                   </button>
                </div>
             </div>
          </div>
        );
      })()}

      {refereeEditModal && (() => {
        const targetMatch = matches.find(m => m.id === refereeEditModal.matchId);
        if (!targetMatch) return null;
        const ref = getRefereeForMatch(targetMatch);
        const hasSub = ref.substitutionNotes && ref.substitutionNotes.length > 0;
        const tierStyle = {
          green: 'border-emerald-300 bg-emerald-50 hover:bg-emerald-100',
          yellow: 'border-amber-300 bg-amber-50 hover:bg-amber-100',
          red: 'border-gray-200 bg-gray-100 opacity-60 cursor-not-allowed'
        };
        const tierDot = { green: '🟢', yellow: '🟡', red: '🔴' };
        return (
          <div className="fixed inset-0 bg-black/60 flex items-center justify-center p-4 z-[100] animate-fade-in" onClick={() => setRefereeEditModal(null)}>
             <div className="bg-white rounded-xl shadow-2xl p-6 max-w-md w-full max-h-[85vh] overflow-y-auto" onClick={e => e.stopPropagation()}>
                <h3 className="text-lg font-bold mb-1 text-gray-800">
                   {typeof targetMatch.matchNo === 'number' ? `第${targetMatch.matchNo}試合` : ''} 審判変更
                </h3>
                <p className="text-xs text-gray-500 mb-4">{getTeamNameWithClub(targetMatch.team1Id)} vs {getTeamNameWithClub(targetMatch.team2Id)}</p>

                {!refereeEditModal.role ? (
                  <div className="space-y-3">
                     <div className="bg-gray-50 border rounded-lg p-3 space-y-2">
                        <div className="flex justify-between items-center gap-2">
                           <div className="text-sm"><span className="text-gray-500 font-bold">👤 主・副審:</span> {ref.main}</div>
                           <button onClick={() => setRefereeEditModal({ matchId: targetMatch.id, role: 'main' })} className="text-xs bg-white border px-2 py-1 rounded font-bold hover:bg-gray-50 shrink-0">変更</button>
                        </div>
                        <div className="flex justify-between items-center gap-2">
                           <div className="text-sm"><span className="text-gray-500 font-bold">🚩 線審:</span> {ref.line}</div>
                           <button onClick={() => setRefereeEditModal({ matchId: targetMatch.id, role: 'line' })} className="text-xs bg-white border px-2 py-1 rounded font-bold hover:bg-gray-50 shrink-0">変更</button>
                        </div>
                        {ref.isManual && <div className="text-xs text-indigo-600 font-bold">✏️ 手動設定済み</div>}
                        {hasSub && ref.substitutionNotes.map((note, i) => <div key={i} className="text-xs text-amber-600 font-bold">⚠️ {note}</div>)}
                     </div>
                     {ref.isManual && (
                        <button
                          onClick={() => resetManualReferee(targetMatch.id)}
                          className="w-full text-sm bg-gray-100 hover:bg-gray-200 text-gray-700 font-bold px-3 py-2 rounded-lg"
                        >
                           自動割り当てに戻す
                        </button>
                     )}
                     <div className="flex justify-end">
                        <button onClick={() => setRefereeEditModal(null)} className="text-sm text-gray-500 hover:underline">閉じる</button>
                     </div>
                  </div>
                ) : (
                  <div className="space-y-2">
                     <button
                       onClick={() => setRefereeEditModal({ matchId: targetMatch.id, role: null })}
                       className="text-xs text-gray-500 hover:underline mb-1"
                     >
                        ← 戻る
                     </button>
                     <div className="text-sm font-bold text-gray-700 mb-2">{refereeEditModal.role === 'main' ? '主・副審' : '線審'}を選択</div>
                     <button
                       onClick={() => setManualReferee(targetMatch.id, refereeEditModal.role, 'STAFF')}
                       className="w-full text-left text-sm border-2 border-dashed border-gray-300 hover:bg-gray-50 rounded-lg px-3 py-2 font-bold text-gray-600"
                     >
                        🏢 本部スタッフへ審判を依頼
                     </button>
                     <div className="max-h-80 overflow-y-auto space-y-1.5 pt-1">
                        {getAllRefereeCandidates(targetMatch).map(({ entry, tier, reason }) => (
                           <button
                             key={entry.id}
                             disabled={tier === 'red'}
                             onClick={() => tier !== 'red' && setManualReferee(targetMatch.id, refereeEditModal.role, entry.id)}
                             className={`w-full text-left border rounded-lg px-3 py-2 ${tierStyle[tier]}`}
                           >
                              <div className="text-sm font-bold text-gray-800">{tierDot[tier]} {getTeamNameWithClub(entry.id)}</div>
                              <div className="text-[11px] text-gray-500 mt-0.5">{reason}</div>
                           </button>
                        ))}
                     </div>
                  </div>
                )}
             </div>
          </div>
        );
      })()}

      {callAnnouncement && (
        <div className="fixed inset-0 bg-black/70 flex items-center justify-center p-4 z-[100] animate-fade-in">
           <div className="bg-white rounded-xl shadow-2xl p-8 max-w-2xl w-full max-h-[90vh] overflow-y-auto">
              <h3 className="text-2xl font-extrabold mb-5 text-gray-800 flex items-center gap-2">📢 コールアナウンス（第{callAnnouncement.courtNum}コート）</h3>
              <div className="text-gray-800 text-xl leading-relaxed whitespace-pre-line bg-yellow-50 border border-yellow-200 rounded-lg p-5 mb-6">
                {buildCallAnnouncementText(callAnnouncement.match, callAnnouncement.courtNum)}
              </div>
              <div className="flex justify-end gap-2 sticky bottom-0 bg-white pt-2">
                <button
                  onClick={() => setCallAnnouncement(null)}
                  className="bg-gray-200 hover:bg-gray-300 text-gray-700 px-6 py-2.5 rounded-lg font-bold"
                >
                  閉じる
                </button>
                <button
                  onClick={() => {
                    const calledMatchId = callAnnouncement.match.id;
                    handleMatchStatusChange(calledMatchId, 'recepted');
                    setCallAnnouncement(null);
                    // コールのあと、スコアシートを印刷するかどうかを確認する（「はい」のときだけ印刷ダイアログを開く）
                    setDialog({
                      title: 'スコアシートの印刷',
                      message: 'スコアシートを印刷しますか？',
                      confirmText: 'はい',
                      confirmBg: 'bg-blue-600 hover:bg-blue-700',
                      closeText: 'いいえ',
                      onConfirm: () => { setDialog(null); handlePrintScoreSheet(calledMatchId); },
                      onClose: () => setDialog(null)
                    });
                  }}
                  className="bg-yellow-500 hover:bg-yellow-600 text-white px-6 py-2.5 rounded-lg font-bold"
                >
                  コール完了（試合受付へ）
                </button>
              </div>
           </div>
        </div>
      )}

      {(() => {
        // スコアシート1枚分の中身（試合の実データを使う通常印刷と、
        // 手書き用に主要項目を空欄にした予備用紙印刷の両方で共通利用する）
        const renderScoreSheetBody = ({ team1P1, team1P2, team1Club, team2P1, team2P2, team2Club, clsText, matchNoText, courtText, announcementText, callTimeText, forcePageBreakAfter }) => {
          // 用紙様式に合わせた升目（縦2段×横方眼）1ゲーム分の得点欄
          // 縦横とも罫線のある方眼にするため、行×列とも均等分割できるCSS Gridで
          // 実セル（div）を敷き詰め、端が半端な升目にならないようにする
          const GRID_COLS = 44;
          const GRID_ROWS = 2;
          const gridArea = (key) => (
            <div key={key} className="grid flex-1" style={{ gridTemplateColumns: `repeat(${GRID_COLS}, 1fr)`, gridTemplateRows: `repeat(${GRID_ROWS}, 1fr)` }}>
              {Array.from({ length: GRID_COLS * GRID_ROWS }).map((_, i) => (
                <div
                  key={i}
                  className={`${(i + 1) % GRID_COLS !== 0 ? 'border-r' : ''} ${i < GRID_COLS * (GRID_ROWS - 1) ? 'border-b' : ''} border-gray-400`}
                ></div>
              ))}
            </div>
          );
          const gameBox = (label) => (
            <div key={label} className="border-y-2 border-x-[1.5px] border-black flex" style={{ height: '116px' }}>
              <div className="w-6 border-r-[1.5px] border-black flex items-center justify-center text-[11px] font-bold shrink-0" style={{ writingMode: 'vertical-rl' }}>{label}</div>
              <div className="flex flex-col flex-1">
                {[0, 1].map(row => (
                  <div key={row} className={`flex flex-1 ${row === 0 ? 'border-b-2 border-black' : ''}`}>
                    <div className="shrink-0 border-r-[1.5px] border-black flex flex-col" style={{ width: '160px' }}>
                       <div className="flex-1 border-b border-dashed border-gray-400"></div>
                       <div className="flex-1"></div>
                    </div>
                    {gridArea(row)}
                  </div>
                ))}
              </div>
            </div>
          );

          return (
            <div className="p-5 bg-white text-black text-sm" style={forcePageBreakAfter ? { pageBreakAfter: 'always', breakAfter: 'page' } : undefined}>
              <h1 className="text-center text-lg font-bold mb-3 tracking-[0.6em]">スコアシート（得点用紙）</h1>

              <div className="flex justify-between items-start gap-4 mb-3">
                <div className="flex flex-col justify-between shrink-0 whitespace-nowrap" style={{ width: '23%', fontSize: '11px' }}>
                  <div className="border-b border-black pb-0.5"><div className="text-gray-500">期日：</div>{config.date}</div>
                  <div className="border-b border-black pb-0.5"><div className="text-gray-500">大会名：</div>{config.title}</div>
                  <div className="border-b border-black pb-0.5"><div className="text-gray-500">場所：</div>{config.venue}</div>
                </div>

                <div className="border-[3px] border-black flex-1">
                  <div className="flex border-b-[1.5px] border-black text-center">
                    <div className="flex-[3] border-r-[1.5px] border-black p-1" style={{ letterSpacing: '0.4em', textIndent: '0.4em' }}>選手名・所属</div>
                    <div className="shrink-0 border-r-[1.5px] border-black p-1" style={{ width: '80px', letterSpacing: '0.2em', textIndent: '0.2em' }}>スコア</div>
                    <div className="flex-[3] p-1" style={{ letterSpacing: '0.4em', textIndent: '0.4em' }}>選手名・所属</div>
                  </div>
                  <div className="flex" style={{ height: '78px' }}>
                    <div className="w-6 border-r-[1.5px] border-black shrink-0 flex items-center justify-center" style={{ writingMode: 'vertical-rl' }}>L・R</div>
                    <div className="flex flex-col flex-1 border-r-[1.5px] border-black" style={{ minWidth: 0 }}>
                       <div className="flex-1 border-b-[1.5px] border-black px-2 flex items-center whitespace-nowrap overflow-hidden text-ellipsis">{team1P1}</div>
                       <div className="flex-1 border-b-[1.5px] border-black px-2 flex items-center whitespace-nowrap overflow-hidden text-ellipsis">{team1P2}</div>
                       <div className="flex-1 px-2 flex items-center text-gray-600 whitespace-nowrap overflow-hidden text-ellipsis">{team1Club}</div>
                    </div>
                    <div className="flex flex-col shrink-0 border-r-[1.5px] border-black" style={{ width: '80px' }}>
                       <div className="flex-1 flex items-center justify-center">－</div>
                       <div className="flex-1 flex items-center justify-center">－</div>
                       <div className="flex-1 flex items-center justify-center">－</div>
                    </div>
                    <div className="flex flex-col flex-1" style={{ minWidth: 0 }}>
                       <div className="flex-1 border-b-[1.5px] border-black px-2 flex items-center whitespace-nowrap overflow-hidden text-ellipsis">{team2P1}</div>
                       <div className="flex-1 border-b-[1.5px] border-black px-2 flex items-center whitespace-nowrap overflow-hidden text-ellipsis">{team2P2}</div>
                       <div className="flex-1 px-2 flex items-center text-gray-600 whitespace-nowrap overflow-hidden text-ellipsis">{team2Club}</div>
                    </div>
                    <div className="w-6 border-l-[1.5px] border-black shrink-0 flex items-center justify-center" style={{ writingMode: 'vertical-rl' }}>L・R</div>
                  </div>
                </div>

                <div className="flex flex-col justify-between shrink-0 whitespace-nowrap" style={{ width: '15%', fontSize: '11px' }}>
                  <div className="border-b border-black pb-0.5"><div className="text-gray-500">種目：</div>{clsText}</div>
                  <div className="border-b border-black pb-0.5"><div className="text-gray-500">試合番号：</div>{matchNoText}</div>
                  <div className="border-b border-black pb-0.5"><div className="text-gray-500">コート番号：</div>{courtText}</div>
                </div>
              </div>

              <div className="text-sm font-bold text-black mb-1.5">{announcementText || ' '}</div>
              <div className="space-y-2">
                {['第一ゲーム', '第二ゲーム', '第三ゲーム'].map(gameBox)}
              </div>

              <div className="flex justify-between mt-4">
                <div>勝者署名：＿＿＿＿＿＿＿＿＿＿＿＿＿＿</div>
                <div>主審署名：＿＿＿＿＿＿＿＿＿＿＿＿＿＿</div>
                <div>コール時間：　{callTimeText}</div>
              </div>
            </div>
          );
        };

        if (printMatchId) {
          const m = matches.find(x => x.id === printMatchId);
          if (!m) return null;
          const team1 = entries.find(e => e.id === m.team1Id);
          const team2 = entries.find(e => e.id === m.team2Id);
          const matchNoText = typeof m.matchNo === 'number' ? `第${m.matchNo}試合（${m.matchType === 'tournament' ? m.group : `グループ${m.group}`}）` : '-';
          const printMatchRule = m.matchRule || getMatchRule(m.cls, m.matchType);
          return (
            <div className="print-only-area">
              {renderScoreSheetBody({
                team1P1: team1?.p1Name, team1P2: team1?.p2Name, team1Club: team1?.club,
                team2P1: team2?.p1Name, team2P2: team2?.p2Name, team2Club: team2?.club,
                clsText: m.cls, matchNoText, courtText: m.courtNumber ? `第${m.courtNumber}コート` : '-',
                announcementText: getParticipantAnnouncement(printMatchRule).replace(/\n/g, '　'),
                callTimeText: new Date().toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' })
              })}
            </div>
          );
        }

        if (printBlankSheetCount) {
          return (
            <div className="print-only-area">
              {Array.from({ length: printBlankSheetCount }).map((_, i) => (
                <React.Fragment key={i}>
                  {renderScoreSheetBody({
                    team1P1: '', team1P2: '', team1Club: '',
                    team2P1: '', team2P2: '', team2Club: '',
                    clsText: '', matchNoText: '', courtText: '',
                    announcementText: '',
                    callTimeText: '',
                    forcePageBreakAfter: i < printBlankSheetCount - 1
                  })}
                </React.Fragment>
              ))}
            </div>
          );
        }

        if (printDrawSheet) {
          const { type, cls, withStandings = true, namesHidden = false } = printDrawSheet;
          const sheetHeader = (
            <div className="mb-3 border-b-2 border-black pb-1.5">
              <div className="text-xs text-gray-600">{config.title}　{config.date}</div>
              <h1 className="text-xl font-bold">{cls}　{type === 'league' ? '予選リーグ表' : '決勝トーナメント表'}</h1>
            </div>
          );

          if (type === 'league') {
            const groupLetters = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].filter(g => entries.some(e => e.cls === cls && e.group === g));
            return (
              <div className="print-only-area">
                {/* A4横（余白8mm＝内容の高さ194mm）に収まる高さ（188mm）の枠にして、表が短いときはQRコードを用紙の右下へ寄せる。表が長く複数ページになる場合は、最後のページの表の下の右端 */}
                <div className="p-3 bg-white text-black" style={{ minHeight: '188mm', display: 'flex', flexDirection: 'column' }}>
                  {sheetHeader}
                  <div className="grid grid-cols-2 gap-x-6 gap-y-5">
                    {groupLetters.map(group => {
                      const groupEntries = entries.filter(e => e.cls === cls && e.group === group);
                      const groupMatches = matches.filter(m => m.cls === cls && m.group === group);
                      // 順位は、グループの全試合が終わってから載せる（終わるまでは空欄）。抽選などが済んでいない同着は「同着」と載せる
                      const isGroupDone = groupMatches.length > 0 && groupMatches.every(m => m.status === 'completed');
                      const rankTextById = {};
                      if (withStandings && isGroupDone) {
                        getGroupStandings(cls, group).forEach((st, idx) => { rankTextById[st.id] = String(idx + 1); });
                        getTieClusters(cls, group).filter(c => !c.resolved).forEach(c => c.members.forEach(m => { rankTextById[m.id] = '同着'; }));
                      }
                      return (
                        <div key={`print-group-${group}`} style={{ breakInside: 'avoid' }}>
                          <h2 className="font-bold text-base mb-1 border-l-4 border-black pl-2">グループ {group}</h2>
                          <table className="w-full text-xs text-center border-collapse">
                            <thead>
                              <tr>
                                <th className="border border-black p-1 text-left">ペア（所属）</th>
                                {groupEntries.map((e2, i) => (
                                  <th key={`pth-${i}`} className="border border-black p-1 w-16 whitespace-nowrap">
                                    <div>{i + 1}</div>
                                    <div className="text-[10px] font-bold">{e2.p1LastName || e2.p1Name}</div>
                                    <div className="text-[10px] font-bold">{e2.p2LastName || e2.p2Name}</div>
                                  </th>
                                ))}
                                {withStandings && <th className="border border-black p-1 w-14">勝敗</th>}
                                {withStandings && <th className="border border-black p-1 w-12">順位</th>}
                              </tr>
                            </thead>
                            <tbody>
                              {groupEntries.map((ent, i) => {
                                let wins = 0, losses = 0;
                                const cells = groupEntries.map((opp, j) => {
                                  if (i === j) return <td key={`ptd-${j}`} className="border border-black p-1 bg-gray-300">　</td>;
                                  const match = groupMatches.find(m => (m.team1Id === ent.id && m.team2Id === opp.id) || (m.team1Id === opp.id && m.team2Id === ent.id));
                                  if (!match) return <td key={`ptd-${j}`} className="border border-black p-1">　</td>;
                                  if (withStandings && match.status === 'completed') {
                                    const result = getMatchResult(match);
                                    if (result) { if (String(result.winnerId) === String(ent.id)) wins++; else losses++; }
                                    return <td key={`ptd-${j}`} className="border border-black p-1 font-bold whitespace-nowrap">{getGameWinLossText(match, ent.id)}</td>;
                                  }
                                  return <td key={`ptd-${j}`} className="border border-black p-1 font-bold whitespace-nowrap">{typeof match.matchNo === 'number' ? `第${match.matchNo}試合` : '　'}</td>;
                                });
                                return (
                                  <tr key={`print-row-${ent.id}`}>
                                    <td className="border border-black p-1 text-left font-bold">
                                      <div><span className="text-gray-500 mr-1">{i + 1}</span>{ent.p1Name}・{ent.p2Name}</div>
                                      {ent.club && <div className="text-[10px] font-normal text-gray-600">（{ent.club}）</div>}
                                    </td>
                                    {cells}
                                    {withStandings && <td className="border border-black p-1 font-bold whitespace-nowrap">{wins}勝{losses}敗</td>}
                                    {withStandings && <td className="border border-black p-1 font-bold whitespace-nowrap">{rankTextById[ent.id] || '　'}</td>}
                                  </tr>
                                );
                              })}
                            </tbody>
                          </table>
                        </div>
                      );
                    })}
                  </div>
                  <div style={{ marginTop: 'auto', alignSelf: 'flex-end', textAlign: 'center', breakInside: 'avoid', paddingTop: '2mm' }}>
                    <div style={{ fontSize: 11, fontWeight: 700, marginBottom: '1mm', lineHeight: 1.2 }}>進行状況・対戦表はコチラ</div>
                    <img src={portalQr} alt="進行状況・対戦表のQRコード" style={{ width: '24mm', height: 'auto', display: 'inline-block' }} />
                  </div>
                </div>
              </div>
            );
          }

          return (
            <div className="print-only-area">
              <div className="p-3 bg-white text-black">
                {sheetHeader}
                {renderTournamentPrintSheet(cls, { namesHidden })}
              </div>
            </div>
          );
        }

        return null;
      })()}
    </div>
  );
}