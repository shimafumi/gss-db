/**
 * 複数の表を、Sheets API の 1 回のリクエストでまとめて読む。読んだ内容は各表に入れ、その実行の中では使い回す
 * （表の readAll・get は、読んであればシートを読まない）。
 * 処理の最初に、その処理で読む表を決めて、これで読む。キャッシュする表は、キャッシュにあればそれを使う（cache.js）。
 * 区画の表は、目録にある全部の区画を読む（目録を読んでいなければ、その前に目録を読む）。
 * 違うスプレッドシートの表（別のスプレッドシートの区画）は、スプレッドシートごとに 1 回で読む。
 * 表の代わりに { table, by: { 列: 値 } }（{ table, column, value } でもよい）を渡すと、その条件に合う行だけを読む。
 * 読んだ行は、同じ条件の table.readBy で受け取る。条件に区画の列があれば、その区画だけを読む。索引のある列の条件があれば、索引で読む
 * （2 回。案内がキャッシュに無ければ 3 回。indexRead.js）。無ければ、条件が区画の列だけなら、その区画の全部を 1 回で読み、
 * ほかの列の条件があれば、列だけを先に読む（2 回。見出しを読んでいない表があれば 3 回。readBy.js）。
 * 全部を読む表は、その最初の回と同じリクエストで読む。
 * 一部だけを読んだ表は「全部を読んだ」とは扱わない（あとの readAll は残りを読む）。
 * @param {GssdbLoadItem[]} tables まだ全部を読んでいない表だけを読む（索引で一部だけを読んだ表は、全部を読む）
 * @param {{ headersOf?: GssdbAnyTable[], noCache?: boolean }} [options]
 *   headersOf: 見出しの行だけを読む表（追加するだけで、データは要らない大きな表。書き込みに要る列の位置が、同じリクエストで分かる）。
 *   全部を読む表と headersOf の表に索引があれば、insertMany に要る索引の記録も同じリクエストで読む（gssdb_stateReads_）。
 *   noCache: キャッシュする表も、キャッシュを使わずシートから読む（読んだ値はキャッシュに入れる）
 */
function gssdbLoad_(tables, { headersOf = [], noCache = false } = {}) {
  const { leaves, scans } = gssdb_splitLoadItems_(tables);
  let targets = leaves.filter((t) => !t.isLoaded_());
  const cached = targets.filter((t) => gssdb_isCachedTable_(t) && gssdb_cacheEnabled_(t));
  if (cached.length && !noCache) {
    const hit = gssdb_loadFromCache_(cached);
    targets = targets.filter((t) => !hit.includes(t));
  }
  const headerTargets = gssdb_leafTables_(headersOf).filter((t) => !t.isLoaded_() && !t.hasLayout_() && !targets.includes(t));
  const pending = scans.filter(({ table, conditions }) => table.leavesBy_(conditions).some((t) => !t.isLoaded_() && !targets.includes(t)));
  /** @type {[GssdbTable, any[][]][]} */
  const toCache = [];
  const jobs = targets.map((t) => {
    const job = gssdb_fullJob_(t);
    return { ...job, store: (/** @type {any[][][]} */ got) => {
      job.store(got);
      if (cached.includes(t)) toCache.push([t, got[0]]);
    } };
  });
  gssdb_loadWithScans_([...jobs, ...headerTargets.map((t) => ({ ...gssdb_headerJob_(t), withState: true }))], pending);
  gssdb_saveToCache_(toCache);
}

/**
 * 表ごとの範囲を、スプレッドシートごとに 1 回のリクエストで読む（同じスプレッドシートなら 1 回）。
 * preload の表（まだ読んでいないもの。区画の表なら全部の区画）も、同じリクエストで全体を読み、その表に入れる。
 * preload の行の指定は、手がかりの行だけを同じリクエストで読む（preload.js。外れた行は、ここでは探さない）。
 * 全部を読む表（full・preload）と withState の表に索引があれば、索引に載せた最後の行の記録も、同じリクエストで読む（gssdb_stateReads_）。
 * @param {{ table: GssdbSheetSource, ranges: string[], full?: boolean, withState?: boolean }[]} requests
 * @param {GssdbPreload[]} [preload]
 * @return {any[][][][]} requests と同じ順に、範囲ごとの値
 */
function gssdb_batchGetMany_(requests, preload = []) {
  /** @type {Set<GssdbSheetSource>} */
  const own = new Set(requests.map((r) => r.table));
  const split = gssdb_splitPreload_(preload);
  const extra = gssdb_leafTables_(split.tables).filter((t) => !own.has(t) && !t.isLoaded_());
  const pending = gssdb_pendingRows_(split);
  let picks = gssdb_pickReads_(pending);
  /** @type {{ table: GssdbSheetSource, ranges: string[] }[]} */
  const all = requests.concat(extra.map((t) => ({ table: t, ranges: [t.rangeName_()] })));
  const wholes = requests.filter((r) => r.full || r.withState).map((r) => /** @type {GssdbTable} */ (r.table));
  const { noGuide, jobs } = gssdb_stateReads_([...wholes, ...extra]);
  let states = jobs;
  const read = () => gssdb_batchGetGroups_([...all, ...picks.map((p) => ({ table: p.table, ranges: gssdb_pickRanges_(p) })), ...states]);
  let results;
  try {
    results = read();
  } catch (e) {
    // Sheets API は、シートの行数より下の範囲を 1 つでも含むと、リクエスト全体を失敗にする。行の指定の rowHint のせいかもしれないので、
    // それを除いてやり直す（それでも失敗すれば、書く行の rowHint のせいなので、呼んだ側が扱う）
    // 索引の記録も、キャッシュの案内が古い・索引のシートが無いと、リクエスト全体を失敗にする。無くても読めるものなので、除いてやり直す
    const stale = states.map((job) => /** @type {GssdbTable} */ (job.table))
      .filter((t) => String(e.message).includes(gssdb_indexSheetName_(t.dbDef_)));
    if (!stale.length && (!gssdb_isGridLimitError_(e) || !picks.some((p) => p.hints.length))) throw e;
    gssdb_forgetGuides_(stale);
    states = [];
    picks = picks.map((p) => ({ ...p, hints: [] }));
    results = read();
  }
  extra.forEach((t, j) => {
    t.loadValues_(results[requests.length + j][0]);
    t.fromCache_ = false;
  });
  picks.forEach((p, j) => gssdb_storePicks_(p, results[all.length + j]));
  states.forEach((job, j) => job.store(results[all.length + picks.length + j]));
  gssdb_saveGuides_(noGuide);
  for (const { table, id } of pending) {
    if (!table.picks_.rows.has(String(id))) table.picks_.missed.add(String(id));
  }
  return results.slice(0, requests.length);
}

/**
 * 見出し・全部を読むリクエストに足す、索引に載せた最後の行の記録（まだ読んでいない、索引のある表だけ）。
 * 先に読んでおけば、あとの insertMany が記録だけを読みに行かない。案内がキャッシュに無い表は、記録の場所が分からないので、案内だけを読む
 * @param {GssdbTable[]} leaves
 * @return {{ noGuide: GssdbTable[], jobs: GssdbReadJob[] }} noGuide: 案内を読む表（読んだら gssdb_saveGuides_ に渡す）
 */
function gssdb_stateReads_(leaves) {
  const indexed = [...new Set(leaves)].filter((t) => t.indexes_.length && !t.state_);
  // 索引のシートがまだ無くても、データは読めるようにする
  const noGuide = gssdb_useCachedGuides_(indexed).filter((t) => t.spreadsheet_.getSheetByName(gssdb_indexSheetName_(t.dbDef_)));
  let budget = GSSDB_SCAN_QUERY_LENGTH;
  // 区画が多いときに範囲が並びすぎないよう、長さを抑える。行を足すのはふつう新しい区画なので、後ろから入れる。
  // シートがあるかは確かめない（読むだけの処理に、SpreadsheetApp の呼び出しを増やさない。無ければ、呼んだ側が除いてやり直す）
  const states = indexed.filter((t) => t.guide_ && t.guide_.stateRow).reverse()
    .map((t) => gssdb_stateJob_(t, gssdbQuoteSheetName_(gssdb_indexSheetName_(t.dbDef_))))
    .filter((job) => {
      budget -= `&ranges=${encodeURIComponent(job.ranges[0])}`.length;
      return budget >= 0;
    });
  return { noGuide, jobs: [...noGuide.map(gssdb_guideJob_), ...states] };
}

/**
 * 表ごとの範囲を、スプレッドシートごとに 1 回のリクエストで読む（gssdb_batchGetMany_ の、読むところ）。
 * 同じスプレッドシートの同じ範囲は 1 回だけ読む（同じスプレッドシートの表は、索引のシートを共有するため）。
 * @param {{ table: GssdbSheetSource, ranges: string[] }[]} all
 * @return {any[][][][]} all と同じ順に、範囲ごとの値
 */
function gssdb_batchGetGroups_(all) {
  /** @type {Map<string, number[]>} スプレッドシートの ID → all の番号 */
  const groups = new Map();
  all.forEach((r, i) => {
    if (!r.ranges.length) return;
    const id = r.table.spreadsheetId_();
    if (!groups.has(id)) groups.set(id, []);
    groups.get(id).push(i);
  });
  /** @type {any[][][][]} */
  const results = all.map(() => []);
  for (const [id, indexes] of groups) {
    const unique = [...new Set(indexes.flatMap((i) => all[i].ranges))];
    const got = gssdb_callSheetsApi_(indexes.map((i) => all[i].table), () => gssdb_batchGetValues_(id, unique), "read");
    const at = new Map(unique.map((range, k) => [range, k]));
    for (const i of indexes) {
      results[i] = all[i].ranges.map((range) => got[at.get(range)]);
    }
  }
  return results;
}

/**
 * 見出しを読んでいない表の見出しを、まとめて読む（スプレッドシートごとに 1 回）
 * @param {GssdbTable[]} tables
 * @param {{ sequence?: GssdbSequence|null, withState?: boolean }} [options]
 *   sequence: 採番の記録。あれば、同じリクエストで必ず読み直す（スクリプトのロックの中で呼ぶ）。
 *   withState: 索引のある表は、索引に載せた最後の行の記録も読む（この実行の中で読んでいなければ。案内がキャッシュに無ければ、1 回増える）
 * @return {any[][]|null} 採番の記録のシートの値（sequence が無ければ null）
 */
function gssdb_loadHeaders_(tables, { sequence = null, withState = false } = {}) {
  const unique = [...new Set(tables)];
  /** @type {any[][]|null} */
  let sequenceValues = null;
  /** @type {GssdbReadJob[]} */
  const jobs = gssdb_missingHeaderJobs_(unique);
  if (sequence) {
    jobs.push({ table: sequence, ranges: [sequence.range_()], store: (got) => { sequenceValues = got[0]; } });
  }
  const indexed = withState ? unique.filter((t) => t.indexes_.length && !t.state_) : [];
  const noGuide = gssdb_useCachedGuides_(indexed);
  gssdb_runJobs_([...jobs, ...noGuide.map(gssdb_guideJob_), ...indexed.filter((t) => t.guide_ && t.guide_.stateRow).map((t) => gssdb_stateJob_(t))]);
  gssdb_saveGuides_(noGuide);
  gssdb_runJobs_(noGuide.filter((t) => t.guide_.stateRow).map((t) => gssdb_stateJob_(t)));
  // 記録の場所が違えば、案内が古い（次に読むときに読み直す）
  gssdb_forgetGuides_(indexed.filter((t) => t.guide_.stateRow && !t.state_));
  return sequenceValues;
}

/**
 * gssdbLoad_ に渡されたものを、全部を読むシートと、要る行だけを読むもの（まだ読んでいない条件だけ）に分ける
 * @param {GssdbLoadItem[]} items
 * @return {{ leaves: GssdbTable[], scans: GssdbScan[] }} leaves: 同じ表は 1 つ（表の全部と、その一部の区画を両方渡してもよいように）
 */
function gssdb_splitLoadItems_(items) {
  /** @type {Set<GssdbTable>} */
  const leaves = new Set();
  /** @type {GssdbScan[]} */
  const scans = [];
  for (const item of items) {
    if (item instanceof GssdbTable || item instanceof GssdbPartitionedTable) {
      gssdb_leafTables_([item]).forEach((t) => leaves.add(t));
      continue;
    }
    const { table, column, value } = item;
    const conditions = gssdb_conditionsOf_(table, "by" in item ? item.by : { [column]: value });
    if (gssdb_matchesNothing_(conditions)) continue;
    if (!gssdb_needsScan_(table, conditions)) {
      table.leavesBy_(conditions).forEach((t) => leaves.add(t));
      continue;
    }
    const key = gssdb_conditionsKey_(conditions);
    if (!table.picks_.by.has(key)) scans.push({ table, conditions, key });
  }
  return { leaves: [...leaves], scans };
}

/**
 * 表の一覧の、1 つのシートの表（区画の表は、目録にある全部の区画）
 * @param {GssdbAnyTable[]} tables
 * @return {GssdbTable[]}
 */
function gssdb_leafTables_(tables) {
  return tables.flatMap((t) => (t instanceof GssdbPartitionedTable ? t.allLeaves_() : [t]));
}
