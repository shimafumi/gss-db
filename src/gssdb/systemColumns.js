/**
 * システムの列（gss-db が使う列。ID・版・削除の列）。使う側の列（定義の columns）と分け、表の定義の system で受け取る（ADR 0016）。
 *
 * - key は id・version・deleted に固定。使う側が決めるのは見出しの名前（省くと key と同じ）と、ID の付け方（generate）だけ。
 * - versioned の表は 3 つとも、そうでない表は削除の列だけを持つ。
 * - 型は gss-db が決める（ID は generate で決まる。none だけ type で選べる）。
 */

/** ID の付け方（system.id.generate） */
const GSSDB_ID_GENERATORS = Object.freeze(["uuid", "sequential", "none"]);

/**
 * 型のチェック用（npm run typecheck）
 * @typedef {{ name?: string, generate?: "uuid"|"sequential"|"none", type?: "id"|"number" }} GssdbIdDef
 *   name: 見出し（省くと「id」）。generate: 足す行に ID が無いときの付け方。
 *   uuid（既定）: UUID を付ける。sequential: 1 からの連番を付ける（sequence.js）。none: 付けない（使う側が必ず渡す。無ければ Error）。
 *   type: none のときの型（id = 文字列（既定）・number = 正の整数）。uuid は文字列、sequential は数値に決まっているので書けない
 * @typedef {{ id?: GssdbIdDef, version?: { name?: string }, deleted?: { name?: string } }} GssdbSystemDef
 *   システムの列。省いたものは既定（見出しは key と同じ、ID は uuid）。versioned でない表に書けるのは deleted だけ
 */

/**
 * 表が持つシステムの列（versioned の表は ID・版・削除の列、そうでない表は削除の列だけ）
 * @param {GssdbTableDef} tableDef
 * @return {{ [key: string]: GssdbColumn }} キーは列の key
 */
function gssdb_systemColumns_(tableDef) {
  const where = `表「${tableDef.sheetName}」`;
  const system = tableDef.system || {};
  const keys = tableDef.versioned ? [...GSSDB_VERSIONED_KEYS, GSSDB_DELETED_KEY] : [GSSDB_DELETED_KEY];
  const unknown = Object.keys(system).filter((key) => !keys.includes(key));
  if (unknown.length) {
    throw new Error(`${where}: system に ${unknown.join("・")} は書けません（書けるのは ${keys.join("・")}${tableDef.versioned ? "" : "。id・version は versioned の表だけ"}）。`);
  }
  const types = { id: tableDef.versioned ? gssdb_idTypeOf_(tableDef) : "id", version: "number", [GSSDB_DELETED_KEY]: "boolean" };
  return Object.fromEntries(keys.map((key) => {
    const type = types[key];
    return [key, { key, name: (system[key] && system[key].name) || key, type, base: type, fromCell: null }];
  }));
}

/**
 * ID の付け方（versioned の表。省くと uuid）
 * @param {GssdbTableDef} tableDef
 * @return {string}
 */
function gssdb_idGeneratorOf_(tableDef) {
  return (tableDef.system && tableDef.system.id && tableDef.system.id.generate) || "uuid";
}

/**
 * ID の列の型（sequential は数値、uuid は文字列、none は定義の type）。書けない組み合わせは Error
 * @param {GssdbTableDef} tableDef
 * @return {string}
 */
function gssdb_idTypeOf_(tableDef) {
  const generate = gssdb_idGeneratorOf_(tableDef);
  const type = tableDef.system && tableDef.system.id && tableDef.system.id.type;
  if (!GSSDB_ID_GENERATORS.includes(generate)) {
    throw new Error(`表「${tableDef.sheetName}」: system.id.generate「${generate}」は ${GSSDB_ID_GENERATORS.join("・")} のどれかにしてください。`);
  }
  if (type && generate !== "none") {
    throw new Error(`表「${tableDef.sheetName}」: system.id.type は、generate が none のときだけ書けます（uuid は文字列、sequential は数値に決まっています）。`);
  }
  if (type && type !== "id" && type !== "number") {
    throw new Error(`表「${tableDef.sheetName}」: system.id.type「${type}」は id か number にしてください。`);
  }
  return generate === "sequential" ? "number" : type || "id";
}

/**
 * 使う側の列（columns）に、システムの列が混ざっていれば Error。どう直すかも出す
 * @param {GssdbTableDef} tableDef
 * @param {{ [key: string]: GssdbColumn }} system
 */
function gssdb_assertUserColumns_(tableDef, system) {
  const where = `表「${tableDef.sheetName}」`;
  const mixed = tableDef.columns.filter((c) => c.key in system);
  if (mixed.length) {
    const fix = mixed.map((c) => `${c.key}: { name: "${c.name}" }`).join(", ");
    throw new Error(`${where}: columns に ${mixed.map((c) => c.key).join("・")} は書けません（gss-db が使うシステムの列）。`
      + `columns から外し、表の定義に system: { ${fix} } と書いてください（見出しが key と同じなら省けます）。`);
  }
  const names = Object.values(system).map((c) => gssdb_normalizeHeader_(c.name));
  const same = tableDef.columns.find((c) => names.includes(gssdb_normalizeHeader_(c.name)));
  if (same || new Set(names).size !== names.length) {
    throw new Error(`${where}: システムの列の見出しが、ほかの列と同じです（${same ? same.name : names.join("・")}）。`);
  }
}
