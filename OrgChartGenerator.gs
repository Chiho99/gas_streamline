// ========================================
// 組織図自動生成スクリプト v9
//   ・名前行: bold / 濃色テキスト
//   ・役職行: normal / 薄色テキスト
//   ・コネクタ: setBackground方式 (v8踏襲)
// ========================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🏢 組織図')
    .addItem('企業名を入力して組織図を生成...', 'promptAndCreateOrgChart')
    .addToUi();
}

function promptAndCreateOrgChart() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    '企業名を入力',
    '組織図を生成する企業名を入力してください。\n\n' +
    '　データシート : 【企業名】データ\n' +
    '　出力シート   : 【企業名】組織図',
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const company = response.getResponseText().trim();
  if (!company) { SpreadsheetApp.getUi().alert('⚠️ 企業名が入力されていません。'); return; }
  createOrgChart(company);
}

function createOrgChart(company) {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const DATA_SHEET  = `【${company}】データ`;
  const CHART_SHEET = `【${company}】組織図`;

  const src = ss.getSheetByName(DATA_SHEET);
  if (!src) { ui.alert(`⚠️ シート${DATA_SHEET}が見つかりません。`); return; }
  const lastRow = src.getLastRow();
  if (lastRow < 2) { ui.alert('データがありません。'); return; }

  const rows = src.getRange(2, 1, lastRow - 1, 4).getValues();

  // --- ノードマップ ---
  const nodes = {};
  rows.forEach(([name, title, manager, color]) => {
    if (name) nodes[name] = { name, title, manager, color: color || '#FFFFFF', children: [] };
  });
  const roots = [];
  Object.values(nodes).forEach(n => {
    n.manager && nodes[n.manager] ? nodes[n.manager].children.push(n) : roots.push(n);
  });

  // --- 描画シート再作成 ---
  let dst = ss.getSheetByName(CHART_SHEET);
  if (dst) {
    if (ui.alert(`${CHART_SHEET}を上書きしますか？`, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
    ss.deleteSheet(dst);
  }
  dst = ss.insertSheet(CHART_SHEET);

  // --- レイアウト定数 ---
  const BOX_W        = 3;
  const BOX_H        = 2;   // 上行=名前, 下行=役職 (マージしない)
  const GAP_X        = 3;
  const GAP_Y        = 4;
  const START_R       = 3;
  const MARGIN        = 3;
  const UNIT          = BOX_W + GAP_X;
  const STEP_Y        = BOX_H + GAP_Y;
  const MID_OFF_COL   = Math.floor(BOX_W / 2);
  const MID_OFF_ROW   = BOX_H + Math.floor(GAP_Y / 2);

  const COL_BOX       = 40;
  const COL_MID       = 2;
  const COL_GAP       = 10;
  const ROW_NAME      = 22;  // 名前行の高さ
  const ROW_TITLE     = 18;  // 役職行の高さ
  const ROW_GAP       = 10;
  const ROW_MID       = 2;

  // ★ テキストスタイル
  const NAME_SIZE     = 10;
  const TITLE_SIZE    = 9;
  const NAME_COLOR    = '#1a1a1a';   // 名前: 濃色
  const TITLE_COLOR   = '#888888';   // 役職: 薄色
  const BOX_BORDER_C  = '#000000';   // 箱の色
  const LINE_C        = '#000000';   // コネクタ線の色

  // --- ツリー幅/深さ計算 ---
  function calcWidth(n) {
    if (!n.children.length) { n.leafWidth = 1; return 1; }
    n.leafWidth = n.children.reduce((s, c) => s + calcWidth(c), 0);
    return n.leafWidth;
  }
  roots.forEach(calcWidth);
  function maxDepth(n) {
    return n.children.length ? Math.max(...n.children.map(maxDepth)) : n.depth;
  }

  // --- 座標計算 ---
  function assignPos(node, depth, originLeaf) {
    node.depth   = depth;
    node.row     = START_R + depth * STEP_Y;
    node.midRow  = node.row + MID_OFF_ROW;
    const center  = originLeaf + node.leafWidth / 2;
    node.boxCol  = MARGIN + 1 + Math.round(center * UNIT - BOX_W / 2);
    node.midCol  = node.boxCol + MID_OFF_COL;
    let cur = originLeaf;
    node.children.forEach(child => { assignPos(child, depth + 1, cur); cur += child.leafWidth; });
  }
  let ori = 0;
  roots.forEach(r => { assignPos(r, 0, ori); ori += r.leafWidth; });

  const all = [];
  function collect(n) { all.push(n); n.children.forEach(collect); }
  roots.forEach(collect);

  // --- シートサイズ ---
  const maxD     = Math.max(...roots.map(maxDepth));
  const maxRight = Math.max(...all.map(n => n.boxCol + BOX_W));
  const needCols = maxRight + MARGIN;
  const needRows = START_R + (maxD + 1) * STEP_Y + 4;

  const hasCols = dst.getMaxColumns(), hasRows = dst.getMaxRows();
  if (needCols > hasCols) dst.insertColumnsAfter(hasCols, needCols - hasCols);
  if (needRows > hasRows) dst.insertRowsAfter(hasRows, needRows - hasRows);

  // --- 列幅設定 ---
  const midColSet   = new Set(all.map(n => n.midCol));
  const boxSideCols = new Set(all.flatMap(n => [n.boxCol, n.boxCol + BOX_W - 1]));
  for (let c = 1; c <= needCols; c++) {
    if      (midColSet.has(c))   dst.setColumnWidth(c, COL_MID);
    else if (boxSideCols.has(c)) dst.setColumnWidth(c, COL_BOX);
    else                          dst.setColumnWidth(c, COL_GAP);
  }

  // --- 行高設定 ---
  // nameRow = node.row (ボックス1行目)
  // titleRow = node.row + 1 (ボックス2行目)
  const nameRowSet  = new Set(all.map(n => n.row));
  const titleRowSet = new Set(all.map(n => n.row + 1));
  const midRowSet   = new Set(all.map(n => n.midRow));
  for (let r = 1; r <= needRows; r++) {
    if      (nameRowSet.has(r))  dst.setRowHeight(r, ROW_NAME);
    else if (titleRowSet.has(r)) dst.setRowHeight(r, ROW_TITLE);
    else if (midRowSet.has(r))   dst.setRowHeight(r, ROW_MID);
    else                          dst.setRowHeight(r, ROW_GAP);
  }

  // --- コネクタ描画ヘルパー ---
  function drawVLine(col, rowFrom, rowTo) {
    if (rowFrom > rowTo) return;
    dst.getRange(rowFrom, col, rowTo - rowFrom + 1, 1).setBackground(LINE_C);
  }
  function drawHLine(row, colFrom, colTo) {
    if (colFrom > colTo) return;
    dst.getRange(row, colFrom, 1, colTo - colFrom + 1).setBackground(LINE_C);
  }

  // ========================================
  // ★ ボックス描画
  //
  // ボックスをマージせず上下2行に分割:
  //   nameRow  (node.row)   : 名前  → bold, NAME_COLOR, NAME_SIZE
  //   titleRow (node.row+1) : 役職  → normal, TITLE_COLOR, TITLE_SIZE
  //
  // 外枠の罫線は 2行×BOX_W列の範囲にまとめて引く
  // (左辺・右辺・上辺・下辺のみ, 内部の横線は引かない)
  // ========================================
  const connectors = [];
  function drawNode(node) {
    const bg       = node.color;
    const nameRow  = node.row;
    const titleRow = node.row + 1;
    const bc       = node.boxCol;

    // 名前行 (横結合 BOX_W 列, 縦は1行のみ)
    const nameRng = dst.getRange(nameRow, bc, 1, BOX_W);
    nameRng.merge();
    nameRng.setValue(node.name);
    nameRng.setBackground(bg);
    nameRng.setFontWeight('bold');
    nameRng.setFontSize(NAME_SIZE);
    nameRng.setFontColor(NAME_COLOR);
    nameRng.setHorizontalAlignment('center');
    nameRng.setVerticalAlignment('middle');

    // 役職行
    const titleRng = dst.getRange(titleRow, bc, 1, BOX_W);
    titleRng.merge();
    titleRng.setValue(node.title);
    titleRng.setBackground(bg);
    titleRng.setFontWeight('normal');
    titleRng.setFontSize(TITLE_SIZE);
    titleRng.setFontColor(TITLE_COLOR);
    titleRng.setHorizontalAlignment('center');
    titleRng.setVerticalAlignment('middle');

    // 外枠罫線 (2行まとめて外側のみ, 内部横線なし)
    dst.getRange(nameRow, bc, BOX_H, BOX_W).setBorder(
      true, true, true, true, false, false,
      BOX_BORDER_C, SpreadsheetApp.BorderStyle.SOLID_MEDIUM
    );

    node.children.forEach(child => { connectors.push({ parent: node, child }); drawNode(child); });
  }
  roots.forEach(drawNode);

  // --- コネクタ線描画 ---
  connectors.forEach(({ parent, child }) => {
    const pMid   = parent.midCol;
    const cMid   = child.midCol;
    const midRow = parent.midRow;
    const pBot   = parent.row + BOX_H;
    const cTop   = child.row - 1;
    drawVLine(pMid, pBot, midRow);
    drawHLine(midRow, Math.min(pMid, cMid), Math.max(pMid, cMid));
    drawVLine(cMid, midRow + 1, cTop);
  });

  ui.alert(`✅ ${CHART_SHEET}に組織図を生成しました！`);
}