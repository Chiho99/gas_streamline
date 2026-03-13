function createSelectedOrgChart() {
  const ui = SpreadsheetApp.getUi();
  
  // 1. ユーザーに作成したい組織の識別子を入力してもらう
  const response = ui.prompt('組織図の作成', '作成したい組織の識別子を入力してください（例: A ）', ui.ButtonSet.OK_CANCEL);
  
  if (response.getSelectedButton() !== ui.Button.OK) return;
  
  const id = response.getResponseText().trim();
  const dataSheetName = "【" + id + "】データ";
  const drawSheetName = "【" + id + "】組織図";
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dataSheet = ss.getSheetByName(dataSheetName);
  
  if (!dataSheet) {
    ui.alert('エラー: シート「' + dataSheetName + '」が見つかりません。');
    return;
  }

  // 出力シートの準備（既存ならクリア、なければ新規作成）
  let drawSheet = ss.getSheetByName(drawSheetName);
  if (drawSheet) {
    drawSheet.clear();
    // 枠線を消去してリセット
    drawSheet.getRange(1, 1, drawSheet.getMaxRows(), drawSheet.getMaxColumns()).setBorder(false, false, false, false, false, false);
  } else {
    drawSheet = ss.insertSheet(drawSheetName);
  }
  
  // --- 以下、描画ロジック（前回の改良版をベース） ---
  
  const data = dataSheet.getDataRange().getValues();
  const memberData = [];
  for (let i = 1; i < data.length; i++) {
    const [name, title, reportsTo, color] = data[i];
    if (name) memberData.push({ name, title, reportsTo, color });
  }

  function getDepth(name, depth = 0) {
    const member = memberData.find(m => m.name === name);
    if (!member || !member.reportsTo || member.reportsTo === "") return depth;
    // 無限ループ防止（自分を報告先にしている場合など）
    if (member.reportsTo === name || depth > 10) return depth;
    return getDepth(member.reportsTo, depth + 1);
  }

  // 列幅の安全な設定
  const maxCols = drawSheet.getMaxColumns();
  for (let c = 1; c <= Math.min(maxCols, 50); c++) {
    drawSheet.setColumnWidth(c, 50);
  }

  const nodes = {};
  const depthCounts = {};

  memberData.forEach(member => {
    const depth = getDepth(member.name);
    if (!depthCounts[depth]) depthCounts[depth] = 0;
    depthCounts[depth]++;

    const row = 2 + (depth * 6);
    const col = 2 + (depthCounts[depth] - 1) * 6;
    
    // ボックス描画
    const box = drawSheet.getRange(row, col, 2, 2);
    box.merge().setBackground(member.color || "#ffffff");
    box.setBorder(true, true, true, true, null, null, "#444444", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    
    const cell = drawSheet.getRange(row, col);
    const rt = SpreadsheetApp.newRichTextValue()
      .setText(member.name + "\n" + member.title)
      .setTextStyle(0, member.name.length, SpreadsheetApp.newTextStyle().setBold(true).setFontSize(10).build())
      .setTextStyle(member.name.length, (member.name + "\n" + member.title).length, SpreadsheetApp.newTextStyle().setFontSize(8).setForegroundColor("#666666").build())
      .build();
    cell.setRichTextValue(rt).setWrap(true).setHorizontalAlignment("center").setVerticalAlignment("middle");

    nodes[member.name] = { row, col };
  });

  // 線の描画
  memberData.forEach(member => {
    if (member.reportsTo && nodes[member.reportsTo] && nodes[member.name]) {
      const p = nodes[member.reportsTo];
      const c = nodes[member.name];
      if (c.row > p.row) {
        drawSheet.getRange(p.row + 2, c.col + 1, c.row - (p.row + 2), 1)
                 .setBorder(null, true, null, null, null, null, "#999999", SpreadsheetApp.BorderStyle.SOLID);
      }
    }
  });

  drawSheet.activate();
  ui.alert('「' + drawSheetName + '」を更新しました。');
}

// スプレッドシートを開いた時にメニューを追加する設定
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('組織図ツール')
    .addItem('組織図を作成・更新', 'createSelectedOrgChart')
    .addToUi();
}