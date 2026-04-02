function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("メール振り分け")
    .addItem("進捗パネルを開く", "showProgressSidebar")
    .addSeparator()
    .addItem("本番実行", "applyCorporateLabels")
    .addItem("テスト実行", "previewCorporateLabels")
    .addItem("本番実行（選択ラベルのみ）", "applyCorporateLabelsForSelectedLabels")
    .addSeparator()
    .addItem("再開", "resumeCorporateLabels")
    .addItem("再開（選択ラベルのみ）", "resumeCorporateLabelsForSelectedLabels")
    .addSeparator()
    .addItem("件名/本文・メアド除外シートを準備", "setupExclusionRegexSheet")
    .addItem("実行対象ラベルシートを更新", "setupExecutionLabelSheet")
    .addItem("空ラベルを一括削除", "deleteEmptyUserLabels")
    .addSeparator()
    .addItem("進捗をリセット", "resetCorporateLabelProgress")
    .addToUi();
}

function onInstall() {
  onOpen();
}

function showProgressSidebar() {
  const html = HtmlService.createHtmlOutputFromFile("ProgressSidebar")
    .setTitle("メール振り分け進捗");
  SpreadsheetApp.getUi().showSidebar(html);
}

function previewCorporateLabels() {
  runCorporateLabeling({ mode: "test", verbose: true });
}

function applyCorporateLabels() {
  runCorporateLabeling({ mode: "prod", verbose: true });
}

function applyCorporateLabelsByTrigger() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    Logger.log("別の処理が実行中のためスキップしました");
    return;
  }

  try {
    clearSavedContinuationTrigger();

    const progress = getSavedProgress();

    if (progress) {
      Logger.log(`前回の続きから再開します: nextIndex=${progress.nextIndex}`);
      runCorporateLabeling({ mode: progress.mode || "prod", verbose: false, resume: true });
      return;
    }

    Logger.log("新規実行を開始します");
    runCorporateLabeling({ mode: "prod", verbose: false });
  } finally {
    lock.releaseLock();
  }
}

function resumeCorporateLabels() {
  runCorporateLabeling({ mode: "prod", verbose: true, resume: true });
}

function resetCorporateLabelProgress() {
  PropertiesService.getScriptProperties().deleteProperty(PROGRESS_KEY);
  Logger.log("進捗をリセットしました");
}

function setupExclusionRegexSheet() {
  const ss = getOrCreateResultSpreadsheet();
  let contentSheet = ss.getSheetByName(EXCLUSION_CONTENT_SHEET_NAME);
  if (!contentSheet) {
    contentSheet = ss.insertSheet(EXCLUSION_CONTENT_SHEET_NAME);
    contentSheet.getRange(1, 1, 1, 3).setValues([["部分一致文字列", "名称", "メモ"]]);
    contentSheet.getRange(2, 1, 3, 3).setValues([
      ["委託作業実績通知書", "税理士", "件名一致の例"],
      ["7月分会費のご請求", "顧問先", "本文一致の例"],
      ["重要なお知らせ\n至急", "重要連絡", "1セルに複数入力可"]
    ]);
  } else {
    normalizeExclusionRegexSheet(contentSheet);
  }
  contentSheet.setFrozenRows(1);
  contentSheet.autoResizeColumns(1, 3);

  let emailSheet = getExclusionSheet(ss);
  if (!emailSheet) {
    emailSheet = ss.insertSheet(EXCLUSION_REGEX_SHEET_NAME);
    emailSheet.getRange(1, 1, 1, 3).setValues([["部分一致文字列", "名称", "メモ"]]);
    emailSheet.getRange(2, 1, 3, 3).setValues([
      ["example.com,\nexample.net", "example", "1セルに複数入力可"],
      ["boss@", "重要送信者", "メアド部分一致の例"],
      ["freewell.co.jp", "フリーウェル", "ドメイン一致の例"]
    ]);
  } else {
    normalizeExclusionRegexSheet(emailSheet);
  }
  emailSheet.setFrozenRows(1);
  emailSheet.autoResizeColumns(1, 3);

  Logger.log(`除外件名本文部分一致シート・除外メアド部分一致シートを確認しました: ${ss.getUrl()}`);
}

function setupExecutionLabelSheet() {
  const ss = getOrCreateResultSpreadsheet();
  let sheet = ss.getSheetByName(TARGET_LABEL_SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(TARGET_LABEL_SHEET_NAME);
    sheet.getRange(1, 1, 1, 2).setValues([["実行対象", "既存ラベル名"]]);
  }

  const existingMap = getExistingExecutionLabelMap(sheet);

  const labels = GmailApp.getUserLabels()
    .map(label => label.getName())
    .filter(name => name && name !== PARENT_LABEL)
    .sort((a, b) => a.localeCompare(b, "ja"));

  const values = labels.map(name => [existingMap.get(name) || false, name]);

  sheet.clearContents();
  sheet.getRange(1, 1, 1, 2).setValues([["実行対象", "既存ラベル名"]]);

  if (values.length > 0) {
    sheet.getRange(2, 1, values.length, 2).setValues(values);
    sheet.getRange(2, 1, values.length, 1).insertCheckboxes();
  }

  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, 2);

  Logger.log(`実行対象ラベル一覧を更新しました: ${ss.getUrl()}`);
}

function deleteEmptyUserLabels() {
  const labels = GmailApp.getUserLabels()
    .filter(label => isDeletableEmptyLabel(label))
    .sort((a, b) => a.getName().localeCompare(b.getName(), "ja"));

  let deletedCount = 0;

  for (const label of labels) {
    const name = label.getName();
    label.deleteLabel();
    deletedCount++;
    Logger.log(`空ラベルを削除しました: ${name}`);
  }

  SpreadsheetApp.getUi().alert(`空ラベルを ${deletedCount} 件削除しました。`);
}

function isDeletableEmptyLabel(label) {
  const name = label.getName();
  if (!name) return false;
  if (name === PARENT_LABEL || name === IMPORTANT_LABEL) return false;
  if (label.getThreads(0, 1).length > 0) return false;

  const prefix = `${name}/`;
  const hasChildren = GmailApp.getUserLabels().some(other => other.getName().startsWith(prefix));
  return !hasChildren;
}

function getExistingExecutionLabelMap(sheet) {
  const lastRow = sheet.getLastRow();
  const map = new Map();

  if (lastRow < 2) {
    return map;
  }

  const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();

  for (const [checked, labelName] of values) {
    const normalized = String(labelName).trim();
    if (!normalized) continue;
    map.set(normalized, checked === true);
  }

  return map;
}

function applyCorporateLabelsForSelectedLabels() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    Logger.log("別の処理が実行中のためスキップしました");
    return;
  }

  try {
    const progress = getSavedProgress();

    if (progress && progress.sourceLabelNames && progress.sourceLabelNames.length > 0) {
      Logger.log(`前回の続きから再開します: nextIndex=${progress.nextIndex}`);
      Logger.log(`再開ラベル: ${progress.sourceLabelNames.join(", ")}`);
      runCorporateLabeling({
        mode: progress.mode || "prod",
        verbose: true,
        resume: true
      });
      return;
    }

    const selectedLabelNames = getSelectedExecutionLabels();

    if (selectedLabelNames.length === 0) {
      throw new Error("実行対象ラベルが選択されていません。実行対象ラベルシートでチェックを入れてください。");
    }

    Logger.log(`選択ラベル: ${selectedLabelNames.join(", ")}`);
    runCorporateLabeling({
      mode: "prod",
      verbose: true,
      sourceLabelNames: selectedLabelNames,
      removeSourceLabels: true
    });
  } finally {
    lock.releaseLock();
  }
}

function resumeCorporateLabelsForSelectedLabels() {
  const progress = getSavedProgress();

  if (!progress || !progress.sourceLabelNames || progress.sourceLabelNames.length === 0) {
    throw new Error("再開用の進捗がありません。先に applyCorporateLabelsForSelectedLabels() を実行してください。");
  }

  Logger.log(`再開ラベル: ${progress.sourceLabelNames.join(", ")}`);
  runCorporateLabeling({
    mode: "prod",
    verbose: true,
    sourceLabelNames: progress.sourceLabelNames,
    removeSourceLabels: progress.removeSourceLabels === true,
    resume: true
  });
}
