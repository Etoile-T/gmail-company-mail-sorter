const PROPERTY_KEY = "AUTO_LABEL_RESULT_SHEET_ID";
const PARENT_LABEL = "8.自動振り分け";
const MIN_COUNT = 1;
const ARCHIVE_AFTER_LABEL = true;
const TARGET_LABEL_SHEET_NAME = "実行対象ラベル";
const EXCLUSION_CONTENT_SHEET_NAME = "除外件名本文部分一致";
const EXCLUSION_REGEX_SHEET_NAME = "除外メアド部分一致";
const LEGACY_EXCLUSION_REGEX_SHEET_NAME = "除外メアド正規表現";
const IMPORTANT_LABEL = "00.最重要";
const PROVIDER_GROUP_RULES = [
  { pattern: /(^|\.)rakuten\.co\.jp$/i, groupName: "楽天" },
  { pattern: /(^|\.)amazon\.[a-z.]+$/i, groupName: "Amazon" },
  { pattern: /(^|\.)yahoo\.co\.jp$/i, groupName: "Yahoo" }
];
const PROGRESS_KEY = "AUTO_LABEL_PROGRESS_V1";
const LIVE_STATUS_KEY = "AUTO_LABEL_LIVE_STATUS_V1";
const BATCH_SIZE = 50;
const MAX_THREADS_PER_RUN = 100;
const CONTINUATION_TRIGGER_ID_KEY = "AUTO_LABEL_CONTINUATION_TRIGGER_ID";
const CONTINUATION_TRIGGER_DELAY_MS = 1 * 1000;
const REMOVE_ALL_EXISTING_LABELS_ON_MOVE = true;

/* ========= 実行入口 ========= */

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

function getProgressStatus() {
  const raw = PropertiesService.getScriptProperties().getProperty(LIVE_STATUS_KEY);
  if (!raw) {
    return {
      state: "idle",
      title: "待機中",
      message: "実行されていません"
    };
  }

  try {
    return JSON.parse(raw);
  } catch (error) {
    return {
      state: "error",
      title: "進捗読込エラー",
      message: error.message
    };
  }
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

function regroupExistingAutoLabels() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    Logger.log("別の処理が実行中のためスキップしました");
    return;
  }

  try {
    const progress = getSavedProgress();

    if (progress && progress.jobType === "regroup_existing_auto_labels") {
      Logger.log(`前回の続きから再開します: nextIndex=${progress.nextIndex}`);
      regroupExistingAutoLabelsCore({ verbose: true, resume: true });
      return;
    }

    regroupExistingAutoLabelsCore({ verbose: true, resume: false });
  } finally {
    lock.releaseLock();
  }
}

function regroupExistingAutoLabelsByTrigger() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    Logger.log("別の処理が実行中のためスキップしました");
    return;
  }

  try {
    clearSavedContinuationTrigger();

    const progress = getSavedProgress();
    if (progress && progress.jobType === "regroup_existing_auto_labels") {
      Logger.log(`前回の続きから再開します: nextIndex=${progress.nextIndex}`);
      regroupExistingAutoLabelsCore({ verbose: false, resume: true });
      return;
    }

    Logger.log("既存の自動振り分けラベル再編成を開始します");
    regroupExistingAutoLabelsCore({ verbose: false, resume: false });
  } finally {
    lock.releaseLock();
  }
}

function regroupExistingAutoLabelsCore({ verbose = false, resume = false }) {
  const ss = getOrCreateResultSpreadsheet();
  const progress = resume ? getSavedProgress() : null;

  if (resume && (!progress || progress.jobType !== "regroup_existing_auto_labels")) {
    throw new Error("再開できる進捗がありません。最初から実行してください。");
  }

  const sheet = resume && progress && progress.sheetId
    ? ss.getSheetById(progress.sheetId)
    : ss.insertSheet(`【既存再編】${formatTimestamp(new Date())}`);

  if (!sheet) {
    throw new Error("出力先シートの取得に失敗しました。");
  }

  if (!resume) {
    sheet.appendRow([
      "No",
      "処理結果",
      "移動前ラベル",
      "移動後ラベル",
      "メールアドレス",
      "From全文",
      "件名",
      "ThreadID",
      "備考"
    ]);
  }

  const exclusionRules = getEnabledExclusionRuleSet();
  const myAliases = getMyAddresses();
  const labels = getExistingAutoLeafLabels();
  const startIndex = resume && progress ? Number(progress.nextIndex || 0) : 0;
  const endIndex = Math.min(startIndex + MAX_THREADS_PER_RUN, labels.length);
  const rows = [];
  let no = resume && progress ? Number(progress.lastNo || 0) : 0;
  let movedThreadCount = 0;
  let createdLabelCount = 0;
  let removedSourceLabelCount = 0;

  Logger.log(`開始: ${labels.length}ラベル`);
  Logger.log(`今回処理範囲: ${startIndex} - ${Math.max(endIndex - 1, startIndex)}`);
  updateLiveStatus({
    state: "running",
    title: "既存自動振り分けラベル再編成",
    message: "再編成を実行中です",
    jobType: "regroup_existing_auto_labels",
    mode: "prod",
    current: startIndex,
    total: labels.length,
    movedThreadCount,
    createdLabelCount,
    removedSourceLabelCount
  });

  for (let i = startIndex; i < endIndex; i++) {
    const sourceLabel = labels[i];
    const sourceLabelName = sourceLabel.getName();
    let start = 0;

    while (true) {
      const threads = sourceLabel.getThreads(start, 100);
      if (!threads.length) break;

      for (const thread of threads) {
        const messages = thread.getMessages();
        if (!messages.length) continue;

        const msg = messages[0];
        const subject = msg.getSubject();
        const exclusionInfo = findExclusionMatchInMessages(messages, exclusionRules, myAliases);
        const exclusionMatch = exclusionInfo ? exclusionInfo.rule : null;
        const from = exclusionInfo ? exclusionInfo.from : msg.getFrom();
        const email = exclusionInfo ? exclusionInfo.email : extractEmailOnly(from);
        const labelRoute = exclusionMatch
          ? buildImportantLabelRouteFromRule(exclusionInfo && exclusionInfo.routeSource ? exclusionInfo.routeSource : from, exclusionMatch)
          : extractLabelRoute(from);

        if (!labelRoute || !labelRoute.labelName) continue;

        const targetLabelName = labelRoute.labelName;
        if (targetLabelName === sourceLabelName) {
          continue;
        }

        let targetLabel = GmailApp.getUserLabelByName(targetLabelName);
        if (!targetLabel) {
          targetLabel = GmailApp.createLabel(targetLabelName);
          createdLabelCount++;
          if (verbose) {
            Logger.log(`ラベルを作成しました: ${targetLabelName}`);
          }
        }

        thread.addLabel(targetLabel);

        if (REMOVE_ALL_EXISTING_LABELS_ON_MOVE) {
          removedSourceLabelCount += removeAllUserLabelsExcept(thread, [targetLabelName], {
            verbose,
            subject
          });
        } else {
          thread.removeLabel(sourceLabel);
          removedSourceLabelCount++;
        }

        movedThreadCount++;
        no++;

        rows.push([
          no,
          "既存自動振り分け再編",
          sourceLabelName,
          targetLabelName,
          email,
          from,
          subject,
          thread.getId(),
          exclusionMatch ? `除外条件一致: ${exclusionMatch.pattern}` : ""
        ]);

        if (verbose) {
          Logger.log(`${sourceLabelName} から ${targetLabelName} へ移動しました: ${subject}`);
        }

        if (rows.length >= BATCH_SIZE) {
          sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
          rows.length = 0;
        }
      }

      start += threads.length;
      if (threads.length < 100) break;
    }

    updateLiveStatus({
      state: "running",
      title: "既存自動振り分けラベル再編成",
      message: `${sourceLabelName} を再編成中`,
      jobType: "regroup_existing_auto_labels",
      mode: "prod",
      current: i + 1,
      total: labels.length,
      currentLabelName: sourceLabelName,
      movedThreadCount,
      createdLabelCount,
      removedSourceLabelCount
    });
  }

  if (rows.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  }

  const hasMore = endIndex < labels.length;

  if (hasMore) {
    saveProgress({
      jobType: "regroup_existing_auto_labels",
      sheetId: sheet.getSheetId(),
      nextIndex: endIndex,
      lastNo: no
    });
    ensureContinuationTrigger("regroupExistingAutoLabelsByTrigger");
  } else {
    clearProgress();
    clearSavedContinuationTrigger();
  }

  if (verbose) {
    Logger.log(`作成したラベル数: ${createdLabelCount}`);
    Logger.log(`移動した件数: ${movedThreadCount}`);
    Logger.log(`外した元ラベル数: ${removedSourceLabelCount}`);
    if (hasMore) {
      Logger.log(`続きがあります。regroupExistingAutoLabels() を実行してください。次の開始位置: ${endIndex}`);
    } else {
      Logger.log("既存の自動振り分けラベル再編成が完了しました");
    }
  }

  Logger.log(hasMore ? "完了（一部）" : "完了");
}

function getExistingAutoLeafLabels() {
  return GmailApp.getUserLabels()
    .filter(label => {
      const name = label.getName();
      if (name === IMPORTANT_LABEL) return false;
      if (!name.startsWith(`${PARENT_LABEL}/`)) return false;
      const rest = name.slice(`${PARENT_LABEL}/`.length);
      if (!rest) return false;
      const depth = rest.split("/").length;
      return depth === 1;
    })
    .sort((a, b) => a.getName().localeCompare(b.getName(), "ja"));
}

/* ========= メイン ========= */

function runCorporateLabeling({ mode, verbose = false, sourceLabelNames = [], removeSourceLabels = false, resume = false }) {
  const isTest = mode === "test";
  const modeLabel = isTest ? "【テスト】" : "【本番】";
  const progress = resume ? getSavedProgress() : null;

  if (resume && !progress) {
    throw new Error("再開できる進捗がありません。最初から実行してください。");
  }

  const effectiveSourceLabelNames = resume ? (progress.sourceLabelNames || []) : sourceLabelNames;
  const effectiveRemoveSourceLabels = resume ? progress.removeSourceLabels === true : removeSourceLabels;

  const ss = getOrCreateResultSpreadsheet();
  const sheet = resume && progress && progress.sheetId
    ? ss.getSheetById(progress.sheetId)
    : ss.insertSheet(`${modeLabel}${formatTimestamp(new Date())}`);

  if (!sheet) {
    throw new Error("出力先シートの取得に失敗しました。");
  }

  if (!resume) {
    sheet.appendRow([
      "No",
      "処理結果",
      "想定企業名",
      "メールアドレス",
      "From全文",
      "件名",
      "ThreadID",
      "備考"
    ]);
  }

  const myAliases = getMyAddresses();
  const exclusionRules = getEnabledExclusionRuleSet();
  const threads = getTargetThreads(effectiveSourceLabelNames, exclusionRules, myAliases);
  const startIndex = resume && progress ? Number(progress.nextIndex || 0) : 0;
  const endIndex = Math.min(startIndex + MAX_THREADS_PER_RUN, threads.length);

  const grouped = {};
  const rows = [];
  const sourceLabelObjects = {};
  let createdLabelCount = 0;
  let movedThreadCount = 0;
  let removedSourceLabelCount = 0;
  let no = resume && progress ? Number(progress.lastNo || 0) : 0;

  for (const labelName of effectiveSourceLabelNames) {
    const label = GmailApp.getUserLabelByName(labelName);
    if (label) {
      sourceLabelObjects[labelName] = label;
    }
  }

  Logger.log(`開始: ${threads.length}件`);
  Logger.log(`今回処理範囲: ${startIndex} - ${Math.max(endIndex - 1, startIndex)}`);
  if (effectiveSourceLabelNames.length > 0) {
    Logger.log(`対象既存ラベル: ${effectiveSourceLabelNames.join(", ")}`);
  }
  updateLiveStatus({
    state: "running",
    title: isTest ? "テスト実行" : "本番実行",
    message: "メール振り分けを実行中です",
    jobType: "run_corporate_labeling",
    mode,
    current: startIndex,
    total: threads.length,
    movedThreadCount,
    createdLabelCount,
    removedSourceLabelCount
  });

  for (let i = startIndex; i < endIndex; i++) {
    const thread = threads[i];
    const messages = thread.getMessages();
    if (!messages.length) continue;

    const msg = messages[0];
    const subject = msg.getSubject();
    const exclusionInfo = findExclusionMatchInMessages(messages, exclusionRules, myAliases);
    const exclusionMatch = exclusionInfo ? exclusionInfo.rule : null;
    const from = exclusionInfo ? exclusionInfo.from : msg.getFrom();
    const email = exclusionInfo ? exclusionInfo.email : extractEmailOnly(from);

    if (!exclusionMatch && hasMyReply(messages, myAliases)) {
      continue;
    }

    const labelRoute = exclusionMatch
      ? buildImportantLabelRouteFromRule(exclusionInfo && exclusionInfo.routeSource ? exclusionInfo.routeSource : from, exclusionMatch)
      : extractLabelRoute(from);

    if (!labelRoute || !labelRoute.labelName) continue;

    if (!grouped[labelRoute.labelName]) {
      grouped[labelRoute.labelName] = {
        outputCompanyName: labelRoute.outputCompanyName,
        providerGroupName: labelRoute.providerGroupName,
        items: []
      };
    }

    grouped[labelRoute.labelName].items.push({
      thread,
      from,
      subject,
      email,
      exclusionMatch
    });

    updateLiveStatus({
      state: "running",
      title: isTest ? "テスト実行" : "本番実行",
      message: `${labelRoute.labelName} を判定中`,
      jobType: "run_corporate_labeling",
      mode,
      current: i + 1,
      total: threads.length,
      currentLabelName: labelRoute.labelName,
      movedThreadCount,
      createdLabelCount,
      removedSourceLabelCount
    });
  }

  for (const labelName in grouped) {
    const group = grouped[labelName];
    const items = group.items;

    if (items.length < MIN_COUNT) continue;

    const outputCompanyName = group.providerGroupName
      ? `${group.providerGroupName} / ${group.outputCompanyName}`
      : group.outputCompanyName;
    let label = GmailApp.getUserLabelByName(labelName);

    if (!label && !isTest) {
      label = GmailApp.createLabel(labelName);
      createdLabelCount++;

      if (verbose) {
        Logger.log(`ラベルを作成しました: ${labelName}`);
      }
    }

    for (const item of items) {
      const thread = item.thread;
      const subject = item.subject;
      const from = item.from;
      const email = item.email;
      const exclusionMatch = item.exclusionMatch;

      let result = "テスト";

      if (!isTest) {
        if (!label) {
          label = GmailApp.getUserLabelByName(labelName);
        }

        thread.addLabel(label);

        if (REMOVE_ALL_EXISTING_LABELS_ON_MOVE) {
          removedSourceLabelCount += removeAllUserLabelsExcept(thread, [labelName], {
            verbose,
            subject
          });
        } else if (effectiveRemoveSourceLabels && effectiveSourceLabelNames.length > 0) {
          for (const sourceLabelName of effectiveSourceLabelNames) {
            const sourceLabel = sourceLabelObjects[sourceLabelName];
            if (sourceLabel) {
              thread.removeLabel(sourceLabel);
              removedSourceLabelCount++;

              if (verbose) {
                Logger.log(`${sourceLabelName} を外しました: ${subject}`);
              }
            }
          }
        }

        if (ARCHIVE_AFTER_LABEL) {
          thread.moveToArchive();
        }

        movedThreadCount++;
        result = REMOVE_ALL_EXISTING_LABELS_ON_MOVE || effectiveRemoveSourceLabels
          ? "ラベル付与＋既存ラベル解除"
          : "ラベル付与";

        if (verbose) {
          Logger.log(`${labelName} に移動しました: ${subject}`);
        }
      }

      no++;

      rows.push([
        no,
        result,
        outputCompanyName,
        email,
        from,
        subject,
        thread.getId(),
        exclusionMatch ? `除外条件一致: ${exclusionMatch.pattern}` : ""
      ]);

      if (rows.length >= BATCH_SIZE) {
        sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
        rows.length = 0;
      }
    }
  }

  if (rows.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  }

  const hasMore = endIndex < threads.length;

  if (hasMore) {
    saveProgress({
      jobType: "run_corporate_labeling",
      mode,
      sheetId: sheet.getSheetId(),
      nextIndex: endIndex,
      lastNo: no,
      sourceLabelNames: effectiveSourceLabelNames,
      removeSourceLabels: effectiveRemoveSourceLabels
    });
    ensureContinuationTrigger();
    updateLiveStatus({
      state: "waiting",
      title: isTest ? "テスト実行" : "本番実行",
      message: "続きがあります。自動で再開待ちです",
      jobType: "run_corporate_labeling",
      mode,
      current: endIndex,
      total: threads.length,
      movedThreadCount,
      createdLabelCount,
      removedSourceLabelCount
    });
  } else {
    clearProgress();
    clearSavedContinuationTrigger();
    updateLiveStatus({
      state: "completed",
      title: isTest ? "テスト実行" : "本番実行",
      message: "完了しました",
      jobType: "run_corporate_labeling",
      mode,
      current: threads.length,
      total: threads.length,
      movedThreadCount,
      createdLabelCount,
      removedSourceLabelCount
    });
  }

  if (verbose) {
    if (isTest) {
      Logger.log(`テスト完了: ${no}件を出力しました`);
    } else {
      Logger.log(`作成したラベル数: ${createdLabelCount}`);
      Logger.log(`移動した件数: ${movedThreadCount}`);
      if (effectiveRemoveSourceLabels) {
        Logger.log(`外した元ラベル数: ${removedSourceLabelCount}`);
      }
      if (hasMore) {
        Logger.log(`続きがあります。resumeCorporateLabels() または resumeCorporateLabelsForSelectedLabels() を実行してください。次の開始位置: ${endIndex}`);
      } else {
        Logger.log("本番処理が完了しました");
      }
    }
  }

  Logger.log(hasMore ? "完了（一部）" : "完了");
}

/* ========= スプレッドシート管理 ========= */

function getTargetThreads(sourceLabelNames, exclusionRules = [], myAddresses = []) {
  const threadMap = new Map();
  const inboxThreads = GmailApp.search("in:inbox");

  for (const thread of inboxThreads) {
    threadMap.set(thread.getId(), thread);
  }

  if (sourceLabelNames && sourceLabelNames.length > 0) {
    for (const labelName of sourceLabelNames) {
      const label = GmailApp.getUserLabelByName(labelName);
      if (!label) continue;

      let start = 0;
      while (true) {
        const threads = label.getThreads(start, 100);
        if (!threads.length) break;

        for (const thread of threads) {
          threadMap.set(thread.getId(), thread);
        }

        start += threads.length;
        if (threads.length < 100) break;
      }
    }
  }

  const importantSentThreads = getImportantSentThreads(exclusionRules, myAddresses);
  for (const thread of importantSentThreads) {
    threadMap.set(thread.getId(), thread);
  }

  return Array.from(threadMap.values());
}

function getImportantSentThreads(rules, myAddresses) {
  if (!rules || rules.length === 0) {
    return [];
  }

  const threadMap = new Map();
  let start = 0;

  while (true) {
    const threads = GmailApp.search("in:sent", start, 100);
    if (!threads.length) break;

    for (const thread of threads) {
      if (threadMap.has(thread.getId())) continue;
      const messages = thread.getMessages();
      if (hasImportantSentMessage(messages, rules, myAddresses)) {
        threadMap.set(thread.getId(), thread);
      }
    }

    start += threads.length;
    if (threads.length < 100) break;
  }

  return Array.from(threadMap.values());
}

function hasImportantSentMessage(messages, rules, myAddresses) {
  if (!messages || messages.length === 0) {
    return false;
  }

  return !!findExclusionMatchInMessages(messages, rules, myAddresses);
}

function getEnabledExclusionRuleSet() {
  const ss = getOrCreateResultSpreadsheet();

  return {
    contentRules: getRulesFromSheets(getContentExclusionSheets(ss)),
    emailRules: getRulesFromSheets(getEmailExclusionSheets(ss))
  };
}

function getRulesFromSheets(sheets) {
  if (!sheets || sheets.length === 0) {
    return [];
  }

  const rules = [];

  for (const sheet of sheets) {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) continue;

    const headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 3)).getValues()[0].map(v => String(v || "").trim());
    const isLegacyLayout = headers[0] === "有効";
    const values = sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), 3)).getValues();

    for (const row of values) {
      const pattern = isLegacyLayout ? row[1] : row[0];
      const labelName = isLegacyLayout ? row[2] : row[1];
      const memo = isLegacyLayout ? row[3] : row[2];
      const patternTexts = splitExclusionPatterns(pattern);
      if (patternTexts.length === 0) continue;

      for (const patternText of patternTexts) {
        rules.push({
          pattern: patternText,
          normalizedPattern: patternText.toLowerCase(),
          labelName: sanitizeLabelPath(labelName),
          memo: String(memo || "").trim()
        });
      }
    }
  }

  return rules;
}

function splitExclusionPatterns(value) {
  return String(value || "")
    .split(/\r?\n|[,、;；]/)
    .map(v => String(v || "").trim())
    .filter(Boolean);
}

function getExclusionSheet(ss) {
  return ss.getSheetByName(EXCLUSION_REGEX_SHEET_NAME)
    || ss.getSheetByName(LEGACY_EXCLUSION_REGEX_SHEET_NAME);
}

function getExclusionSheets(ss) {
  const sheets = [];
  const current = ss.getSheetByName(EXCLUSION_REGEX_SHEET_NAME);
  const legacy = ss.getSheetByName(LEGACY_EXCLUSION_REGEX_SHEET_NAME);

  if (current) sheets.push(current);
  if (legacy && (!current || legacy.getSheetId() !== current.getSheetId())) {
    sheets.push(legacy);
  }

  return sheets;
}

function getContentExclusionSheets(ss) {
  const sheet = ss.getSheetByName(EXCLUSION_CONTENT_SHEET_NAME);
  return sheet ? [sheet] : [];
}

function getEmailExclusionSheets(ss) {
  return getExclusionSheets(ss);
}

function normalizeExclusionRegexSheet(sheet) {
  const lastRow = sheet.getLastRow();
  const lastColumn = Math.max(sheet.getLastColumn(), 3);
  const values = lastRow >= 1 ? sheet.getRange(1, 1, lastRow, lastColumn).getValues() : [];

  if (!values.length) {
    sheet.getRange(1, 1, 1, 3).setValues([["部分一致文字列", "名称", "メモ"]]);
    return;
  }

  const headers = values[0].map(v => String(v || "").trim());
  const migratedRows = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const pattern = headers[0] === "有効" ? row[1] : row[0];
    const labelName = headers[0] === "有効" ? row[2] : row[1];
    const memo = headers[0] === "有効" ? row[3] : row[2];

    migratedRows.push([
      String(pattern || "").trim(),
      String(labelName || "").trim(),
      String(memo || "").trim()
    ]);
  }

  if (sheet.getMaxColumns() > 3) {
    sheet.deleteColumns(4, sheet.getMaxColumns() - 3);
  }
  if (sheet.getMaxColumns() < 3) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), 3 - sheet.getMaxColumns());
  }

  sheet.clearContents();
  sheet.getRange(1, 1, 1, 3).setValues([["部分一致文字列", "名称", "メモ"]]);

  const filteredRows = migratedRows.filter(([pattern, labelName, memo]) => pattern || labelName || memo);
  if (filteredRows.length > 0) {
    sheet.getRange(2, 1, filteredRows.length, 3).setValues(filteredRows);
  }
}

function matchExclusionRule(text, rules) {
  if (!text || !rules || rules.length === 0) {
    return null;
  }

  const normalizedText = String(text).toLowerCase();

  for (const rule of rules) {
    if (rule.normalizedPattern && normalizedText.includes(rule.normalizedPattern)) {
      return rule;
    }
  }

  return null;
}

function findExclusionMatchInMessages(messages, rules, myAddresses = []) {
  if (!messages || messages.length === 0) {
    return null;
  }

  const contentRules = rules && rules.contentRules ? rules.contentRules : [];
  const emailRules = rules && rules.emailRules ? rules.emailRules : [];

  for (const msg of messages) {
    const from = msg.getFrom();
    const email = extractEmailOnly(from);
    const isMyMessage = myAddresses.includes(email);
    const subject = msg.getSubject();
    const subjectRule = matchExclusionRule(subject, contentRules);
    if (subjectRule) {
      return { rule: subjectRule, from, email, routeSource: isMyMessage ? resolveRouteSourceForMyMessage(msg, email) : from, matchedBy: "subject" };
    }

    const body = msg.getPlainBody();
    const bodyRule = matchExclusionRule(body, contentRules);
    if (bodyRule) {
      return { rule: bodyRule, from, email, routeSource: isMyMessage ? resolveRouteSourceForMyMessage(msg, email) : from, matchedBy: "body" };
    }

    if (isMyMessage) {
      const recipients = extractEmailsFromHeader(msg.getTo())
        .concat(extractEmailsFromHeader(msg.getCc()))
        .concat(extractEmailsFromHeader(msg.getBcc()));

      for (const recipient of recipients) {
        const rule = matchExclusionRule(recipient, emailRules);
        if (rule) {
          return { rule, from, email: recipient, routeSource: recipient, matchedBy: "email" };
        }
      }
    } else {
      const rule = matchExclusionRule(email, emailRules);
      if (rule) {
        return { rule, from, email, routeSource: from, matchedBy: "email" };
      }
    }
  }

  return null;
}

function resolveRouteSourceForMyMessage(message, fallbackEmail) {
  const recipients = extractEmailsFromHeader(message.getTo())
    .concat(extractEmailsFromHeader(message.getCc()))
    .concat(extractEmailsFromHeader(message.getBcc()));

  return recipients[0] || fallbackEmail;
}

function getSelectedExecutionLabels() {
  const ss = getOrCreateResultSpreadsheet();
  const sheet = ss.getSheetByName(TARGET_LABEL_SHEET_NAME);

  if (!sheet) {
    throw new Error(`シート ${TARGET_LABEL_SHEET_NAME} がありません。setupExecutionLabelSheet() を先に実行してください。`);
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [];
  }

  const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();

  return values
    .filter(([checked, labelName]) => checked === true && String(labelName).trim() !== "")
    .map(([, labelName]) => String(labelName).trim());
}

function ensureContinuationTrigger(handlerFunctionName = "applyCorporateLabelsByTrigger") {
  clearSavedContinuationTrigger();

  const trigger = ScriptApp.newTrigger(handlerFunctionName)
    .timeBased()
    .after(CONTINUATION_TRIGGER_DELAY_MS)
    .create();

  PropertiesService.getScriptProperties().setProperty(CONTINUATION_TRIGGER_ID_KEY, trigger.getUniqueId());
  Logger.log(`続き実行トリガーを作成しました: ${trigger.getUniqueId()}`);
}

function clearSavedContinuationTrigger() {
  const props = PropertiesService.getScriptProperties();
  const triggerId = props.getProperty(CONTINUATION_TRIGGER_ID_KEY);

  if (!triggerId) {
    return;
  }

  const triggers = ScriptApp.getProjectTriggers();
  for (const trigger of triggers) {
    if (trigger.getUniqueId && trigger.getUniqueId() === triggerId) {
      ScriptApp.deleteTrigger(trigger);
      break;
    }
  }

  props.deleteProperty(CONTINUATION_TRIGGER_ID_KEY);
}

function saveProgress(progress) {
  PropertiesService.getScriptProperties().setProperty(PROGRESS_KEY, JSON.stringify(progress));
}

function getSavedProgress() {
  const raw = PropertiesService.getScriptProperties().getProperty(PROGRESS_KEY);
  return raw ? JSON.parse(raw) : null;
}

function clearProgress() {
  PropertiesService.getScriptProperties().deleteProperty(PROGRESS_KEY);
}

function updateLiveStatus(status) {
  const nextStatus = Object.assign({
    updatedAt: new Date().toISOString()
  }, status || {});
  PropertiesService.getScriptProperties().setProperty(LIVE_STATUS_KEY, JSON.stringify(nextStatus));
}

function getOrCreateResultSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  const activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  if (activeSpreadsheet) {
    props.setProperty(PROPERTY_KEY, activeSpreadsheet.getId());
    return activeSpreadsheet;
  }

  let sheetId = props.getProperty(PROPERTY_KEY);

  if (sheetId) {
    return SpreadsheetApp.openById(sheetId);
  }

  const ss = SpreadsheetApp.create("Gmail企業メール自動振り分けログ");

  props.setProperty(PROPERTY_KEY, ss.getId());

  Logger.log("新規スプレッドシート作成: " + ss.getUrl());

  return ss;
}

/* ========= 自分返信除外 ========= */

function getMyAddresses() {
  const aliases = GmailApp.getAliases().map(v => v.toLowerCase());
  const primary = Session.getActiveUser().getEmail().toLowerCase();

  return [...new Set([primary, ...aliases])];
}

function hasMyReply(messages, myAddresses) {
  for (const msg of messages) {
    const from = extractEmailOnly(msg.getFrom());

    if (myAddresses.includes(from)) {
      return true;
    }
  }

  return false;
}

function extractEmailOnly(from) {
  const text = String(from || "").trim();
  const angleMatch = text.match(/<\s*([A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,})\s*>/i);
  if (angleMatch) {
    return angleMatch[1].trim().toLowerCase();
  }

  const emailMatch = text.match(/([A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,})/i);
  return emailMatch ? emailMatch[1].trim().toLowerCase() : text.toLowerCase();
}

function extractEmailsFromHeader(header) {
  return String(header || "")
    .split(",")
    .map(part => extractEmailOnly(part))
    .filter(Boolean);
}

/* ========= From解析 ========= */

function parseFromHeader(from) {
  const match = from.match(/^(.*?)\s*<([^>]+)>$/);

  if (match) {
    return {
      name: match[1].trim().replace(/^"|"$/g, ""),
      email: match[2].trim().toLowerCase()
    };
  }

  return {
    name: "",
    email: from.trim().toLowerCase()
  };
}

/* ========= 企業名抽出 ========= */

function extractLabelRoute(from) {
  const parsed = parseFromHeader(from);
  const providerGroupName = extractProviderGroupName(parsed.email || "");
  const leafName = extractCompanyKey(from, { providerGroupName });

  if (!leafName && providerGroupName) {
    return {
      labelName: `${PARENT_LABEL}/${providerGroupName}`,
      outputCompanyName: providerGroupName,
      providerGroupName: ""
    };
  }

  if (!leafName) {
    return null;
  }

  if (providerGroupName && isGenericProviderLeafName(leafName, providerGroupName)) {
    return {
      labelName: `${PARENT_LABEL}/${providerGroupName}`,
      outputCompanyName: providerGroupName,
      providerGroupName: ""
    };
  }

  if (providerGroupName && leafName !== providerGroupName) {
    return {
      labelName: `${PARENT_LABEL}/${providerGroupName}/${leafName}`,
      outputCompanyName: leafName,
      providerGroupName
    };
  }

  return {
    labelName: `${PARENT_LABEL}/${leafName}`,
    outputCompanyName: leafName,
    providerGroupName: ""
  };
}

function buildImportantLabelRoute(from) {
  return buildImportantLabelRouteFromRule(from, null);
}

function buildImportantLabelRouteFromRule(from, exclusionMatch) {
  const overrideName = exclusionMatch && exclusionMatch.labelName
    ? sanitizeLabelPath(exclusionMatch.labelName)
    : "";

  if (overrideName) {
    return {
      labelName: `${IMPORTANT_LABEL}/${overrideName}`,
      outputCompanyName: overrideName,
      providerGroupName: ""
    };
  }

  const baseRoute = extractLabelRoute(from);

  if (!baseRoute || !baseRoute.labelName) {
    return {
      labelName: IMPORTANT_LABEL,
      outputCompanyName: IMPORTANT_LABEL,
      providerGroupName: ""
    };
  }

  const prefix = `${PARENT_LABEL}/`;
  const suffix = baseRoute.labelName.startsWith(prefix)
    ? baseRoute.labelName.slice(prefix.length)
    : baseRoute.labelName;

  return {
    labelName: `${IMPORTANT_LABEL}/${suffix}`,
    outputCompanyName: baseRoute.outputCompanyName,
    providerGroupName: baseRoute.providerGroupName
  };
}

function extractCompanyKey(from, options = {}) {
  const parsed = parseFromHeader(from);
  const providerGroupName = options.providerGroupName || "";

  const displayName = normalizeDisplayName(parsed.name, { providerGroupName });

  if (displayName) {
    return sanitizeLabelName(displayName);
  }

  if (!parsed.email) return null;

  const localPartName = extractCompanyFromLocalPart(parsed.email, { providerGroupName });
  if (localPartName) {
    return sanitizeLabelName(localPartName);
  }

  return sanitizeLabelName(extractCompanyFromDomain(parsed.email));
}

function normalizeDisplayName(name, options = {}) {
  if (!name) return "";

  const providerGroupName = options.providerGroupName || "";

  let s = name
    .replace(/[【】\[\]（）()]/g, " ")
    .replace(/公式|メルマガ|メールマガジン|newsletter|news/gi, " ")
    .replace(/楽天市場|Rakuten Ichiba/gi, " ")
    .replace(/Rakuten/gi, providerGroupName === "楽天" ? " " : "Rakuten")
    .replace(/Amazon/gi, providerGroupName === "Amazon" ? " " : "Amazon")
    .replace(/Yahoo!?ショッピング|Yahoo! Shopping/gi, providerGroupName === "Yahoo" ? " " : "Yahoo")
    .replace(/\s+/g, " ")
    .trim();

  if (providerGroupName) {
    const normalizedProvider = providerGroupName.toLowerCase();
    if (s.toLowerCase() === normalizedProvider) {
      return "";
    }
  }

  return s;
}

function extractCompanyFromLocalPart(email, options = {}) {
  const providerGroupName = options.providerGroupName || "";
  const match = email.match(/^([^@]+)/);
  if (!match) return "";

  let local = match[1].toLowerCase();

  if (providerGroupName === "楽天") {
    local = local
      .replace(/^(shop|store|mail|info|rakuten|ichiba)[._-]*/g, "")
      .replace(/[._-]*\d+$/g, "")
      .replace(/[_-]+/g, " ")
      .trim();
  } else {
    local = local.replace(/[_-]+/g, " ").trim();
  }

  return local;
}

function isGenericProviderLeafName(leafName, providerGroupName) {
  if (!leafName || !providerGroupName) return false;

  const normalizedLeaf = String(leafName).trim().toLowerCase();
  const genericNamesByProvider = {
    "楽天": new Set(["楽天", "rakuten", "rakuten ichiba", "ichiba", "order", "news", "mail", "info", "shop", "store"])
  };
  const genericNames = genericNamesByProvider[providerGroupName];

  return !!genericNames && genericNames.has(normalizedLeaf);
}

function extractProviderGroupName(email) {
  if (!email) return "";

  const domainMatch = email.match(/@([a-z0-9.-]+\.[a-z]{2,})$/i);
  if (!domainMatch) return "";

  const domain = domainMatch[1].toLowerCase();

  for (const rule of PROVIDER_GROUP_RULES) {
    if (rule.pattern.test(domain)) {
      return rule.groupName;
    }
  }

  return "";
}

function extractCompanyFromDomain(email) {
  const domainMatch = email.match(/@([a-z0-9.-]+\.[a-z]{2,})$/i);

  if (!domainMatch) return "";

  let domain = domainMatch[1].toLowerCase();

  domain = domain.replace(/^(m|mail|info|mm|www|shop|news)\./, "");

  const parts = domain.split(".");
  const jpSecondLevelSet = new Set(["co", "ne", "or", "ac", "ad", "ed", "go", "gr", "lg"]);

  if (
    parts.length >= 3 &&
    parts[parts.length - 1] === "jp" &&
    jpSecondLevelSet.has(parts[parts.length - 2])
  ) {
    return parts[parts.length - 3];
  }

  if (parts.length >= 2) {
    return parts[parts.length - 2];
  }

  return domain;
}

function sanitizeLabelName(name) {
  return name
    .replace(/[\\\/]+/g, "_")
    .replace(/[<>:*?"|]/g, "_")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 100);
}

function sanitizeLabelPath(path) {
  return String(path || "")
    .split("/")
    .map(part => sanitizeLabelName(part))
    .filter(Boolean)
    .join("/");
}

function removeAllUserLabelsExcept(thread, keepLabelNames, options = {}) {
  const keepSet = new Set((keepLabelNames || []).filter(Boolean));
  const verbose = options.verbose === true;
  const subject = options.subject || "";
  let removedCount = 0;

  const labels = thread.getLabels();
  for (const label of labels) {
    const name = label.getName();
    if (keepSet.has(name)) continue;

    thread.removeLabel(label);
    removedCount++;

    if (verbose) {
      Logger.log(`${name} を外しました: ${subject}`);
    }
  }

  return removedCount;
}

/* ========= タイムスタンプ ========= */

function formatTimestamp(date) {
  const yyyy = date.getFullYear();
  const mm = ("0" + (date.getMonth() + 1)).slice(-2);
  const dd = ("0" + date.getDate()).slice(-2);
  const hh = ("0" + date.getHours()).slice(-2);
  const mi = ("0" + date.getMinutes()).slice(-2);
  const ss = ("0" + date.getSeconds()).slice(-2);

  return `${yyyy}${mm}${dd}${hh}${mi}${ss}`;
}
