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
