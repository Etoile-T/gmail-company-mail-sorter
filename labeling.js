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
