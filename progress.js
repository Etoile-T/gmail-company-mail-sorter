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

  const sheetId = props.getProperty(PROPERTY_KEY);

  if (sheetId) {
    return SpreadsheetApp.openById(sheetId);
  }

  const ss = SpreadsheetApp.create("Gmail企業メール自動振り分けログ");

  props.setProperty(PROPERTY_KEY, ss.getId());

  Logger.log(`新規スプレッドシート作成: ${ss.getUrl()}`);

  return ss;
}
