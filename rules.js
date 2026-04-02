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
