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

function formatTimestamp(date) {
  const yyyy = date.getFullYear();
  const mm = `0${date.getMonth() + 1}`.slice(-2);
  const dd = `0${date.getDate()}`.slice(-2);
  const hh = `0${date.getHours()}`.slice(-2);
  const mi = `0${date.getMinutes()}`.slice(-2);
  const ss = `0${date.getSeconds()}`.slice(-2);

  return `${yyyy}${mm}${dd}${hh}${mi}${ss}`;
}
