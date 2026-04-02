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
