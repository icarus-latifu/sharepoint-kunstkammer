export const MS_PER_DAY = 86_400_000;
export const DEFAULT_STALE_DAYS = 365;
export const DEFAULT_OVERSIZED_BYTES = 10 * 1024 * 1024;
export const DEFAULT_HASH_MAX_BYTES = 200 * 1024 * 1024;
export const MAX_PATH_LENGTH = 400;
export const MTIME_CLUSTER_WINDOW_MS = 10 * 60 * 1000;
export const MTIME_CLUSTER_RATIO = 0.8;
export const MTIME_CLUSTER_MIN_FILES = 5;

const BRIEF_LIST_CAP = 15;
const BRIEF_GROUP_CAP = 50;
const BRIEF_PATHS_PER_GROUP = 10;

const EXT_KIND_MAP = new Map([
  ["png", "image"],
  ["jpg", "image"],
  ["jpeg", "image"],
  ["webp", "image"],
  ["gif", "image"],
  ["svg", "image"],
  ["bmp", "image"],
  ["heic", "image"],
  ["md", "document"],
  ["markdown", "document"],
  ["txt", "document"],
  ["doc", "document"],
  ["docx", "document"],
  ["rtf", "document"],
  ["pdf", "pdf"],
  ["xls", "spreadsheet"],
  ["xlsx", "spreadsheet"],
  ["csv", "spreadsheet"],
  ["ppt", "presentation"],
  ["pptx", "presentation"],
  ["key", "presentation"],
  ["mp4", "video"],
  ["mov", "video"],
  ["avi", "video"],
  ["mkv", "video"],
  ["webm", "video"],
  ["msg", "email"],
  ["eml", "email"],
  ["one", "notebook"],
  ["html", "web"],
  ["htm", "web"],
  ["zip", "archive"],
  ["tar", "archive"],
  ["gz", "archive"],
  ["7z", "archive"]
]);

// Explicit alphanumeric boundaries: `\b` treats "_" as a word character, which
// missed "Deck_final.pptx". Bare "new"/"old" are excluded ("New-York-Office.pdf").
const VERSION_CHAOS_RE = /(?<![a-z0-9])(final|v\d+|copy|draft|backup)(?![a-z0-9])|\(\d+\)/i;

const SYSTEM_FILE_NAMES = new Set(["desktop.ini", "thumbs.db", ".ds_store"]);

// Characters SharePoint / OneDrive reject in file and folder names.
const ILLEGAL_NAME_CHARS_RE = /["*:<>?|\\]/;

export function normalizeName(name) {
  return String(name ?? "").normalize("NFC").trim().toLowerCase();
}

export function extensionOf(filename) {
  const name = String(filename || "");
  const dot = name.lastIndexOf(".");
  if (dot <= 0 || dot === name.length - 1) return "";
  return name.slice(dot + 1).toLowerCase();
}

export function classifyKind(filename) {
  return EXT_KIND_MAP.get(extensionOf(filename)) || "other";
}

export function isVersionChaosName(filename) {
  return VERSION_CHAOS_RE.test(String(filename || "").normalize("NFC"));
}

export function isSystemFile(filename) {
  const name = normalizeName(filename);
  return SYSTEM_FILE_NAMES.has(name) || name.startsWith("~$") || name.startsWith(".~lock.");
}

export function findPathIssues(path) {
  const issues = [];
  const normalized = String(path || "").replace(/\\/g, "/");
  if (normalized.length > MAX_PATH_LENGTH) issues.push(`path longer than ${MAX_PATH_LENGTH} characters`);
  const segments = normalized.split("/").filter((seg) => seg !== "");
  if (segments.some((seg) => ILLEGAL_NAME_CHARS_RE.test(seg))) issues.push('illegal character (" * : < > ? \\ |)');
  if (segments.some((seg) => /^\s|\s$/.test(seg))) issues.push("leading or trailing space");
  if (segments.some((seg) => seg.endsWith("."))) issues.push("trailing period");
  return issues;
}

export function bucketSize(bytes, oversizedBytes = DEFAULT_OVERSIZED_BYTES) {
  const size = Math.max(0, Number(bytes) || 0);
  if (size === 0) return "empty";
  if (size < 10 * 1024) return "tiny";
  if (size < 1024 * 1024) return "small";
  if (size < oversizedBytes) return "medium";
  return "oversized";
}

export function formatBytes(bytes) {
  const n = Math.max(0, Number(bytes) || 0);
  if (n === 0) return "0 B";
  const units = ["B", "KB", "MB", "GB", "TB"];
  let idx = 0;
  let val = n;
  // Compare the rounded value so 1048575 B renders as "1.0 MB", not "1024.0 KB".
  while (idx < units.length - 1 && (idx === 0 ? val : Math.round(val * 10) / 10) >= 1024) {
    val /= 1024;
    idx++;
  }
  return idx === 0 ? `${Math.round(val)} B` : `${val.toFixed(1)} ${units[idx]}`;
}

export function formatLocalDate(ms) {
  if (ms === null || ms === undefined || !Number.isFinite(Number(ms))) return "unknown";
  const d = new Date(Number(ms));
  const pad = (v) => String(v).padStart(2, "0");
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
}

function extractFolder(relPath) {
  const normalized = String(relPath || "").replace(/\\/g, "/");
  const idx = normalized.lastIndexOf("/");
  return idx === -1 ? "/" : normalized.slice(0, idx) || "/";
}

function parseMtime(value) {
  if (value === null || value === undefined || value === "") return null;
  const n = Number(value);
  return Number.isFinite(n) && n > 0 ? n : null;
}

// Indices of records whose content should be hashed: only files that share an
// exact byte size with at least one other eligible file can be identical.
export function findHashCandidates(inputRecords, maxBytes = DEFAULT_HASH_MAX_BYTES) {
  const bySize = new Map();
  inputRecords.forEach((rec, idx) => {
    const size = Math.max(0, Number(rec.size) || 0);
    if (size === 0 || isSystemFile(rec.name) || !normalizeName(rec.name)) return;
    if (!bySize.has(size)) bySize.set(size, []);
    bySize.get(size).push(idx);
  });
  const toHash = [];
  const skipped = [];
  for (const [size, indices] of bySize) {
    if (indices.length < 2) continue;
    (size > maxBytes ? skipped : toHash).push(...indices);
  }
  toHash.sort((a, b) => a - b);
  skipped.sort((a, b) => a - b);
  return { toHash, skipped };
}

// Exports often stamp every file with the download time. If most dated files
// fall inside one short window, stale detection cannot be trusted.
export function detectMtimeCluster(mtimes, options = {}) {
  const windowMs = options.windowMs ?? MTIME_CLUSTER_WINDOW_MS;
  const ratio = options.ratio ?? MTIME_CLUSTER_RATIO;
  const minFiles = options.minFiles ?? MTIME_CLUSTER_MIN_FILES;
  const sorted = mtimes.filter((m) => Number.isFinite(m)).sort((a, b) => a - b);
  let best = 0;
  let lo = 0;
  for (let hi = 0; hi < sorted.length; hi++) {
    while (sorted[hi] - sorted[lo] > windowMs) lo++;
    best = Math.max(best, hi - lo + 1);
  }
  const datedCount = sorted.length;
  const suspicious = datedCount >= minFiles && best / datedCount >= ratio;
  return { suspicious, clusteredCount: best, datedCount };
}

function buildGroups(indexGroups, records) {
  const groups = [];
  let fileCount = 0;
  for (const [key, indices] of indexGroups) {
    if (indices.length < 2) continue;
    const files = indices.map((idx) => records[idx]);
    fileCount += files.length;
    groups.push({
      key,
      name: files[0].name,
      count: files.length,
      totalBytes: files.reduce((s, f) => s + f.size, 0),
      paths: files.map((f) => f.path).sort()
    });
  }
  groups.sort((a, b) => b.count - a.count || a.name.localeCompare(b.name) || a.key.localeCompare(b.key));
  return { groups, fileCount };
}

export function auditFiles(inputRecords, options = {}) {
  const nowMs = options.nowMs ?? Date.now();
  const staleDays = options.staleDays ?? DEFAULT_STALE_DAYS;
  const oversizedBytes = options.oversizedBytes ?? DEFAULT_OVERSIZED_BYTES;

  const nameGroups = new Map();
  const contentGroups = new Map();
  for (let i = 0; i < inputRecords.length; i++) {
    const rec = inputRecords[i];
    if (isSystemFile(rec.name)) continue;
    const key = normalizeName(rec.name);
    if (key) {
      if (!nameGroups.has(key)) nameGroups.set(key, []);
      nameGroups.get(key).push(i);
    }
    const size = Math.max(0, Number(rec.size) || 0);
    if (size > 0 && typeof rec.hash === "string" && rec.hash) {
      const contentKey = `${size}:${rec.hash}`;
      if (!contentGroups.has(contentKey)) contentGroups.set(contentKey, []);
      contentGroups.get(contentKey).push(i);
    }
  }

  const duplicateIdx = new Set();
  for (const indices of contentGroups.values()) {
    if (indices.length > 1) indices.forEach((idx) => duplicateIdx.add(idx));
  }
  const sameNameIdx = new Set();
  for (const indices of nameGroups.values()) {
    if (indices.length > 1) indices.forEach((idx) => sameNameIdx.add(idx));
  }

  const byKind = {};
  const sizeBuckets = {
    empty: { count: 0, bytes: 0 },
    tiny: { count: 0, bytes: 0 },
    small: { count: 0, bytes: 0 },
    medium: { count: 0, bytes: 0 },
    oversized: { count: 0, bytes: 0 }
  };

  const folderMap = new Map();
  const staleFiles = [];
  const emptyFiles = [];
  const oversizedFiles = [];
  const versionChaosFiles = [];
  const systemFiles = [];
  const unknownDateFiles = [];
  const futureDateFiles = [];
  const pathIssueFiles = [];
  const hashSkippedFiles = [];
  const datedMtimes = [];
  const records = new Array(inputRecords.length);

  let totalBytes = 0;
  let flaggedCount = 0;

  for (let i = 0; i < inputRecords.length; i++) {
    const raw = inputRecords[i];
    const name = String(raw.name || "unnamed");
    const path = String(raw.path || name).replace(/\\/g, "/");
    const size = Math.max(0, Number(raw.size) || 0);
    const isSystem = isSystemFile(name);
    const kind = classifyKind(name);
    const sizeBucket = bucketSize(size, oversizedBytes);
    const folder = extractFolder(path);

    let lastModified = parseMtime(raw.lastModified);
    const dateUnknown = lastModified === null;
    const futureDate = !dateUnknown && lastModified > nowMs;
    if (futureDate) lastModified = nowMs;
    const ageDays = dateUnknown ? null : Math.floor((nowMs - lastModified) / MS_PER_DAY);

    totalBytes += size;

    if (!byKind[kind]) byKind[kind] = { count: 0, bytes: 0 };
    byKind[kind].count++;
    byKind[kind].bytes += size;

    sizeBuckets[sizeBucket].count++;
    sizeBuckets[sizeBucket].bytes += size;

    const flags = [];
    const pathIssues = isSystem ? [] : findPathIssues(path);
    if (!isSystem) {
      if (duplicateIdx.has(i)) flags.push("duplicate");
      if (ageDays !== null && ageDays >= staleDays) flags.push("stale");
      if (size === 0) flags.push("empty");
      if (size >= oversizedBytes) flags.push("oversized");
      if (pathIssues.length) flags.push("path-issue");
    }

    const versionChaos = !isSystem && isVersionChaosName(name);
    const isFlagged = flags.length > 0;
    if (isFlagged) flaggedCount++;

    const enriched = {
      id: raw.id || `file-${i + 1}`,
      name,
      path,
      folder,
      size,
      lastModified,
      ageDays,
      dateUnknown,
      futureDate,
      kind,
      sizeBucket,
      flags,
      isFlagged,
      isSystem,
      sameName: sameNameIdx.has(i),
      versionChaos,
      pathIssues,
      hash: typeof raw.hash === "string" ? raw.hash : null,
      hashSkipped: Boolean(raw.hashSkipped),
      previewText: raw.previewText ?? null,
      previewUrl: raw.previewUrl ?? null,
      fileRef: raw.fileRef ?? null
    };

    records[i] = enriched;
    if (isSystem) systemFiles.push(enriched);
    if (flags.includes("stale")) staleFiles.push(enriched);
    if (flags.includes("empty")) emptyFiles.push(enriched);
    if (flags.includes("oversized")) oversizedFiles.push(enriched);
    if (flags.includes("path-issue")) pathIssueFiles.push(enriched);
    if (versionChaos) versionChaosFiles.push(enriched);
    if (!isSystem && dateUnknown) unknownDateFiles.push(enriched);
    if (!isSystem && futureDate) futureDateFiles.push(enriched);
    if (enriched.hashSkipped) hashSkippedFiles.push(enriched);
    if (!isSystem && !dateUnknown && !futureDate) datedMtimes.push(lastModified);

    if (!folderMap.has(folder)) {
      folderMap.set(folder, { folder, count: 0, flagged: 0, bytes: 0 });
    }
    const fStats = folderMap.get(folder);
    fStats.count++;
    fStats.bytes += size;
    if (isFlagged) fStats.flagged++;
  }

  const { groups: duplicateGroups, fileCount: duplicateFileCount } = buildGroups(contentGroups, records);
  const { groups: sameNameGroups, fileCount: sameNameFileCount } = buildGroups(nameGroups, records);

  staleFiles.sort((a, b) => b.ageDays - a.ageDays || a.path.localeCompare(b.path));
  emptyFiles.sort((a, b) => a.path.localeCompare(b.path));
  oversizedFiles.sort((a, b) => b.size - a.size || a.path.localeCompare(b.path));
  pathIssueFiles.sort((a, b) => a.path.localeCompare(b.path));
  systemFiles.sort((a, b) => a.path.localeCompare(b.path));

  const folderStats = Array.from(folderMap.values()).sort(
    (a, b) => b.flagged - a.flagged || b.count - a.count || a.folder.localeCompare(b.folder)
  );

  const totalFiles = records.length;
  const scoredFiles = totalFiles - systemFiles.length;
  const redundantCopies = duplicateFileCount - duplicateGroups.length;
  const cleanRatio = scoredFiles === 0 ? 1 : (scoredFiles - flaggedCount) / scoredFiles;
  const healthScore = Math.max(0, Math.min(100, Math.round(cleanRatio * 100)));

  return {
    totalFiles,
    scoredFiles,
    totalBytes,
    flaggedCount,
    healthScore,
    staleDays,
    oversizedBytes,
    byKind,
    sizeBuckets,
    duplicateGroups,
    duplicateGroupCount: duplicateGroups.length,
    duplicateFileCount,
    redundantCopies,
    sameNameGroups,
    sameNameGroupCount: sameNameGroups.length,
    sameNameFileCount,
    staleFiles,
    emptyFiles,
    oversizedFiles,
    versionChaosFiles,
    pathIssueFiles,
    systemFiles,
    unknownDateFiles,
    futureDateFiles,
    hashSkippedFiles,
    mtimeCluster: detectMtimeCluster(datedMtimes),
    folderStats,
    records
  };
}

function singleLine(str) {
  return String(str ?? "").replace(/[\r\n\u2028\u2029]+/g, " ").trim();
}

// CommonMark code span that survives backticks inside the content.
export function codeSpan(str) {
  const text = singleLine(str);
  const runs = text.match(/`+/g) || [];
  const fence = "`".repeat(runs.reduce((m, r) => Math.max(m, r.length), 0) + 1);
  const pad = text.startsWith("`") || text.endsWith("`") ? " " : "";
  return `${fence}${pad}${text}${pad}${fence}`;
}

function pushCapped(lines, items, cap, render, indent = "") {
  for (const item of items.slice(0, cap)) lines.push(render(item));
  if (items.length > cap) lines.push(`${indent}- …and ${items.length - cap} more`);
}

function pushGroups(lines, groups, unit) {
  pushCapped(
    lines,
    groups,
    BRIEF_GROUP_CAP,
    (grp) => {
      const sub = [`- ${codeSpan(grp.name)} (${grp.count} ${unit}, ${formatBytes(grp.totalBytes)})`];
      pushCapped(sub, grp.paths, BRIEF_PATHS_PER_GROUP, (p) => `  - ${codeSpan(p)}`, "  ");
      return sub.join("\n");
    }
  );
}

export function generateMarkdownBrief(audit, options = {}) {
  const folderName = singleLine(options.folderName) || "SharePoint Export";
  const generatedAt = options.generatedAt || formatLocalDate(Date.now());

  const lines = [];
  lines.push(`# SharePoint Triage Brief: ${folderName}`);
  lines.push("");
  lines.push(`- **Audit date:** ${generatedAt}`);
  lines.push(`- **Files scanned:** ${audit.totalFiles}`);
  lines.push(`- **Total footprint:** ${formatBytes(audit.totalBytes)}`);
  lines.push(`- **Cleanliness score:** ${audit.healthScore} / 100`);
  lines.push(`- **Privacy guarantee:** 100% client-side scan (zero bytes uploaded)`);
  lines.push("");
  lines.push(
    "> **Date caveat:** ages come from each file's last-modified time. In a downloaded or copied export this can be the download time rather than the last real edit, so treat stale counts as indicative."
  );
  if (audit.mtimeCluster?.suspicious) {
    lines.push(">");
    lines.push(
      `> **Warning:** ${audit.mtimeCluster.clusteredCount} of ${audit.mtimeCluster.datedCount} dated files were modified within the same 10 minutes. These dates look like download times; stale detection is unreliable for this export.`
    );
  }
  lines.push("");
  lines.push("## Issue summary");
  lines.push("");
  lines.push("| Category | Count | Action |");
  lines.push("| --- | ---: | --- |");
  lines.push(
    `| Identical content (SHA-256) | ${audit.duplicateGroupCount} groups (${audit.duplicateFileCount} files, ${audit.redundantCopies} redundant copies) | Keep one canonical copy |`
  );
  lines.push(
    `| Same filename (content may differ) | ${audit.sameNameGroupCount} groups (${audit.sameNameFileCount} files) | Review; rename or merge where they are the same document |`
  );
  lines.push(
    `| Stale files (>= ${audit.staleDays} days old) | ${audit.staleFiles.length} | Archive or retire outdated collateral |`
  );
  lines.push(`| Empty files (0 B) | ${audit.emptyFiles.length} | Delete broken placeholders |`);
  lines.push(
    `| Oversized files (>= ${formatBytes(audit.oversizedBytes)}) | ${audit.oversizedFiles.length} | Move media to dedicated storage |`
  );
  lines.push(
    `| Path issues (length or illegal characters) | ${audit.pathIssueFiles.length} | Rename before SharePoint migration |`
  );
  lines.push(
    `| Version-naming sprawl (final/v2/copy) | ${audit.versionChaosFiles.length} | Replace copies with native SharePoint version history |`
  );
  lines.push(`| Unknown modified date | ${audit.unknownDateFiles.length} | Excluded from stale detection |`);
  lines.push(`| Future modified date (clamped) | ${audit.futureDateFiles.length} | Check source clock or export tool |`);
  lines.push(`| System/lock files (ignored) | ${audit.systemFiles.length} | Excluded from score, duplicates and stale |`);
  if (audit.hashSkippedFiles.length > 0) {
    lines.push(
      `| Not hashed (over ${formatBytes(DEFAULT_HASH_MAX_BYTES)}) | ${audit.hashSkippedFiles.length} | Compare manually; identical-content check skipped |`
    );
  }
  lines.push("");
  lines.push("## Size distribution");
  lines.push("");
  lines.push("| Bucket | Files | Total size |");
  lines.push("| --- | ---: | ---: |");
  for (const [bucket, stats] of Object.entries(audit.sizeBuckets)) {
    lines.push(`| ${bucket} | ${stats.count} | ${formatBytes(stats.bytes)} |`);
  }
  lines.push("");
  lines.push("## File types");
  lines.push("");
  lines.push("| Kind | Files | Total size |");
  lines.push("| --- | ---: | ---: |");
  for (const [kind, stats] of Object.entries(audit.byKind).sort((a, b) => b[1].count - a[1].count || a[0].localeCompare(b[0]))) {
    lines.push(`| ${kind} | ${stats.count} | ${formatBytes(stats.bytes)} |`);
  }

  if (audit.duplicateGroups.length > 0) {
    lines.push("");
    lines.push("## Identical content groups (redundant copies)");
    lines.push("");
    pushGroups(lines, audit.duplicateGroups, "copies");
  }

  if (audit.sameNameGroups.length > 0) {
    lines.push("");
    lines.push("## Same filename groups (same name — content may differ)");
    lines.push("");
    pushGroups(lines, audit.sameNameGroups, "files");
  }

  if (audit.staleFiles.length > 0) {
    lines.push("");
    lines.push(`## Oldest stale files (>= ${audit.staleDays} days)`);
    lines.push("");
    pushCapped(lines, audit.staleFiles, BRIEF_LIST_CAP, (f) => `- ${codeSpan(f.path)} (${f.ageDays} days old, ${formatBytes(f.size)})`);
  }

  if (audit.emptyFiles.length > 0) {
    lines.push("");
    lines.push("## Empty files (0 B)");
    lines.push("");
    pushCapped(lines, audit.emptyFiles, BRIEF_LIST_CAP, (f) => `- ${codeSpan(f.path)}`);
  }

  if (audit.oversizedFiles.length > 0) {
    lines.push("");
    lines.push("## Oversized files");
    lines.push("");
    pushCapped(lines, audit.oversizedFiles, BRIEF_LIST_CAP, (f) => `- ${codeSpan(f.path)} (${formatBytes(f.size)})`);
  }

  if (audit.pathIssueFiles.length > 0) {
    lines.push("");
    lines.push("## Path issues");
    lines.push("");
    pushCapped(lines, audit.pathIssueFiles, BRIEF_LIST_CAP, (f) => `- ${codeSpan(f.path)} (${f.pathIssues.join("; ")})`);
  }

  if (audit.systemFiles.length > 0) {
    lines.push("");
    lines.push("## System/lock files (ignored)");
    lines.push("");
    pushCapped(lines, audit.systemFiles, BRIEF_LIST_CAP, (f) => `- ${codeSpan(f.path)}`);
  }

  lines.push("");
  lines.push("## Recommended 3-step cleanup");
  lines.push("");
  lines.push(
    `1. Delete 0-byte placeholder files and move documents untouched for more than ${audit.staleDays} days into a read-only \`99-Archive\` library (after confirming the dates are real edit dates).`
  );
  lines.push(
    "2. Keep one canonical copy of each identical-content group, then review same-name groups so every team pulls each deck or brief from one canonical URL."
  );
  lines.push("3. Relocate oversized media assets out of active folders and stop manual `_final_v2` file cloning.");
  lines.push("");

  return lines.join("\n");
}
