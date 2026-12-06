export const MS_PER_DAY = 86_400_000;
export const DEFAULT_STALE_DAYS = 365;
export const DEFAULT_OVERSIZED_BYTES = 10 * 1024 * 1024;

const EXT_KIND_MAP = new Map([
  ["png", "image"],
  ["jpg", "image"],
  ["jpeg", "image"],
  ["webp", "image"],
  ["gif", "image"],
  ["svg", "image"],
  ["bmp", "image"],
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
  ["zip", "archive"],
  ["tar", "archive"],
  ["gz", "archive"],
  ["7z", "archive"]
]);

const VERSION_CHAOS_RE = /(\b(final|v\d+|copy|old|draft|backup|new)\b|\(\d+\))/i;

export function classifyKind(filename) {
  const name = String(filename || "");
  const dot = name.lastIndexOf(".");
  if (dot <= 0 || dot === name.length - 1) return "other";
  const ext = name.slice(dot + 1).toLowerCase();
  return EXT_KIND_MAP.get(ext) || "other";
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
  const units = ["B", "KB", "MB", "GB"];
  let idx = 0;
  let val = n;
  while (val >= 1024 && idx < units.length - 1) {
    val /= 1024;
    idx++;
  }
  return idx === 0 ? `${Math.round(val)} B` : `${val.toFixed(1)} ${units[idx]}`;
}

function extractFolder(relPath) {
  const normalized = String(relPath || "").replace(/\\/g, "/");
  const idx = normalized.lastIndexOf("/");
  return idx === -1 ? "/" : normalized.slice(0, idx) || "/";
}

export function auditFiles(inputRecords, options = {}) {
  const nowMs = options.nowMs ?? Date.now();
  const staleDays = options.staleDays ?? DEFAULT_STALE_DAYS;
  const oversizedBytes = options.oversizedBytes ?? DEFAULT_OVERSIZED_BYTES;

  const nameGroups = new Map();
  for (let i = 0; i < inputRecords.length; i++) {
    const rec = inputRecords[i];
    const key = String(rec.name || "").trim().toLowerCase();
    if (!nameGroups.has(key)) nameGroups.set(key, []);
    nameGroups.get(key).push(i);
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
  const records = new Array(inputRecords.length);

  let totalBytes = 0;
  let flaggedCount = 0;

  for (let i = 0; i < inputRecords.length; i++) {
    const raw = inputRecords[i];
    const name = String(raw.name || "unnamed");
    const path = String(raw.path || name).replace(/\\/g, "/");
    const size = Math.max(0, Number(raw.size) || 0);
    const lastModified = Number.isFinite(Number(raw.lastModified)) ? Number(raw.lastModified) : nowMs;
    const ageDays = Math.floor((nowMs - lastModified) / MS_PER_DAY);
    const kind = classifyKind(name);
    const sizeBucket = bucketSize(size, oversizedBytes);
    const folder = extractFolder(path);

    totalBytes += size;

    if (!byKind[kind]) byKind[kind] = { count: 0, bytes: 0 };
    byKind[kind].count++;
    byKind[kind].bytes += size;

    sizeBuckets[sizeBucket].count++;
    sizeBuckets[sizeBucket].bytes += size;

    const flags = [];
    const groupIndices = nameGroups.get(name.trim().toLowerCase());
    if (groupIndices && groupIndices.length > 1) {
      flags.push("duplicate");
    }
    if (ageDays >= staleDays) {
      flags.push("stale");
    }
    if (size === 0) {
      flags.push("empty");
    }
    if (size >= oversizedBytes) {
      flags.push("oversized");
    }

    const versionChaos = VERSION_CHAOS_RE.test(name);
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
      kind,
      sizeBucket,
      flags,
      isFlagged,
      versionChaos,
      previewText: raw.previewText ?? null,
      previewUrl: raw.previewUrl ?? null,
      fileRef: raw.fileRef ?? null
    };

    records[i] = enriched;
    if (flags.includes("stale")) staleFiles.push(enriched);
    if (flags.includes("empty")) emptyFiles.push(enriched);
    if (flags.includes("oversized")) oversizedFiles.push(enriched);
    if (versionChaos) versionChaosFiles.push(enriched);

    if (!folderMap.has(folder)) {
      folderMap.set(folder, { folder, count: 0, flagged: 0, bytes: 0 });
    }
    const fStats = folderMap.get(folder);
    fStats.count++;
    fStats.bytes += size;
    if (isFlagged) fStats.flagged++;
  }

  const duplicateGroups = [];
  let duplicateFileCount = 0;
  for (const [key, indices] of nameGroups.entries()) {
    if (indices.length > 1) {
      const files = indices.map((idx) => records[idx]);
      duplicateFileCount += files.length;
      duplicateGroups.push({
        key,
        name: files[0].name,
        count: files.length,
        totalBytes: files.reduce((s, f) => s + f.size, 0),
        paths: files.map((f) => f.path).sort()
      });
    }
  }
  duplicateGroups.sort((a, b) => b.count - a.count || a.name.localeCompare(b.name));

  staleFiles.sort((a, b) => b.ageDays - a.ageDays || a.path.localeCompare(b.path));
  emptyFiles.sort((a, b) => a.path.localeCompare(b.path));
  oversizedFiles.sort((a, b) => b.size - a.size || a.path.localeCompare(b.path));

  const folderStats = Array.from(folderMap.values()).sort(
    (a, b) => b.flagged - a.flagged || b.count - a.count || a.folder.localeCompare(b.folder)
  );

  const totalFiles = records.length;
  const redundantCopies = duplicateFileCount - duplicateGroups.length;
  const cleanRatio = totalFiles === 0 ? 1 : (totalFiles - flaggedCount) / totalFiles;
  const healthScore = Math.max(0, Math.min(100, Math.round(cleanRatio * 100)));

  return {
    totalFiles,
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
    staleFiles,
    emptyFiles,
    oversizedFiles,
    versionChaosFiles,
    folderStats,
    records
  };
}

export function generateMarkdownBrief(audit, options = {}) {
  const folderName = options.folderName || "SharePoint Export";
  const generatedAt = options.generatedAt || new Date().toISOString().slice(0, 10);

  const lines = [];
  lines.push(`# SharePoint Triage Brief: ${folderName}`);
  lines.push("");
  lines.push(`- **Audit date:** ${generatedAt}`);
  lines.push(`- **Files scanned:** ${audit.totalFiles}`);
  lines.push(`- **Total footprint:** ${formatBytes(audit.totalBytes)}`);
  lines.push(`- **Cleanliness score:** ${audit.healthScore} / 100`);
  lines.push(`- **Privacy guarantee:** 100% client-side scan (zero bytes uploaded)`);
  lines.push("");
  lines.push("## Issue summary");
  lines.push("");
  lines.push("| Category | Count | Action |");
  lines.push("| --- | ---: | --- |");
  lines.push(
    `| Duplicate filenames | ${audit.duplicateGroupCount} groups (${audit.duplicateFileCount} files, ${audit.redundantCopies} redundant copies) | Consolidate to one canonical folder |`
  );
  lines.push(
    `| Stale files (>= ${audit.staleDays} days old) | ${audit.staleFiles.length} | Archive or retire outdated collateral |`
  );
  lines.push(`| Empty files (0 B) | ${audit.emptyFiles.length} | Delete broken placeholders |`);
  lines.push(
    `| Oversized files (>= ${formatBytes(audit.oversizedBytes)}) | ${audit.oversizedFiles.length} | Move media to dedicated storage |`
  );
  lines.push(
    `| Version-naming sprawl (final/v2/copy) | ${audit.versionChaosFiles.length} | Replace copies with native SharePoint version history |`
  );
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
    lines.push("## Duplicate filename groups");
    lines.push("");
    for (const grp of audit.duplicateGroups.slice(0, 15)) {
      lines.push(`- **${grp.name}** (${grp.count} copies, ${formatBytes(grp.totalBytes)})`);
      for (const p of grp.paths) {
        lines.push(`  - \`${p}\``);
      }
    }
  }

  if (audit.staleFiles.length > 0) {
    lines.push("");
    lines.push(`## Oldest stale files (>= ${audit.staleDays} days)`);
    lines.push("");
    for (const f of audit.staleFiles.slice(0, 15)) {
      lines.push(`- \`${f.path}\` (${f.ageDays} days old, ${formatBytes(f.size)})`);
    }
  }

  if (audit.emptyFiles.length > 0) {
    lines.push("");
    lines.push("## Empty files (0 B)");
    lines.push("");
    for (const f of audit.emptyFiles.slice(0, 15)) {
      lines.push(`- \`${f.path}\``);
    }
  }

  if (audit.oversizedFiles.length > 0) {
    lines.push("");
    lines.push("## Oversized files");
    lines.push("");
    for (const f of audit.oversizedFiles.slice(0, 15)) {
      lines.push(`- \`${f.path}\` (${formatBytes(f.size)})`);
    }
  }

  lines.push("");
  lines.push("## Recommended 3-step cleanup");
  lines.push("");
  lines.push("1. Delete all 0-byte placeholder files and archive documents untouched for more than 365 days into a read-only `99-Archive` library.");
  lines.push("2. Resolve the duplicate filename groups above so Sales, GTM, and Marketing teams pull pricing decks and briefs from one canonical URL.");
  lines.push("3. Relocate oversized media assets out of active proposal folders and turn off manual `_final_v2` file cloning.");
  lines.push("");

  return lines.join("\n");
}

export function benchmarkAudit(count = 5000) {
  const nowMs = Date.UTC(2026, 11, 6);
  const folders = ["Sales/Proposals", "Marketing/Campaigns", "GTM/Playbooks", "Ops/Archive", "Events/2025"];
  const exts = ["pdf", "docx", "pptx", "xlsx", "md", "png", "csv"];
  const records = new Array(count);

  for (let i = 0; i < count; i++) {
    const folder = folders[i % folders.length];
    const ext = exts[i % exts.length];
    const isDup = i % 17 === 0;
    const name = isDup ? `Q4-Pricing-Deck_final.${ext}` : `doc-${i + 1}.${ext}`;
    const ageDays = i % 4 === 0 ? 420 : (i % 300);
    const size = i % 50 === 0 ? 0 : i % 67 === 0 ? 15 * 1024 * 1024 : ((i * 7919) % 850000) + 512;
    records[i] = {
      id: `syn-${i + 1}`,
      name,
      path: `${folder}/${name}`,
      size,
      lastModified: nowMs - ageDays * MS_PER_DAY
    };
  }

  const start = performance.now();
  const audit = auditFiles(records, { nowMs });
  const elapsedMs = Math.round((performance.now() - start) * 100) / 100;
  return {
    count,
    elapsedMs,
    flaggedCount: audit.flaggedCount,
    duplicateGroupCount: audit.duplicateGroupCount,
    staleCount: audit.staleFiles.length
  };
}
