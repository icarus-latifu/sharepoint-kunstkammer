import test from "node:test";
import assert from "node:assert/strict";
import {
  MS_PER_DAY,
  auditFiles,
  classifyKind,
  codeSpan,
  detectMtimeCluster,
  findHashCandidates,
  findPathIssues,
  formatBytes,
  formatLocalDate,
  generateMarkdownBrief,
  isSystemFile,
  isVersionChaosName
} from "../audit-engine.js";

const NOW = Date.UTC(2026, 11, 6, 12, 0, 0);

// Spread mtimes far apart so the download-time cluster heuristic stays quiet.
const ago = (days) => NOW - days * MS_PER_DAY;

function buildSyntheticRecords(count) {
  const folders = ["Sales/Proposals", "Marketing/Campaigns", "GTM/Playbooks", "Ops/Archive", "Events/2025"];
  const exts = ["pdf", "docx", "pptx", "xlsx", "md", "png", "csv"];
  const records = new Array(count);
  for (let i = 0; i < count; i++) {
    const folder = folders[i % folders.length];
    const ext = exts[i % exts.length];
    const isDup = i % 17 === 0;
    const name = isDup ? `Q4-Pricing-Deck_final.${ext}` : `doc-${i + 1}.${ext}`;
    const ageDays = i % 4 === 0 ? 420 : i % 300;
    const size = isDup ? 4096 : i % 50 === 0 ? 0 : i % 67 === 0 ? 15 * 1024 * 1024 : ((i * 7919) % 850000) + 512;
    records[i] = {
      id: `syn-${i + 1}`,
      name,
      path: `${folder}/${name}`,
      size,
      lastModified: ago(ageDays),
      hash: isDup ? "dup" : `h-${i}`
    };
  }
  return records;
}

test("same-name groups are reported separately from identical-content groups", () => {
  const records = [
    { name: "Pricing-Deck.pdf", path: "Sales/Pricing-Deck.pdf", size: 250000, lastModified: ago(10) },
    { name: "pricing-deck.pdf", path: "Marketing/pricing-deck.pdf", size: 260000, lastModified: ago(5) },
    { name: "Pricing-Deck.pdf", path: "Archive/Pricing-Deck.pdf", size: 240000, lastModified: ago(20) },
    { name: "Unique-Brief.md", path: "GTM/Unique-Brief.md", size: 4200, lastModified: ago(2) }
  ];

  const audit = auditFiles(records, { nowMs: NOW });
  assert.equal(audit.sameNameGroupCount, 1);
  assert.equal(audit.sameNameFileCount, 3);
  assert.deepEqual(audit.sameNameGroups[0].paths, [
    "Archive/Pricing-Deck.pdf",
    "Marketing/pricing-deck.pdf",
    "Sales/Pricing-Deck.pdf"
  ]);
  // Name-only matches are not redundant copies and do not hurt the score.
  assert.equal(audit.duplicateGroupCount, 0);
  assert.equal(audit.redundantCopies, 0);
  assert.equal(audit.records[0].sameName, true);
  assert.equal(audit.records[0].flags.includes("duplicate"), false);
  assert.equal(audit.records[3].sameName, false);
  assert.equal(audit.healthScore, 100);
});

test("identical content is detected by size + hash even when names differ", () => {
  const records = [
    { name: "notes.txt", path: "A/notes.txt", size: 300, lastModified: ago(3), hash: "aaa" },
    { name: "notes.txt", path: "B/notes.txt", size: 300, lastModified: ago(4), hash: "bbb" },
    { name: "Budget.xlsx", path: "Fin/Budget.xlsx", size: 9000, lastModified: ago(5), hash: "ccc" },
    { name: "Budget (1).xlsx", path: "Downloads/Budget (1).xlsx", size: 9000, lastModified: ago(6), hash: "ccc" },
    { name: "Other.xlsx", path: "Fin/Other.xlsx", size: 1234, lastModified: ago(7), hash: "ccc" }
  ];

  const audit = auditFiles(records, { nowMs: NOW });
  assert.equal(audit.duplicateGroupCount, 1);
  assert.equal(audit.duplicateFileCount, 2);
  assert.equal(audit.redundantCopies, 1);
  assert.deepEqual(audit.duplicateGroups[0].paths, ["Downloads/Budget (1).xlsx", "Fin/Budget.xlsx"]);
  assert.equal(audit.records[0].flags.includes("duplicate"), false);
  assert.equal(audit.records[0].sameName, true);
  assert.equal(audit.records[2].flags.includes("duplicate"), true);
  assert.equal(audit.records[4].flags.includes("duplicate"), false, "same hash but different size is not a match");

  const md = generateMarkdownBrief(audit, { generatedAt: "2026-12-06" });
  assert.match(md, /1 groups \(2 files, 1 redundant copies\)/);
  assert.match(md, /## Same filename groups \(same name — content may differ\)/);
});

test("findHashCandidates only hashes size collisions and skips files over the cap", () => {
  const records = [
    { name: "a.bin", size: 100 },
    { name: "b.bin", size: 100 },
    { name: "c.bin", size: 200 },
    { name: "big1.mov", size: 500 },
    { name: "big2.mov", size: 500 },
    { name: "zero1.txt", size: 0 },
    { name: "zero2.txt", size: 0 },
    { name: "Thumbs.db", size: 100 }
  ];
  const { toHash, skipped } = findHashCandidates(records, 400);
  assert.deepEqual(toHash, [0, 1]);
  assert.deepEqual(skipped, [3, 4]);
});

test("system and lock files are ignored for duplicates, score and stale", () => {
  assert.equal(isSystemFile("desktop.ini"), true);
  assert.equal(isSystemFile("Thumbs.db"), true);
  assert.equal(isSystemFile(".DS_Store"), true);
  assert.equal(isSystemFile("~$Budget.xlsx"), true);
  assert.equal(isSystemFile(".~lock.Budget.xlsx#"), true);
  assert.equal(isSystemFile("Budget.xlsx"), false);

  const records = [
    { name: "desktop.ini", path: "A/desktop.ini", size: 0, lastModified: ago(900) },
    { name: "desktop.ini", path: "B/desktop.ini", size: 0, lastModified: ago(900) },
    { name: "Thumbs.db", path: "A/Thumbs.db", size: 20000, lastModified: ago(900), hash: "t" },
    { name: "Thumbs.db", path: "B/Thumbs.db", size: 20000, lastModified: ago(900), hash: "t" },
    { name: "~$Budget.xlsx", path: "A/~$Budget.xlsx", size: 165, lastModified: ago(1) },
    { name: "Budget.xlsx", path: "A/Budget.xlsx", size: 9000, lastModified: ago(1) }
  ];
  const audit = auditFiles(records, { nowMs: NOW });
  assert.equal(audit.systemFiles.length, 5);
  assert.equal(audit.scoredFiles, 1);
  assert.equal(audit.healthScore, 100);
  assert.equal(audit.duplicateGroupCount, 0);
  assert.equal(audit.sameNameGroupCount, 0);
  assert.equal(audit.staleFiles.length, 0);
  assert.equal(audit.emptyFiles.length, 0);

  const md = generateMarkdownBrief(audit, { generatedAt: "2026-12-06" });
  assert.match(md, /\| System\/lock files \(ignored\) \| 5 \|/);
});

test("classifies stale files cleanly at the exact 365-day boundary", () => {
  const records = [
    { name: "fresh-364.md", path: "docs/fresh-364.md", size: 1200, lastModified: ago(364) },
    { name: "boundary-365.md", path: "docs/boundary-365.md", size: 1200, lastModified: ago(365) },
    { name: "ancient-500.md", path: "docs/ancient-500.md", size: 1200, lastModified: ago(500) }
  ];

  const audit = auditFiles(records, { nowMs: NOW });
  assert.equal(audit.records[0].flags.includes("stale"), false);
  assert.equal(audit.records[1].flags.includes("stale"), true);
  assert.equal(audit.records[2].flags.includes("stale"), true);
  assert.equal(audit.staleFiles.length, 2);
  assert.equal(audit.staleFiles[0].name, "ancient-500.md");
  assert.equal(audit.staleFiles[1].name, "boundary-365.md");
});

test("unknown and future modified dates are handled explicitly", () => {
  const records = [
    { name: "zero.md", path: "d/zero.md", size: 10, lastModified: 0 },
    { name: "null.md", path: "d/null.md", size: 10, lastModified: null },
    { name: "nan.md", path: "d/nan.md", size: 10, lastModified: Number.NaN },
    { name: "missing.md", path: "d/missing.md", size: 10 },
    { name: "future.md", path: "d/future.md", size: 10, lastModified: NOW + 30 * MS_PER_DAY },
    { name: "normal.md", path: "d/normal.md", size: 10, lastModified: ago(400) }
  ];
  const audit = auditFiles(records, { nowMs: NOW });
  for (let i = 0; i < 4; i++) {
    assert.equal(audit.records[i].dateUnknown, true);
    assert.equal(audit.records[i].ageDays, null);
    assert.equal(audit.records[i].flags.includes("stale"), false);
  }
  assert.equal(audit.unknownDateFiles.length, 4);
  assert.equal(audit.records[4].futureDate, true);
  assert.equal(audit.records[4].lastModified, NOW);
  assert.equal(audit.records[4].ageDays, 0);
  assert.equal(audit.futureDateFiles.length, 1);
  assert.equal(audit.staleFiles.length, 1);
});

test("formatLocalDate renders local calendar dates", () => {
  assert.equal(formatLocalDate(new Date(2026, 0, 2, 23, 30).getTime()), "2026-01-02");
  assert.equal(formatLocalDate(new Date(2026, 11, 31, 0, 5).getTime()), "2026-12-31");
  assert.equal(formatLocalDate(null), "unknown");
});

test("detects export mtimes clustered in a 10-minute window", () => {
  const base = NOW - 2 * MS_PER_DAY;
  const clustered = Array.from({ length: 9 }, (_, i) => base + i * 30_000);
  clustered.push(ago(800));
  const hit = detectMtimeCluster(clustered);
  assert.equal(hit.suspicious, true);
  assert.equal(hit.clusteredCount, 9);
  assert.equal(hit.datedCount, 10);

  const spread = Array.from({ length: 10 }, (_, i) => ago(i * 30));
  assert.equal(detectMtimeCluster(spread).suspicious, false);
  assert.equal(detectMtimeCluster([base, base, base]).suspicious, false, "too few files to judge");

  const records = clustered.map((m, i) => ({ name: `f${i}.md`, path: `x/f${i}.md`, size: 10, lastModified: m }));
  const audit = auditFiles(records, { nowMs: NOW });
  assert.equal(audit.mtimeCluster.suspicious, true);
  assert.match(generateMarkdownBrief(audit, { generatedAt: "2026-12-06" }), /look like download times/);
});

test("version-sprawl detection respects underscores and ignores new/old words", () => {
  for (const name of ["Deck_final.pptx", "Deck_v2.pptx", "deck_FINAL_v3_copy.pptx", "Budget (1).xlsx", "Plan-draft.docx", "Copy of Plan.docx"]) {
    assert.equal(isVersionChaosName(name), true, name);
  }
  for (const name of ["New-York-Office.pdf", "Old-Trafford-venue.pdf", "Finalist-List.pdf", "Copyright.txt", "Plan.docx"]) {
    assert.equal(isVersionChaosName(name), false, name);
  }
});

test("NFC and NFD spellings of the same name are grouped", () => {
  const nfc = "Café-Menu.pdf";
  const nfd = "Café-Menu.pdf";
  assert.notEqual(nfc, nfd);
  const audit = auditFiles(
    [
      { name: nfc, path: `A/${nfc}`, size: 100, lastModified: ago(1) },
      { name: nfd, path: `B/${nfd}`, size: 120, lastModified: ago(2) },
      { name: "", path: "C/", size: 5, lastModified: ago(3) },
      { name: "  ", path: "D/ ", size: 5, lastModified: ago(3) }
    ],
    { nowMs: NOW }
  );
  assert.equal(audit.sameNameGroupCount, 1, "empty names must not form a group");
  assert.equal(audit.sameNameGroups[0].count, 2);
});

test("computes accurate size-bucket totals and flags empty and oversized files", () => {
  const records = [
    { name: "empty.txt", path: "a/empty.txt", size: 0, lastModified: ago(1) },
    { name: "tiny.md", path: "a/tiny.md", size: 2048, lastModified: ago(1) },
    { name: "small.png", path: "a/small.png", size: 400 * 1024, lastModified: ago(1) },
    { name: "medium.pdf", path: "a/medium.pdf", size: 3 * 1024 * 1024, lastModified: ago(1) },
    { name: "huge.pptx", path: "a/huge.pptx", size: 14 * 1024 * 1024, lastModified: ago(1) }
  ];

  const audit = auditFiles(records, { nowMs: NOW });
  assert.equal(audit.sizeBuckets.empty.count, 1);
  assert.equal(audit.sizeBuckets.tiny.count, 1);
  assert.equal(audit.sizeBuckets.small.count, 1);
  assert.equal(audit.sizeBuckets.medium.count, 1);
  assert.equal(audit.sizeBuckets.oversized.count, 1);

  const bucketCountSum = Object.values(audit.sizeBuckets).reduce((s, b) => s + b.count, 0);
  const bucketByteSum = Object.values(audit.sizeBuckets).reduce((s, b) => s + b.bytes, 0);
  assert.equal(bucketCountSum, audit.totalFiles);
  assert.equal(bucketByteSum, audit.totalBytes);
  assert.equal(audit.emptyFiles.length, 1);
  assert.equal(audit.oversizedFiles.length, 1);
});

test("classifyKind covers video, email, notebook, web and heic", () => {
  const cases = {
    "clip.MP4": "video",
    "a.mov": "video",
    "a.avi": "video",
    "a.mkv": "video",
    "a.webm": "video",
    "photo.HEIC": "image",
    "thread.msg": "email",
    "reply.eml": "email",
    "Team.one": "notebook",
    "index.html": "web",
    "old.htm": "web",
    "deck.pptx": "presentation",
    "noext": "other",
    ".hidden": "other",
    "trailing.": "other"
  };
  for (const [name, kind] of Object.entries(cases)) assert.equal(classifyKind(name), kind, name);
});

test("formatBytes rounds across unit boundaries", () => {
  assert.equal(formatBytes(0), "0 B");
  assert.equal(formatBytes(1023), "1023 B");
  assert.equal(formatBytes(1024), "1.0 KB");
  assert.equal(formatBytes(1048575), "1.0 MB");
  assert.equal(formatBytes(1048576), "1.0 MB");
  assert.equal(formatBytes(1536), "1.5 KB");
  assert.equal(formatBytes(1024 ** 3 - 1), "1.0 GB");
});

test("flags SharePoint path issues", () => {
  assert.deepEqual(findPathIssues("Sales/Deck.pptx"), []);
  assert.equal(findPathIssues(`A/${"x".repeat(401)}.pdf`).length, 1);
  assert.match(findPathIssues("A/what?.docx")[0], /illegal/);
  assert.match(findPathIssues('A/say "hi".txt')[0], /illegal/);
  assert.match(findPathIssues("A/a|b.txt")[0], /illegal/);
  assert.match(findPathIssues("A/ leading.txt")[0], /space/);
  assert.match(findPathIssues("Folder /x.txt")[0], /space/);
  assert.match(findPathIssues("Folder./x.txt")[0], /period/);

  const audit = auditFiles([{ name: "a:b.txt", path: "A/a:b.txt", size: 5, lastModified: ago(1) }], { nowMs: NOW });
  assert.equal(audit.pathIssueFiles.length, 1);
  assert.equal(audit.records[0].flags.includes("path-issue"), true);
});

test("generates deterministic Markdown triage brief with exact counts", () => {
  const records = [
    { name: "Proposal_final.pdf", path: "Sales/Proposal_final.pdf", size: 500000, lastModified: ago(400), hash: "p" },
    { name: "Proposal_final.pdf", path: "Shared/Proposal_final.pdf", size: 500000, lastModified: ago(10), hash: "p" },
    { name: "placeholder.md", path: "Shared/placeholder.md", size: 0, lastModified: ago(5) }
  ];

  const audit = auditFiles(records, { nowMs: NOW });
  const mdA = generateMarkdownBrief(audit, { folderName: "Client Shared Drive", generatedAt: "2026-12-06" });
  const mdB = generateMarkdownBrief(audit, { folderName: "Client Shared Drive", generatedAt: "2026-12-06" });

  assert.equal(mdA, mdB);
  assert.match(mdA, /# SharePoint Triage Brief: Client Shared Drive/);
  assert.match(mdA, /\*\*Files scanned:\*\* 3/);
  assert.match(mdA, /1 groups \(2 files, 1 redundant copies\)/);
  assert.match(mdA, /\| Stale files \(>= 365 days old\) \| 1 \|/);
  assert.match(mdA, /\| Empty files \(0 B\) \| 1 \|/);
  assert.match(mdA, /`Sales\/Proposal_final\.pdf`/);
  assert.match(mdA, /Date caveat/);
  assert.doesNotMatch(mdA, /Sales, GTM, and Marketing/);
});

test("brief caps long lists, escapes backticks, sanitises folder names and uses staleDays", () => {
  const records = [];
  for (let i = 0; i < 20; i++) {
    records.push({ name: `old-${i}.md`, path: `Arch/old-${i}.md`, size: 10, lastModified: ago(200 + i * 40) });
  }
  for (let i = 0; i < 12; i++) {
    records.push({ name: "same.txt", path: `F${i}/same.txt`, size: 10 + i, lastModified: ago(1 + i) });
  }
  records.push({ name: "tick`name.md", path: "Q/tick`name.md", size: 0, lastModified: ago(3) });

  const audit = auditFiles(records, { nowMs: NOW, staleDays: 180 });
  const md = generateMarkdownBrief(audit, { folderName: "Evil\n# Injected", generatedAt: "2026-12-06" });

  assert.match(md, /^# SharePoint Triage Brief: Evil # Injected$/m);
  assert.doesNotMatch(md, /^# Injected/m);
  assert.match(md, /more than 180 days/);
  assert.doesNotMatch(md, /more than 365 days/);
  assert.match(md, /^- …and 5 more$/m, "stale list capped at 15");
  assert.match(md, /^ {2}- …and 2 more$/m, "group paths capped at 10");
  assert.match(md, /- ``Q\/tick`name\.md``/);

  assert.equal(codeSpan("plain"), "`plain`");
  assert.equal(codeSpan("a``b"), "```a``b```");
  assert.equal(codeSpan("`edge"), "`` `edge ``");
  assert.equal(codeSpan("line1\nline2"), "`line1 line2`");
});

test("audits 5,000 synthetic file metadata records within a generous time ceiling", () => {
  const records = buildSyntheticRecords(5000);
  const start = performance.now();
  const audit = auditFiles(records, { nowMs: NOW });
  const elapsedMs = performance.now() - start;
  assert.equal(audit.totalFiles, 5000);
  assert.ok(audit.flaggedCount > 0);
  assert.ok(audit.duplicateGroupCount > 0);
  assert.ok(elapsedMs < 2000, `Expected 5,000-file audit < 2000 ms, got ${elapsedMs.toFixed(1)} ms`);
});
