import test from "node:test";
import assert from "node:assert/strict";
import {
  MS_PER_DAY,
  auditFiles,
  generateMarkdownBrief,
  benchmarkAudit
} from "../audit-engine.js";

const NOW = Date.UTC(2026, 11, 6, 12, 0, 0);

test("detects case-insensitive duplicate filenames across folders and counts redundant copies", () => {
  const records = [
    { name: "Pricing-Deck.pdf", path: "Sales/Pricing-Deck.pdf", size: 250000, lastModified: NOW - 10 * MS_PER_DAY },
    { name: "pricing-deck.pdf", path: "Marketing/pricing-deck.pdf", size: 260000, lastModified: NOW - 5 * MS_PER_DAY },
    { name: "Pricing-Deck.pdf", path: "Archive/Pricing-Deck.pdf", size: 240000, lastModified: NOW - 20 * MS_PER_DAY },
    { name: "Unique-Brief.md", path: "GTM/Unique-Brief.md", size: 4200, lastModified: NOW - 2 * MS_PER_DAY }
  ];

  const audit = auditFiles(records, { nowMs: NOW });
  assert.equal(audit.duplicateGroupCount, 1);
  assert.equal(audit.duplicateFileCount, 3);
  assert.equal(audit.redundantCopies, 2);
  assert.deepEqual(audit.duplicateGroups[0].paths, [
    "Archive/Pricing-Deck.pdf",
    "Marketing/pricing-deck.pdf",
    "Sales/Pricing-Deck.pdf"
  ]);
  assert.equal(audit.records[3].flags.includes("duplicate"), false);
});

test("classifies stale files cleanly at the exact 365-day boundary", () => {
  const records = [
    { name: "fresh-364.md", path: "docs/fresh-364.md", size: 1200, lastModified: NOW - 364 * MS_PER_DAY },
    { name: "boundary-365.md", path: "docs/boundary-365.md", size: 1200, lastModified: NOW - 365 * MS_PER_DAY },
    { name: "ancient-500.md", path: "docs/ancient-500.md", size: 1200, lastModified: NOW - 500 * MS_PER_DAY }
  ];

  const audit = auditFiles(records, { nowMs: NOW });
  assert.equal(audit.records[0].flags.includes("stale"), false);
  assert.equal(audit.records[1].flags.includes("stale"), true);
  assert.equal(audit.records[2].flags.includes("stale"), true);
  assert.equal(audit.staleFiles.length, 2);
  assert.equal(audit.staleFiles[0].name, "ancient-500.md");
  assert.equal(audit.staleFiles[1].name, "boundary-365.md");
});

test("computes accurate size-bucket totals and flags empty and oversized files", () => {
  const records = [
    { name: "empty.txt", path: "a/empty.txt", size: 0, lastModified: NOW },
    { name: "tiny.md", path: "a/tiny.md", size: 2048, lastModified: NOW },
    { name: "small.png", path: "a/small.png", size: 400 * 1024, lastModified: NOW },
    { name: "medium.pdf", path: "a/medium.pdf", size: 3 * 1024 * 1024, lastModified: NOW },
    { name: "huge.pptx", path: "a/huge.pptx", size: 14 * 1024 * 1024, lastModified: NOW }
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

test("generates deterministic Markdown triage brief with exact counts", () => {
  const records = [
    { name: "Proposal_final.pdf", path: "Sales/Proposal_final.pdf", size: 500000, lastModified: NOW - 400 * MS_PER_DAY },
    { name: "Proposal_final.pdf", path: "Shared/Proposal_final.pdf", size: 500000, lastModified: NOW - 10 * MS_PER_DAY },
    { name: "placeholder.md", path: "Shared/placeholder.md", size: 0, lastModified: NOW - 5 * MS_PER_DAY }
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
});

test("audits 5,000 synthetic file metadata records in under 150 ms", () => {
  const bench = benchmarkAudit(5000);
  assert.equal(bench.count, 5000);
  assert.ok(bench.flaggedCount > 0);
  assert.ok(bench.elapsedMs < 150, `Expected 5,000-file audit < 150 ms, got ${bench.elapsedMs} ms`);
});
