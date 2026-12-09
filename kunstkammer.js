import {
  DEFAULT_HASH_MAX_BYTES,
  MS_PER_DAY,
  auditFiles,
  extensionOf,
  findHashCandidates,
  formatBytes,
  formatLocalDate,
  generateMarkdownBrief
} from "./audit-engine.js";

const RENDER_BATCH = 300;
const SEARCH_DEBOUNCE_MS = 150;
const DRAWER_LIST_CAP = 5;
const DRAWER_PATHS_PER_GROUP = 10;
const TEXT_PREVIEW_EXTS = new Set(["md", "txt", "csv", "json", "log"]);
const IMAGE_PREVIEW_RE = /\.(png|jpe?g|webp|gif|svg|bmp)$/i;

const FLAG_LABELS = {
  duplicate: "identical",
  stale: "stale",
  empty: "empty",
  oversized: "oversized",
  "path-issue": "path issue"
};

const state = {
  folderName: "Sample-SharePoint-Export",
  rawRecords: [],
  audit: null,
  recordById: new Map(),
  viewMode: "stable",
  auditSpotlight: false,
  filter: "all",
  query: "",
  selectedId: null,
  activeTab: "audit",
  renderLimit: RENDER_BATCH,
  loadToken: 0,
  hashing: null,
  baseStatus: "",
  objectUrls: [],
  pdfUrls: new Map(),
  previewCache: new Map(),
  lastBriefMarkdown: ""
};

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function hashTilt(str) {
  let h = 2166136261;
  for (let i = 0; i < str.length; i++) {
    h ^= str.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return (((h >>> 0) % 900) / 100) - 4.5;
}

function revokeObjectUrls() {
  for (const url of state.objectUrls) {
    URL.revokeObjectURL(url);
  }
  state.objectUrls = [];
  state.pdfUrls.clear();
  state.previewCache.clear();
}

function setStatus(text) {
  document.getElementById("cabinet-status").textContent = text;
}

function buildSampleExport() {
  const now = Date.now();
  const daysAgo = (d) => now - d * MS_PER_DAY;
  return [
    {
      name: "Q4-Pricing-Deck_final.pptx",
      path: "Sales/Proposals/Q4-Pricing-Deck_final.pptx",
      size: 4_820_000,
      lastModified: daysAgo(14),
      previewText: "Enterprise tier pricing updated for Q4 2026 UK B2B events."
    },
    {
      name: "Q4-Pricing-Deck_final.pptx",
      path: "Marketing/Campaigns/Q4-Pricing-Deck_final.pptx",
      size: 4_610_000,
      lastModified: daysAgo(412),
      previewText: "Archived Q4 pricing deck copied into Marketing folder last year."
    },
    {
      name: "Q4-Pricing-Deck_final.pptx",
      path: "Shared/Old-Exports/Q4-Pricing-Deck_final.pptx",
      size: 4_100_000,
      lastModified: daysAgo(520),
      previewText: "Superseded pricing slide deck still linked from onboarding wiki."
    },
    {
      name: "Event-Sponsor-Brief.md",
      path: "Marketing/Events/Event-Sponsor-Brief.md",
      size: 6_420,
      lastModified: daysAgo(9),
      previewText: "# Event Sponsor Brief\n\nTarget: 40 B2B operations directors in London.\nDeliverables: keynote slot, booth signage, post-show benchmark report."
    },
    {
      name: "Event-Sponsor-Brief.md",
      path: "Sales/Field-Kit/Event-Sponsor-Brief.md",
      size: 5_980,
      lastModified: daysAgo(390),
      previewText: "# Event Sponsor Brief (2025 Copy)\n\nOutdated tier pricing and retired booth layout."
    },
    {
      name: "2024-Brand-Guidelines.pdf",
      path: "Marketing/Brand/2024-Brand-Guidelines.pdf",
      size: 3_420_000,
      lastModified: daysAgo(610),
      previewText: "PDF specimen: 42-page legacy brand book superseded in January 2026."
    },
    {
      name: "Booth-Keynote-Stage.png",
      path: "Marketing/Assets/Booth-Keynote-Stage.png",
      size: 1_240_000,
      lastModified: daysAgo(28),
      previewText: "Local image asset from London summit main stage."
    },
    {
      name: "Hero-Banner-v3.webp",
      path: "Marketing/Assets/Hero-Banner-v3.webp",
      size: 482_000,
      lastModified: daysAgo(18),
      previewText: "Web hero graphic for Q4 demand campaign."
    },
    {
      name: "CRM-Pipeline-Snapshot.csv",
      path: "GTM/RevOps/CRM-Pipeline-Snapshot.csv",
      size: 94_200,
      lastModified: daysAgo(5),
      previewText: "deal_id,stage,owner,amount_gbp\nD-401,Proposal,Alex,64000\nD-402,Negotiation,Marcus,92000"
    },
    {
      name: "AI-Prompt-Playbook.md",
      path: "GTM/Enablement/AI-Prompt-Playbook.md",
      size: 12_800,
      lastModified: daysAgo(6),
      previewText: "# AI Prompt Playbook\n\nEvery outbound and creative prompt must pass a 5-case eval fixture before team rollout."
    },
    {
      name: "Legacy-Cold-Call-Script_old.docx",
      path: "Sales/Archive/Legacy-Cold-Call-Script_old.docx",
      size: 184_000,
      lastModified: daysAgo(740),
      previewText: "2024 high-volume dialer script replaced by signal-based prospecting."
    },
    {
      name: "Q1-Board-Pack-Backup.zip",
      path: "Ops/Finance/Q1-Board-Pack-Backup.zip",
      size: 18_450_000,
      lastModified: daysAgo(455),
      previewText: "Oversized archive bundling uncompressed keynote videos and slide exports."
    },
    {
      name: "Raw-Keynote-Recording-Export.pptx",
      path: "Events/2025/Raw-Keynote-Recording-Export.pptx",
      size: 24_900_000,
      lastModified: daysAgo(380),
      previewText: "Oversized presentation with embedded 1080p video clips."
    },
    {
      name: "Draft-Notes.md",
      path: "Sales/Proposals/Draft-Notes.md",
      size: 0,
      lastModified: daysAgo(92),
      previewText: ""
    },
    {
      name: "Untitled-Export.csv",
      path: "GTM/RevOps/Untitled-Export.csv",
      size: 0,
      lastModified: daysAgo(401),
      previewText: ""
    },
    {
      name: "Partner-CoMarketing-Terms.pdf",
      path: "GTM/Partners/Partner-CoMarketing-Terms.pdf",
      size: 820_000,
      lastModified: daysAgo(45),
      previewText: "Signed co-marketing SLA and attribution tagging agreement."
    },
    {
      name: "Quarterly-Forecast-2026.xlsx",
      path: "Ops/Reporting/Quarterly-Forecast-2026.xlsx",
      size: 612_000,
      lastModified: daysAgo(12),
      previewText: "Active revenue forecast workbook synced with HubSpot."
    },
    {
      name: "Client-Onboarding-Checklist.md",
      path: "Delivery/Templates/Client-Onboarding-Checklist.md",
      size: 4_850,
      lastModified: daysAgo(21),
      previewText: "# Client Onboarding Checklist\n\n- Confirm written budget band\n- Lock delivery milestones\n- Assign single SharePoint workspace"
    },
    {
      name: "Budget.xlsx",
      path: "Ops/Finance/Budget.xlsx",
      size: 248_320,
      lastModified: daysAgo(33),
      hash: "sample-budget-sha256",
      previewText: "FY27 operating budget workbook."
    },
    {
      name: "Budget (1).xlsx",
      path: "Sales/Downloads/Budget (1).xlsx",
      size: 248_320,
      lastModified: daysAgo(31),
      hash: "sample-budget-sha256",
      previewText: "Byte-identical browser re-download of the FY27 budget."
    },
    {
      name: "Thumbs.db",
      path: "Marketing/Assets/Thumbs.db",
      size: 36_864,
      lastModified: daysAgo(700),
      previewText: "Windows thumbnail cache. Ignored by the audit."
    },
    {
      name: "~$Quarterly-Forecast-2026.xlsx",
      path: "Ops/Reporting/~$Quarterly-Forecast-2026.xlsx",
      size: 165,
      lastModified: daysAgo(12),
      previewText: "Office lock file left behind by an open workbook. Ignored by the audit."
    }
  ];
}

function matchesFilter(rec, filter) {
  if (filter === "all") return true;
  if (filter === "flagged") return rec.isFlagged;
  if (filter === "same-name") return rec.sameName;
  return rec.flags.includes(filter);
}

function getFilteredRecords() {
  if (!state.audit) return [];
  const q = state.query.trim().normalize("NFC").toLowerCase();
  return state.audit.records.filter((rec) => {
    if (!matchesFilter(rec, state.filter)) return false;
    if (q) {
      const hay = `${rec.name} ${rec.path} ${rec.kind} ${rec.flags.join(" ")}`.normalize("NFC").toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
}

function setPressed(selector, isOn) {
  document.querySelectorAll(selector).forEach((el) => {
    const on = isOn(el);
    el.classList.toggle("is-active", on);
    el.setAttribute("aria-pressed", String(on));
  });
}

function setActiveFilter(filter) {
  state.filter = filter;
  state.renderLimit = RENDER_BATCH;
  setPressed("#flag-filters .filter-btn", (btn) => btn.dataset.filter === filter);
  setPressed(".audit-kpi", (card) => card.dataset.filter === filter);
  renderCabinet();
}

function renderKpis() {
  const a = state.audit;
  if (!a) return;
  document.getElementById("kpi-health").textContent = `${a.healthScore} / 100`;
  document.getElementById("kpi-total-sub").textContent = `${a.totalFiles} files (${formatBytes(a.totalBytes)})`;
  document.getElementById("kpi-duplicates").textContent = String(a.duplicateFileCount);
  document.getElementById("kpi-dup-sub").textContent =
    `${a.duplicateGroupCount} groups (${a.redundantCopies} extra) · ${a.sameNameGroupCount} same-name`;
  document.getElementById("kpi-stale").textContent = String(a.staleFiles.length);
  document.getElementById("kpi-empty").textContent = String(a.emptyFiles.length);
  document.getElementById("kpi-oversized").textContent = String(a.oversizedFiles.length);
  const ignored = a.systemFiles.length ? ` &middot; <strong>${a.systemFiles.length}</strong> system/lock ignored` : "";
  document.getElementById("dataset-meta").innerHTML =
    `Folder: <strong>${escapeHtml(state.folderName)}</strong> &middot; <strong>${a.totalFiles}</strong> files &middot; <strong>${a.flaggedCount}</strong> flagged${ignored}`;
  const headingEl = document.getElementById("folder-heading");
  if (headingEl) headingEl.textContent = state.folderName;

  const total = Math.max(1, a.totalFiles);
  const cleanCount = Math.max(0, a.totalFiles - a.flaggedCount);
  const staleCount = a.staleFiles.length;
  const dupCount = a.duplicateFileCount;
  const otherCount = a.emptyFiles.length + a.oversizedFiles.length;
  const sumParts = Math.max(1, cleanCount + staleCount + dupCount + otherCount);
  const setSeg = (id, count) => {
    const el = document.getElementById(id);
    if (el) el.style.width = `${((count / sumParts) * 100).toFixed(1)}%`;
  };
  setSeg("seg-clean", cleanCount);
  setSeg("seg-stale", staleCount);
  setSeg("seg-dup", dupCount);
  setSeg("seg-other", otherCount);

  const banner = document.getElementById("mtime-banner");
  if (a.mtimeCluster.suspicious) {
    banner.textContent =
      `${a.mtimeCluster.clusteredCount} of ${a.mtimeCluster.datedCount} dated files were modified within the same 10 minutes. ` +
      "These dates look like download times, so stale detection is unreliable for this export.";
    banner.hidden = false;
  } else {
    banner.hidden = true;
    banner.textContent = "";
  }
}

function ageLabel(rec) {
  if (rec.dateUnknown) return "date unknown";
  if (rec.futureDate) return "future date";
  return `${rec.ageDays}d old`;
}

function chipsHtml(rec) {
  const chips = rec.flags.map((fl) => `<span class="flag-chip ${fl}">${escapeHtml(FLAG_LABELS[fl] || fl)}</span>`);
  if (rec.sameName) chips.push(`<span class="flag-chip same-name">same name</span>`);
  if (rec.isSystem) chips.push(`<span class="flag-chip info">system file</span>`);
  if (rec.dateUnknown) chips.push(`<span class="flag-chip info">no date</span>`);
  if (rec.futureDate) chips.push(`<span class="flag-chip info">future date</span>`);
  return chips.length ? `<div class="flag-row">${chips.join("")}</div>` : "";
}

function buildSpecimenCard(rec, index, chaotic) {
  const btn = document.createElement("button");
  btn.type = "button";
  const selected = state.selectedId === rec.id;
  btn.className = `specimen-card${rec.isFlagged ? " is-flagged" : ""}${selected ? " is-selected" : ""}`;
  btn.dataset.fileId = rec.id;
  btn.setAttribute("aria-pressed", String(selected));

  if (chaotic) {
    const tilt = hashTilt(`${rec.path}-${index}`).toFixed(2);
    btn.style.transform = `rotate(${tilt}deg)`;
  }

  let thumbHtml = "";
  if (rec.kind === "image" && rec.previewUrl) {
    thumbHtml = `<div class="specimen-thumb kind-image"><img src="${escapeHtml(rec.previewUrl)}" alt="" loading="lazy" /></div>`;
  } else {
    const ext = extensionOf(rec.name).toUpperCase().slice(0, 5) || "FILE";
    thumbHtml = `<div class="specimen-thumb kind-${escapeHtml(rec.kind)}">${escapeHtml(ext)}</div>`;
  }

  btn.innerHTML = `
    ${thumbHtml}
    <div class="specimen-name">${escapeHtml(rec.name)}</div>
    <div class="specimen-meta">${formatBytes(rec.size)} &middot; ${ageLabel(rec)}</div>
    ${chipsHtml(rec)}
  `;

  return btn;
}

function renderCabinet() {
  const stage = document.getElementById("cabinet-stage");
  const container = document.getElementById("cabinet-content");
  const visible = getFilteredRecords();
  const limit = Math.min(visible.length, state.renderLimit);

  stage.classList.toggle("audit-spotlight", state.auditSpotlight);
  document.getElementById("visible-count").textContent =
    limit < visible.length
      ? `Showing ${limit} of ${visible.length} matching (${state.audit.totalFiles} files)`
      : `Showing ${visible.length} of ${state.audit.totalFiles} files`;
  container.innerHTML = "";

  if (!visible.length) {
    container.innerHTML = `<div class="empty-cabinet">No files match the current audit filter or search term.</div>`;
    return;
  }

  if (state.viewMode === "chaotic") {
    const board = document.createElement("div");
    board.className = "chaotic-board";
    visible.slice(0, limit).forEach((rec, idx) => {
      board.appendChild(buildSpecimenCard(rec, idx, true));
    });
    container.appendChild(board);
  } else {
    // Stable cabinet mode: group into museum shelves by file kind
    const grouped = new Map();
    for (const rec of visible) {
      if (!grouped.has(rec.kind)) grouped.set(rec.kind, []);
      grouped.get(rec.kind).push(rec);
    }

    const sortedKinds = Array.from(grouped.entries()).sort(
      (a, b) => b[1].length - a[1].length || a[0].localeCompare(b[0])
    );

    let budget = limit;
    for (const [kind, items] of sortedKinds) {
      if (budget <= 0) break;
      const shown = items.slice(0, budget);
      budget -= shown.length;
      const shelf = document.createElement("section");
      shelf.className = "shelf-group";
      const totalBytes = items.reduce((s, f) => s + f.size, 0);
      const countText = shown.length < items.length ? `${shown.length} of ${items.length} files` : `${items.length} file${items.length === 1 ? "" : "s"}`;
      shelf.innerHTML = `
        <div class="shelf-header">
          <h3 class="shelf-title">${escapeHtml(kind)} shelf</h3>
          <span class="shelf-count">${countText} &middot; ${formatBytes(totalBytes)}</span>
        </div>
      `;
      const grid = document.createElement("div");
      grid.className = "specimen-grid";
      shown.forEach((rec, idx) => {
        grid.appendChild(buildSpecimenCard(rec, idx, false));
      });
      shelf.appendChild(grid);
      container.appendChild(shelf);
    }
  }

  if (limit < visible.length) {
    const row = document.createElement("div");
    row.className = "show-more-row";
    const more = Math.min(RENDER_BATCH, visible.length - limit);
    row.innerHTML = `<button type="button" class="kk-btn" id="show-more-btn">Show ${more} more (${visible.length - limit} hidden)</button>`;
    container.appendChild(row);
  }
}

function showMore() {
  const firstNew = state.renderLimit;
  state.renderLimit += RENDER_BATCH;
  renderCabinet();
  const cards = document.querySelectorAll("#cabinet-content .specimen-card");
  (cards[firstNew] || document.getElementById("show-more-btn"))?.focus();
}

function markSelectedCard(prevId, nextId) {
  const container = document.getElementById("cabinet-content");
  if (prevId) {
    const prev = container.querySelector(`[data-file-id="${CSS.escape(prevId)}"]`);
    prev?.classList.remove("is-selected");
    prev?.setAttribute("aria-pressed", "false");
  }
  const next = container.querySelector(`[data-file-id="${CSS.escape(nextId)}"]`);
  next?.classList.add("is-selected");
  next?.setAttribute("aria-pressed", "true");
}

async function selectSpecimen(rec) {
  const prevId = state.selectedId;
  state.selectedId = rec.id;
  state.activeTab = "preview";
  updateTabs();
  markSelectedCard(prevId, rec.id);

  const canReadText = TEXT_PREVIEW_EXTS.has(extensionOf(rec.name)) && rec.size > 0;
  if (rec.fileRef && canReadText && !state.previewCache.has(rec.id)) {
    try {
      state.previewCache.set(rec.id, await rec.fileRef.slice(0, 6000).text());
    } catch {
      state.previewCache.set(rec.id, "(Could not read local text preview)");
    }
  }
  renderDrawer();
}

function pdfUrlFor(rec) {
  if (!rec.fileRef) return null;
  if (!state.pdfUrls.has(rec.id)) {
    const url = URL.createObjectURL(new Blob([rec.fileRef], { type: "application/pdf" }));
    state.objectUrls.push(url);
    state.pdfUrls.set(rec.id, url);
  }
  return state.pdfUrls.get(rec.id);
}

function updateTabs() {
  const isAudit = state.activeTab === "audit";
  const tabAudit = document.getElementById("tab-audit");
  const tabPreview = document.getElementById("tab-preview");
  tabAudit.classList.toggle("is-active", isAudit);
  tabAudit.setAttribute("aria-selected", String(isAudit));
  tabAudit.tabIndex = isAudit ? 0 : -1;
  tabPreview.classList.toggle("is-active", !isAudit);
  tabPreview.setAttribute("aria-selected", String(!isAudit));
  tabPreview.tabIndex = isAudit ? -1 : 0;
  document.getElementById("drawer-body").setAttribute("aria-labelledby", isAudit ? "tab-audit" : "tab-preview");
}

function mutedNote(text) {
  return `<p style="margin:0;color:var(--ink-muted);font-size:12.5px;">${text}</p>`;
}

function pathListHtml(paths) {
  const shown = paths.slice(0, DRAWER_PATHS_PER_GROUP).map((p) => escapeHtml(p));
  if (paths.length > shown.length) shown.push(`…and ${paths.length - shown.length} more`);
  return shown.join("<br/>");
}

function groupListHtml(groups, unit) {
  const items = groups
    .slice(0, DRAWER_LIST_CAP)
    .map(
      (g) => `
          <li>
            <strong>${escapeHtml(g.name)}</strong> (${g.count} ${unit})
            <div class="audit-item-path">${pathListHtml(g.paths)}</div>
          </li>`
    )
    .join("");
  const more = groups.length > DRAWER_LIST_CAP ? `<li>…and ${groups.length - DRAWER_LIST_CAP} more groups</li>` : "";
  return `<ul class="audit-list">${items}${more}</ul>`;
}

function renderPreview(body) {
  const rec = state.recordById.get(state.selectedId) || null;
  if (!rec) {
    body.innerHTML = `<p style="margin:0;color:var(--ink-muted);font-size:13.5px;">Click any file card inside the cabinet to inspect its local preview, exact SharePoint path, age, and triggered audit flags.</p>`;
    return;
  }

  const chips = chipsHtml(rec) || `<div class="flag-row"><span class="flag-chip clean">clean</span></div>`;
  const previewText = state.previewCache.get(rec.id) ?? rec.previewText;

  let mediaHtml = "";
  const pdfUrl = rec.kind === "pdf" && rec.size > 0 ? pdfUrlFor(rec) : null;
  if (rec.kind === "image" && rec.previewUrl) {
    mediaHtml = `<img class="preview-image" src="${escapeHtml(rec.previewUrl)}" alt="${escapeHtml(rec.name)}" />`;
  } else if (pdfUrl) {
    mediaHtml = `
      <iframe class="preview-pdf" src="${escapeHtml(pdfUrl)}" title="PDF preview: ${escapeHtml(rec.name)}"></iframe>
      <a class="kk-btn preview-open" href="${escapeHtml(pdfUrl)}" target="_blank" rel="noopener">Open PDF in a new tab</a>`;
  } else if (previewText !== null && previewText !== "") {
    mediaHtml = `<div class="preview-box">${escapeHtml(previewText.slice(0, 1400))}</div>`;
  } else if (rec.size === 0) {
    mediaHtml = `<div class="preview-box">0-byte empty file. Safe candidate for deletion.</div>`;
  } else {
    mediaHtml = `<div class="preview-box">Binary ${escapeHtml(rec.kind)} specimen (${formatBytes(rec.size)}). Metadata inspected locally without server upload.</div>`;
  }

  let modified = "Unknown";
  if (!rec.dateUnknown) {
    modified = `${formatLocalDate(rec.lastModified)} (${rec.ageDays} days ago)${rec.futureDate ? " &middot; future date clamped" : ""}`;
  }
  const pathIssues = rec.pathIssues.length
    ? `<div class="bucket-row"><span>Path issues</span><strong>${escapeHtml(rec.pathIssues.join("; "))}</strong></div>`
    : "";
  const systemNote = rec.isSystem ? `<div class="bucket-row"><span>System/lock file</span><strong>Ignored by audit</strong></div>` : "";
  const hashRow = rec.hash
    ? `<div class="bucket-row"><span>SHA-256</span><strong title="${escapeHtml(rec.hash)}">${escapeHtml(rec.hash.slice(0, 12))}…</strong></div>`
    : "";

  body.innerHTML = `
    <div>
      <div class="drawer-section-title">${escapeHtml(rec.kind)} specimen</div>
      <h3 style="margin:0 0 6px;font-family:var(--font-serif);font-size:1.05rem;word-break:break-word;">${escapeHtml(rec.name)}</h3>
      ${chips}
    </div>
    <div class="audit-item-path">Path: ${escapeHtml(rec.path)}</div>
    <div class="bucket-row"><span>Size</span><strong>${formatBytes(rec.size)} (${escapeHtml(rec.sizeBucket)})</strong></div>
    <div class="bucket-row"><span>Last modified</span><strong>${modified}</strong></div>
    ${hashRow}
    ${pathIssues}
    ${systemNote}
    ${mediaHtml}
  `;
}

function renderDrawer() {
  const body = document.getElementById("drawer-body");
  const a = state.audit;
  if (!a) return;

  if (state.activeTab === "preview") {
    renderPreview(body);
    return;
  }

  // Audit brief tab
  let identicalHtml;
  if (a.duplicateGroups.length) {
    identicalHtml = groupListHtml(a.duplicateGroups, "copies");
  } else if (state.hashing) {
    identicalHtml = mutedNote("Checking same-size files by SHA-256…");
  } else {
    identicalHtml = mutedNote("No byte-identical files found among size matches.");
  }
  const sameNameHtml = a.sameNameGroups.length
    ? groupListHtml(a.sameNameGroups, "files")
    : mutedNote("No repeated filenames found.");

  const staleItems = a.staleFiles
    .slice(0, DRAWER_LIST_CAP)
    .map(
      (f) => `
          <li>
            <strong>${escapeHtml(f.name)}</strong> (${f.ageDays}d old)
            <div class="audit-item-path">${escapeHtml(f.path)}</div>
          </li>`
    )
    .join("");
  const staleMore = a.staleFiles.length > DRAWER_LIST_CAP ? `<li>…and ${a.staleFiles.length - DRAWER_LIST_CAP} more</li>` : "";
  const staleHtml = a.staleFiles.length
    ? `<ul class="audit-list">${staleItems}${staleMore}</ul>`
    : mutedNote(`No files older than ${a.staleDays} days.`);
  const dateNotes = [];
  if (a.unknownDateFiles.length) dateNotes.push(`${a.unknownDateFiles.length} with unknown date (not counted)`);
  if (a.futureDateFiles.length) dateNotes.push(`${a.futureDateFiles.length} with future date (clamped)`);

  const bucketsHtml = Object.entries(a.sizeBuckets)
    .map(
      ([bucket, stats]) =>
        `<div class="bucket-row"><span>${escapeHtml(bucket)}</span><span>${stats.count} files &middot; ${formatBytes(stats.bytes)}</span></div>`
    )
    .join("");

  const skippedNote = a.hashSkippedFiles.length
    ? mutedNote(`${a.hashSkippedFiles.length} same-size files over ${formatBytes(DEFAULT_HASH_MAX_BYTES)} were not hashed.`)
    : "";

  body.innerHTML = `
    <div>
      <div class="drawer-section-title">Identical content (${a.duplicateGroupCount})</div>
      ${identicalHtml}
      ${skippedNote}
    </div>
    <div>
      <div class="drawer-section-title">Same name &mdash; content may differ (${a.sameNameGroupCount})</div>
      ${sameNameHtml}
    </div>
    <div>
      <div class="drawer-section-title">Oldest stale files (${a.staleFiles.length})</div>
      ${staleHtml}
      ${mutedNote(`Based on file modified dates, which can be download times in an export.${dateNotes.length ? ` ${escapeHtml(dateNotes.join("; "))}.` : ""}`)}
    </div>
    <div>
      <div class="drawer-section-title">System/lock files (ignored)</div>
      ${mutedNote(`${a.systemFiles.length} file${a.systemFiles.length === 1 ? "" : "s"} excluded from score, duplicates and stale.`)}
    </div>
    <div>
      <div class="drawer-section-title">Size distribution</div>
      ${bucketsHtml}
    </div>
    <div>
      <div class="drawer-section-title">Markdown brief preview</div>
      <div class="brief-preview" id="brief-preview">${escapeHtml(state.lastBriefMarkdown)}</div>
    </div>
  `;
}

function runAudit() {
  state.audit = auditFiles(state.rawRecords);
  state.recordById = new Map(state.audit.records.map((rec) => [rec.id, rec]));
  if (state.selectedId && !state.recordById.has(state.selectedId)) state.selectedId = null;
  state.lastBriefMarkdown = generateMarkdownBrief(state.audit, {
    folderName: state.folderName
  });

  // Re-audits (e.g. after hashing) rebuild the cabinet; keep keyboard focus on the same card.
  const focusedId = document.activeElement?.closest?.(".specimen-card")?.dataset.fileId;
  renderKpis();
  renderCabinet();
  renderDrawer();
  if (focusedId) {
    document.querySelector(`#cabinet-content [data-file-id="${CSS.escape(focusedId)}"]`)?.focus();
  }
}

function loadRecords(records, folderName) {
  state.loadToken++;
  state.hashing = null;
  state.folderName = folderName || "SharePoint Export";
  state.rawRecords = records;
  state.selectedId = null;
  state.renderLimit = RENDER_BATCH;
  runAudit();
}

function toHex(buffer) {
  return Array.from(new Uint8Array(buffer), (b) => b.toString(16).padStart(2, "0")).join("");
}

// Hash only files that share a byte size with another file; everything stays local.
async function hashSameSizeFiles(token) {
  const records = state.rawRecords;
  const { toHash, skipped } = findHashCandidates(records, DEFAULT_HASH_MAX_BYTES);
  skipped.forEach((idx) => {
    records[idx].hashSkipped = true;
  });
  const skippedNote = skipped.length ? ` ${skipped.length} files over ${formatBytes(DEFAULT_HASH_MAX_BYTES)} not hashed.` : "";

  if (!toHash.length) {
    if (skipped.length) runAudit();
    setStatus(`${state.baseStatus}${skippedNote}`);
    return;
  }
  if (!globalThis.crypto?.subtle) {
    setStatus(`${state.baseStatus} Content hashing is unavailable here (needs a secure context such as http://127.0.0.1).`);
    return;
  }

  state.hashing = { done: 0, total: toHash.length };
  renderDrawer();
  for (const idx of toHash) {
    if (token !== state.loadToken) return;
    const rec = records[idx];
    try {
      const digest = await crypto.subtle.digest("SHA-256", await rec.fileRef.arrayBuffer());
      rec.hash = toHex(digest);
    } catch {
      // Unreadable file: leave it unhashed so it never counts as identical.
    }
    state.hashing.done++;
    if (state.hashing.done % 5 === 0 || state.hashing.done === state.hashing.total) {
      setStatus(`${state.baseStatus} Hashing ${state.hashing.done}/${state.hashing.total} same-size files locally…`);
    }
  }
  if (token !== state.loadToken) return;
  state.hashing = null;
  runAudit();
  setStatus(`${state.baseStatus} Compared ${toHash.length} same-size files by SHA-256.${skippedNote}`);
}

function loadLocalFileList(fileList, rootOverride) {
  const files = Array.from(fileList || []);
  if (!files.length) return;

  revokeObjectUrls();

  const firstPath = files[0].webkitRelativePath || files[0].name;
  const rootName = rootOverride || (firstPath.includes("/") ? firstPath.split("/")[0] : "Local-Folder");

  const records = files.map((file, idx) => {
    const path = file.webkitRelativePath || file.name;
    let previewUrl = null;
    if (IMAGE_PREVIEW_RE.test(file.name)) {
      previewUrl = URL.createObjectURL(file);
      state.objectUrls.push(previewUrl);
    }
    return {
      id: `local-${idx + 1}`,
      name: file.name,
      path,
      size: file.size,
      // 0 / missing means "unknown"; the engine never treats it as stale.
      lastModified: file.lastModified,
      previewText: null,
      previewUrl,
      fileRef: file
    };
  });

  state.baseStatus = `Scanned ${records.length} local files from "${rootName}" with 0 network requests.`;
  setStatus(state.baseStatus);
  loadRecords(records, rootName);
  hashSameSizeFiles(state.loadToken);
}

async function readDroppedEntries(items) {
  const collected = [];

  async function walkEntry(entry, prefix = "") {
    if (entry.isFile) {
      const file = await new Promise((res, rej) => entry.file(res, rej));
      const relPath = prefix ? `${prefix}/${entry.name}` : entry.name;
      Object.defineProperty(file, "webkitRelativePath", {
        value: relPath,
        configurable: true
      });
      collected.push(file);
    } else if (entry.isDirectory) {
      const reader = entry.createReader();
      const children = await new Promise((res, rej) => {
        const all = [];
        function next() {
          reader.readEntries((batch) => {
            if (!batch.length) res(all);
            else {
              all.push(...batch);
              next();
            }
          }, rej);
        }
        next();
      });
      const nextPrefix = prefix ? `${prefix}/${entry.name}` : entry.name;
      for (const child of children) {
        await walkEntry(child, nextPrefix);
      }
    }
  }

  // DataTransferItems are only valid synchronously inside the drop event, so
  // grab every entry before the first await.
  const entries = [];
  const looseFiles = [];
  for (const item of Array.from(items || [])) {
    if (item.kind !== "file") continue;
    const entry = item.webkitGetAsEntry ? item.webkitGetAsEntry() : null;
    if (entry) {
      entries.push(entry);
    } else {
      const f = item.getAsFile();
      if (f) looseFiles.push(f);
    }
  }

  for (const entry of entries) {
    await walkEntry(entry);
  }
  return { files: collected.concat(looseFiles), topLevelCount: entries.length + looseFiles.length };
}

function downloadMarkdownBrief() {
  if (!state.audit) return;
  const md = generateMarkdownBrief(state.audit, { folderName: state.folderName });
  state.lastBriefMarkdown = md;
  const slug = state.folderName.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "") || "sharepoint";
  const blob = new Blob([md], { type: "text/markdown;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = `${slug}-triage-brief.md`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  setStatus(`Downloaded ${slug}-triage-brief.md locally.`);
}

function activateTab(tab, focus) {
  state.activeTab = tab;
  updateTabs();
  renderDrawer();
  if (focus) document.getElementById(`tab-${tab}`).focus();
}

function bindEvents() {
  const folderInput = document.getElementById("folder-input");
  document.getElementById("folder-btn").addEventListener("click", () => folderInput.click());
  folderInput.addEventListener("change", (ev) => {
    loadLocalFileList(ev.target.files);
    ev.target.value = "";
  });

  document.getElementById("sample-btn").addEventListener("click", () => {
    revokeObjectUrls();
    const sample = buildSampleExport();
    setStatus(`Loaded ${sample.length}-file sample SharePoint export. Drop your own folder anywhere inside the cabinet to audit real files.`);
    loadRecords(sample, "Sample-SharePoint-Export");
  });

  document.getElementById("export-brief-btn").addEventListener("click", downloadMarkdownBrief);

  document.querySelectorAll("button[data-mode]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.viewMode = btn.dataset.mode;
      state.renderLimit = RENDER_BATCH;
      setPressed("button[data-mode]", (b) => b === btn);
      renderCabinet();
    });
  });

  const auditBtn = document.getElementById("audit-toggle-btn");
  auditBtn.addEventListener("click", () => {
    state.auditSpotlight = !state.auditSpotlight;
    auditBtn.classList.toggle("audit-on", state.auditSpotlight);
    auditBtn.setAttribute("aria-pressed", String(state.auditSpotlight));
    auditBtn.textContent = state.auditSpotlight ? "Audit spotlight: On" : "Audit spotlight: Off";
    document.getElementById("cabinet-stage").classList.toggle("audit-spotlight", state.auditSpotlight);
    activateTab("audit", false);
  });

  document.getElementById("flag-filters").addEventListener("click", (ev) => {
    const btn = ev.target.closest("button[data-filter]");
    if (!btn) return;
    setActiveFilter(btn.dataset.filter);
  });

  document.querySelectorAll(".audit-kpi").forEach((card) => {
    card.addEventListener("click", () => {
      setActiveFilter(card.dataset.filter);
    });
  });

  let searchTimer = 0;
  document.getElementById("search-input").addEventListener("input", (ev) => {
    const value = ev.target.value;
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {
      state.query = value;
      state.renderLimit = RENDER_BATCH;
      renderCabinet();
    }, SEARCH_DEBOUNCE_MS);
  });

  document.getElementById("cabinet-content").addEventListener("click", (ev) => {
    if (ev.target.closest("#show-more-btn")) {
      showMore();
      return;
    }
    const card = ev.target.closest(".specimen-card");
    const rec = card && state.recordById.get(card.dataset.fileId);
    if (rec) selectSpecimen(rec);
  });

  document.getElementById("tab-audit").addEventListener("click", () => activateTab("audit", false));
  document.getElementById("tab-preview").addEventListener("click", () => activateTab("preview", false));
  document.querySelector(".drawer-tabs").addEventListener("keydown", (ev) => {
    const keys = { ArrowLeft: true, ArrowRight: true, Home: true, End: true };
    if (!keys[ev.key]) return;
    ev.preventDefault();
    let next;
    if (ev.key === "Home") next = "audit";
    else if (ev.key === "End") next = "preview";
    else next = state.activeTab === "audit" ? "preview" : "audit";
    activateTab(next, true);
  });

  const stage = document.getElementById("cabinet-stage");
  stage.addEventListener("dragover", (ev) => {
    ev.preventDefault();
    stage.classList.add("is-drop-active");
  });
  stage.addEventListener("dragleave", () => {
    stage.classList.remove("is-drop-active");
  });
  stage.addEventListener("drop", async (ev) => {
    ev.preventDefault();
    stage.classList.remove("is-drop-active");
    const { files, topLevelCount } = await readDroppedEntries(ev.dataTransfer?.items);
    if (files.length) {
      loadLocalFileList(files, topLevelCount > 1 ? "Dropped-Items" : undefined);
    }
  });
}

function init() {
  bindEvents();
  loadRecords(buildSampleExport(), "Sample-SharePoint-Export");
}

init();
