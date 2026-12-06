import {
  MS_PER_DAY,
  auditFiles,
  formatBytes,
  generateMarkdownBrief
} from "./audit-engine.js";

const state = {
  folderName: "Sample-SharePoint-Export",
  rawRecords: [],
  audit: null,
  viewMode: "stable",
  auditSpotlight: false,
  filter: "all",
  query: "",
  selectedId: null,
  activeTab: "audit",
  objectUrls: [],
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
    }
  ];
}

function getFilteredRecords() {
  if (!state.audit) return [];
  const q = state.query.trim().toLowerCase();
  return state.audit.records.filter((rec) => {
    if (state.filter === "flagged" && !rec.isFlagged) return false;
    if (state.filter === "duplicate" && !rec.flags.includes("duplicate")) return false;
    if (state.filter === "stale" && !rec.flags.includes("stale")) return false;
    if (state.filter === "empty" && !rec.flags.includes("empty")) return false;
    if (state.filter === "oversized" && !rec.flags.includes("oversized")) return false;
    if (q) {
      const hay = `${rec.name} ${rec.path} ${rec.kind} ${rec.flags.join(" ")}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
}

function setActiveFilter(filter) {
  state.filter = filter;
  document.querySelectorAll("#flag-filters .filter-btn").forEach((btn) => {
    btn.classList.toggle("is-active", btn.dataset.filter === filter);
  });
  document.querySelectorAll(".audit-kpi").forEach((card) => {
    card.classList.toggle("is-active", card.dataset.filter === filter);
  });
  renderCabinet();
}

function renderKpis() {
  const a = state.audit;
  if (!a) return;
  document.getElementById("kpi-health").textContent = `${a.healthScore} / 100`;
  document.getElementById("kpi-total-sub").textContent = `${a.totalFiles} files (${formatBytes(a.totalBytes)})`;
  document.getElementById("kpi-duplicates").textContent = String(a.duplicateFileCount);
  document.getElementById("kpi-dup-sub").textContent = `${a.duplicateGroupCount} groups (${a.redundantCopies} extra)`;
  document.getElementById("kpi-stale").textContent = String(a.staleFiles.length);
  document.getElementById("kpi-empty").textContent = String(a.emptyFiles.length);
  document.getElementById("kpi-oversized").textContent = String(a.oversizedFiles.length);
  document.getElementById("dataset-meta").innerHTML =
    `Folder: <strong>${escapeHtml(state.folderName)}</strong> &middot; <strong>${a.totalFiles}</strong> files &middot; <strong>${a.flaggedCount}</strong> flagged`;
}

function buildSpecimenCard(rec, index, chaotic) {
  const btn = document.createElement("button");
  btn.type = "button";
  btn.className = `specimen-card${rec.isFlagged ? " is-flagged" : ""}${state.selectedId === rec.id ? " is-selected" : ""}`;
  btn.dataset.fileId = rec.id;

  if (chaotic) {
    const tilt = hashTilt(`${rec.path}-${index}`).toFixed(2);
    btn.style.transform = `rotate(${tilt}deg)`;
  }

  let thumbHtml = "";
  if (rec.kind === "image" && rec.previewUrl) {
    thumbHtml = `<div class="specimen-thumb kind-image"><img src="${escapeHtml(rec.previewUrl)}" alt="${escapeHtml(rec.name)}" loading="lazy" /></div>`;
  } else {
    const ext = rec.name.includes(".") ? rec.name.split(".").pop().toUpperCase().slice(0, 5) : "FILE";
    thumbHtml = `<div class="specimen-thumb kind-${escapeHtml(rec.kind)}">${escapeHtml(ext)}</div>`;
  }

  const flagsHtml = rec.flags.length
    ? `<div class="flag-row">${rec.flags.map((fl) => `<span class="flag-chip ${fl}">${fl}</span>`).join("")}</div>`
    : "";

  btn.innerHTML = `
    ${thumbHtml}
    <div class="specimen-name">${escapeHtml(rec.name)}</div>
    <div class="specimen-meta">${formatBytes(rec.size)} &middot; ${rec.ageDays}d old</div>
    ${flagsHtml}
  `;

  btn.addEventListener("click", () => {
    selectSpecimen(rec);
  });

  return btn;
}

function renderCabinet() {
  const stage = document.getElementById("cabinet-stage");
  const container = document.getElementById("cabinet-content");
  const visible = getFilteredRecords();

  stage.classList.toggle("audit-spotlight", state.auditSpotlight);
  document.getElementById("visible-count").textContent = `Showing ${visible.length} of ${state.audit.totalFiles} files`;
  container.innerHTML = "";

  if (!visible.length) {
    container.innerHTML = `<div class="empty-cabinet">No files match the current audit filter or search term.</div>`;
    return;
  }

  if (state.viewMode === "chaotic") {
    const board = document.createElement("div");
    board.className = "chaotic-board";
    visible.forEach((rec, idx) => {
      board.appendChild(buildSpecimenCard(rec, idx, true));
    });
    container.appendChild(board);
    return;
  }

  // Stable cabinet mode: group into museum shelves by file kind
  const grouped = new Map();
  for (const rec of visible) {
    if (!grouped.has(rec.kind)) grouped.set(rec.kind, []);
    grouped.get(rec.kind).push(rec);
  }

  const sortedKinds = Array.from(grouped.entries()).sort(
    (a, b) => b[1].length - a[1].length || a[0].localeCompare(b[0])
  );

  for (const [kind, items] of sortedKinds) {
    const shelf = document.createElement("section");
    shelf.className = "shelf-group";
    const totalBytes = items.reduce((s, f) => s + f.size, 0);
    shelf.innerHTML = `
      <div class="shelf-header">
        <h3 class="shelf-title">${escapeHtml(kind)} shelf</h3>
        <span class="shelf-count">${items.length} file${items.length === 1 ? "" : "s"} &middot; ${formatBytes(totalBytes)}</span>
      </div>
    `;
    const grid = document.createElement("div");
    grid.className = "specimen-grid";
    items.forEach((rec, idx) => {
      grid.appendChild(buildSpecimenCard(rec, idx, false));
    });
    shelf.appendChild(grid);
    container.appendChild(shelf);
  }
}

async function selectSpecimen(rec) {
  state.selectedId = rec.id;
  state.activeTab = "preview";
  updateTabs();
  renderCabinet();

  if (rec.fileRef && rec.previewText === null && (rec.kind === "document" || rec.name.toLowerCase().endsWith(".csv"))) {
    try {
      const slice = rec.fileRef.slice(0, 6000);
      rec.previewText = await slice.text();
    } catch {
      rec.previewText = "(Could not read local text preview)";
    }
  }
  renderDrawer();
}

function updateTabs() {
  const isAudit = state.activeTab === "audit";
  const tabAudit = document.getElementById("tab-audit");
  const tabPreview = document.getElementById("tab-preview");
  tabAudit.classList.toggle("is-active", isAudit);
  tabAudit.setAttribute("aria-selected", String(isAudit));
  tabPreview.classList.toggle("is-active", !isAudit);
  tabPreview.setAttribute("aria-selected", String(!isAudit));
}

function renderDrawer() {
  const body = document.getElementById("drawer-body");
  const a = state.audit;
  if (!a) return;

  if (state.activeTab === "preview") {
    const rec = a.records.find((r) => r.id === state.selectedId) || null;
    if (!rec) {
      body.innerHTML = `<p style="margin:0;color:var(--ink-muted);font-size:13.5px;">Click any file card inside the cabinet to inspect its local preview, exact SharePoint path, age, and triggered audit flags.</p>`;
      return;
    }

    const flagsHtml = rec.flags.length
      ? `<div class="flag-row">${rec.flags.map((fl) => `<span class="flag-chip ${fl}">${fl}</span>`).join("")}</div>`
      : `<div class="flag-row"><span class="status-pill live">Clean</span></div>`;

    let mediaHtml = "";
    if (rec.kind === "image" && rec.previewUrl) {
      mediaHtml = `<img class="preview-image" src="${escapeHtml(rec.previewUrl)}" alt="${escapeHtml(rec.name)}" />`;
    } else if (rec.previewText !== null && rec.previewText !== "") {
      mediaHtml = `<div class="preview-box">${escapeHtml(rec.previewText.slice(0, 1400))}</div>`;
    } else if (rec.size === 0) {
      mediaHtml = `<div class="preview-box">0-byte empty file. Safe candidate for deletion.</div>`;
    } else {
      mediaHtml = `<div class="preview-box">Binary ${escapeHtml(rec.kind)} specimen (${formatBytes(rec.size)}). Metadata inspected locally without server upload.</div>`;
    }

    body.innerHTML = `
      <div>
        <div class="drawer-section-title">${escapeHtml(rec.kind)} specimen</div>
        <h3 style="margin:0 0 6px;font-family:var(--font-serif);font-size:1.05rem;word-break:break-word;">${escapeHtml(rec.name)}</h3>
        ${flagsHtml}
      </div>
      <div class="audit-item-path">Path: ${escapeHtml(rec.path)}</div>
      <div class="bucket-row"><span>Size</span><strong>${formatBytes(rec.size)} (${escapeHtml(rec.sizeBucket)})</strong></div>
      <div class="bucket-row"><span>Last modified</span><strong>${new Date(rec.lastModified).toISOString().slice(0, 10)} (${rec.ageDays} days ago)</strong></div>
      ${mediaHtml}
    `;
    return;
  }

  // Audit brief tab
  const dupHtml = a.duplicateGroups.length
    ? `<ul class="audit-list">
        ${a.duplicateGroups
          .slice(0, 5)
          .map(
            (g) => `
          <li>
            <strong>${escapeHtml(g.name)}</strong> (${g.count} copies)
            <div class="audit-item-path">${g.paths.map((p) => escapeHtml(p)).join("<br/>")}</div>
          </li>`
          )
          .join("")}
      </ul>`
    : `<p style="margin:0;color:var(--ink-muted);font-size:12.5px;">No duplicate filenames found.</p>`;

  const staleHtml = a.staleFiles.length
    ? `<ul class="audit-list">
        ${a.staleFiles
          .slice(0, 5)
          .map(
            (f) => `
          <li>
            <strong>${escapeHtml(f.name)}</strong> (${f.ageDays}d old)
            <div class="audit-item-path">${escapeHtml(f.path)}</div>
          </li>`
          )
          .join("")}
      </ul>`
    : `<p style="margin:0;color:var(--ink-muted);font-size:12.5px;">No files older than ${a.staleDays} days.</p>`;

  const bucketsHtml = Object.entries(a.sizeBuckets)
    .map(
      ([bucket, stats]) =>
        `<div class="bucket-row"><span>${escapeHtml(bucket)}</span><span>${stats.count} files &middot; ${formatBytes(stats.bytes)}</span></div>`
    )
    .join("");

  body.innerHTML = `
    <div>
      <div class="drawer-section-title">Duplicate filename groups (${a.duplicateGroupCount})</div>
      ${dupHtml}
    </div>
    <div>
      <div class="drawer-section-title">Oldest stale files (${a.staleFiles.length})</div>
      ${staleHtml}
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

function loadRecords(records, folderName) {
  state.folderName = folderName || "SharePoint Export";
  state.rawRecords = records;
  state.selectedId = null;
  state.audit = auditFiles(records);
  state.lastBriefMarkdown = generateMarkdownBrief(state.audit, {
    folderName: state.folderName
  });

  renderKpis();
  renderCabinet();
  renderDrawer();
}

function loadLocalFileList(fileList) {
  const files = Array.from(fileList || []);
  if (!files.length) return;

  revokeObjectUrls();

  const firstPath = files[0].webkitRelativePath || files[0].name;
  const rootName = firstPath.includes("/") ? firstPath.split("/")[0] : "Local-Folder";

  const records = files.map((file, idx) => {
    const path = file.webkitRelativePath || file.name;
    const isImg = /\.(png|jpe?g|webp|gif|svg|bmp)$/i.test(file.name);
    let previewUrl = null;
    if (isImg) {
      previewUrl = URL.createObjectURL(file);
      state.objectUrls.push(previewUrl);
    }
    return {
      id: `local-${idx + 1}`,
      name: file.name,
      path,
      size: file.size,
      lastModified: file.lastModified || Date.now(),
      previewText: null,
      previewUrl,
      fileRef: file
    };
  });

  document.getElementById("cabinet-status").textContent =
    `Scanned ${records.length} local files from "${rootName}" with 0 network requests.`;
  loadRecords(records, rootName);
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

  for (const item of Array.from(items || [])) {
    if (item.webkitGetAsEntry) {
      const entry = item.webkitGetAsEntry();
      if (entry) await walkEntry(entry);
    } else if (item.kind === "file") {
      const f = item.getAsFile();
      if (f) collected.push(f);
    }
  }
  return collected;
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
  document.getElementById("cabinet-status").textContent = `Downloaded ${slug}-triage-brief.md locally.`;
}

function bindEvents() {
  document.getElementById("folder-input").addEventListener("change", (ev) => {
    loadLocalFileList(ev.target.files);
    ev.target.value = "";
  });

  document.getElementById("sample-btn").addEventListener("click", () => {
    revokeObjectUrls();
    document.getElementById("cabinet-status").textContent =
      "Loaded 18-file sample SharePoint export. Drop your own folder anywhere inside the cabinet to audit real files.";
    loadRecords(buildSampleExport(), "Sample-SharePoint-Export");
  });

  document.getElementById("export-brief-btn").addEventListener("click", downloadMarkdownBrief);

  document.querySelectorAll("button[data-mode]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.viewMode = btn.dataset.mode;
      document.querySelectorAll("button[data-mode]").forEach((b) => {
        b.classList.toggle("is-active", b === btn);
      });
      renderCabinet();
    });
  });

  const auditBtn = document.getElementById("audit-toggle-btn");
  auditBtn.addEventListener("click", () => {
    state.auditSpotlight = !state.auditSpotlight;
    auditBtn.classList.toggle("audit-on", state.auditSpotlight);
    auditBtn.setAttribute("aria-pressed", String(state.auditSpotlight));
    auditBtn.textContent = state.auditSpotlight ? "Audit spotlight: On" : "Audit spotlight: Off";
    state.activeTab = "audit";
    updateTabs();
    renderCabinet();
    renderDrawer();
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

  document.getElementById("search-input").addEventListener("input", (ev) => {
    state.query = ev.target.value;
    renderCabinet();
  });

  document.getElementById("tab-audit").addEventListener("click", () => {
    state.activeTab = "audit";
    updateTabs();
    renderDrawer();
  });

  document.getElementById("tab-preview").addEventListener("click", () => {
    state.activeTab = "preview";
    updateTabs();
    renderDrawer();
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
    const files = await readDroppedEntries(ev.dataTransfer?.items);
    if (files.length) {
      loadLocalFileList(files);
    }
  });
}

function init() {
  bindEvents();
  loadRecords(buildSampleExport(), "Sample-SharePoint-Export");

  window.__kunstkammer = {
    getState: () => ({
      folderName: state.folderName,
      viewMode: state.viewMode,
      auditSpotlight: state.auditSpotlight,
      filter: state.filter,
      totalFiles: state.audit?.totalFiles || 0,
      duplicateGroupCount: state.audit?.duplicateGroupCount || 0,
      duplicateFileCount: state.audit?.duplicateFileCount || 0,
      staleCount: state.audit?.staleFiles.length || 0,
      emptyCount: state.audit?.emptyFiles.length || 0,
      oversizedCount: state.audit?.oversizedFiles.length || 0,
      healthScore: state.audit?.healthScore || 0,
      lastBriefMarkdown: state.lastBriefMarkdown
    })
  };
}

init();
