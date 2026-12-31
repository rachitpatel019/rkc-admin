/**
 * RKC 2027 Admin Hub (Plain HTML/CSS/JS)
 * Laptop-first horizontal management portal for 4 tables:
 *   - public."bhaiyo delegates"
 *   - public."behno delegates"
 *   - public."bhaiyo groups"
 *   - public."behno groups"
 *
 * All edits, additions, deletions, and Excel imports stage changes in memory.
 * The database is updated only when the user clicks "Save Changes".
 */
(function (global) {
  "use strict";

  const DB = global.RKC_ADMIN_DB;
  const EXCEL = global.RKC_EXCEL;

  const TABLES = [
    {
      key: "bhaiyo-delegates",
      label: "Bhaiyo Delegates",
      sqlName: 'public."bhaiyo delegates"',
      goshthiCol: "Goshthi Group",
      addLabel: "Add Bhaiyo Delegate",
      mandals: ["Bal", "Kishore", "Yuvak", "Sanyukt", "Premvati"],
    },
    {
      key: "behno-delegates",
      label: "Behno Delegates",
      sqlName: 'public."behno delegates"',
      goshthiCol: "Ghoshti Group",
      addLabel: "Add Behno Delegate",
      mandals: ["Balika", "Kishori", "Yuvati", "Mahila", "Premvati"],
    },
    {
      key: "bhaiyo-groups",
      label: "Bhaiyo Groups",
      sqlName: 'public."bhaiyo groups"',
      addLabel: "Add Bhaiyo Group",
    },
    {
      key: "behno-groups",
      label: "Behno Groups",
      sqlName: 'public."behno groups"',
      addLabel: "Add Behno Group",
    },
  ];

  const state = {
    activeTab: "bhaiyo-delegates",
    savedRows: {
      "bhaiyo-delegates": [],
      "behno-delegates": [],
      "bhaiyo-groups": [],
      "behno-groups": [],
    },
    rows: {
      "bhaiyo-delegates": [],
      "behno-delegates": [],
      "bhaiyo-groups": [],
      "behno-groups": [],
    },
    search: "",
    centerFilter: "ALL",
    mandalFilter: "ALL",
    goshthiFilter: "ALL",
    breakout1Filter: "ALL",
    breakout2Filter: "ALL",
    hotelFilter: "ALL",
    eventFilter: "ALL",
    toast: null,
    excelFile: null,
    excelFileName: null,
    excelKeepBlank: true,
    excelAnalysis: null,
    excelError: null,
  };

  function clone(obj) {
    return JSON.parse(JSON.stringify(obj));
  }

  function getActiveTableMeta() {
    return TABLES.find((t) => t.key === state.activeTab) || TABLES[0];
  }

  function isTableDirty(tableKey) {
    return (
      JSON.stringify(state.rows[tableKey] || []) !==
      JSON.stringify(state.savedRows[tableKey] || [])
    );
  }

  function getDirtyTables() {
    return TABLES.filter((t) => isTableDirty(t.key)).map((t) => t.key);
  }

  function esc(val) {
    return String(val ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function showToast(message) {
    state.toast = message;
    render();
    setTimeout(() => {
      if (state.toast === message) {
        state.toast = null;
        render();
      }
    }, 4500);
  }

  function matchNumericFilter(val, filterVal) {
    if (filterVal === "ALL") return true;
    if (filterVal === "UNASSIGNED") return val === null || val === undefined;
    return String(val) === filterVal;
  }

  function getUniqueIntOptions(list, field) {
    const nums = new Set();
    let hasBlank = false;
    for (const item of list) {
      const v = item[field];
      if (v === null || v === undefined || v === "") {
        hasBlank = true;
      } else {
        nums.add(Number(v));
      }
    }
    return {
      values: Array.from(nums).sort((a, b) => a - b),
      hasBlank,
    };
  }

  function hasActiveFilters() {
    if (state.search.trim() !== "") return true;
    if (DB.isDelegateTable(state.activeTab)) {
      return (
        state.centerFilter !== "ALL" ||
        state.mandalFilter !== "ALL" ||
        state.goshthiFilter !== "ALL" ||
        state.breakout1Filter !== "ALL" ||
        state.breakout2Filter !== "ALL" ||
        state.hotelFilter !== "ALL"
      );
    }
    return state.eventFilter !== "ALL";
  }

  function clearFilters() {
    state.search = "";
    state.centerFilter = "ALL";
    state.mandalFilter = "ALL";
    state.goshthiFilter = "ALL";
    state.breakout1Filter = "ALL";
    state.breakout2Filter = "ALL";
    state.hotelFilter = "ALL";
    state.eventFilter = "ALL";
  }

  function getFilteredRows() {
    const meta = getActiveTableMeta();
    const q = state.search.trim().toLowerCase();
    const list = state.rows[state.activeTab] || [];

    if (DB.isDelegateTable(state.activeTab)) {
      return list.filter((d) => {
        if (state.centerFilter !== "ALL" && d.Center !== state.centerFilter)
          return false;
        if (state.mandalFilter !== "ALL" && d.Mandal !== state.mandalFilter)
          return false;
        if (!matchNumericFilter(d[meta.goshthiCol], state.goshthiFilter))
          return false;
        if (!matchNumericFilter(d["Breakout 1 Group"], state.breakout1Filter))
          return false;
        if (!matchNumericFilter(d["Breakout 2 Group"], state.breakout2Filter))
          return false;
        if (!matchNumericFilter(d["Hotel Room"], state.hotelFilter))
          return false;
        if (!q) return true;
        const fullName = `${d["First Name"]} ${d["Middle Name"] || ""} ${d["Last Name"]}`.toLowerCase();
        return (
          d["BAPS ID"].toLowerCase().includes(q) ||
          String(d["BKMS ID"]).includes(q) ||
          fullName.includes(q) ||
          d.Seva.toLowerCase().includes(q) ||
          d.Center.toLowerCase().includes(q) ||
          d.Mandal.toLowerCase().includes(q) ||
          String(d["Hotel Room"] ?? "").toLowerCase().includes(q)
        );
      });
    }

    return list.filter((g) => {
      if (state.eventFilter !== "ALL" && (g.Event || "") !== state.eventFilter)
        return false;
      if (!q) return true;
      return (
        (g.Event || "").toLowerCase().includes(q) ||
        String(g["Group Number"] ?? "").includes(q) ||
        (g.Lead || "").toLowerCase().includes(q) ||
        String(g.Location ?? "").toLowerCase().includes(q)
      );
    });
  }

  const ICONS = {
    search: `<svg class="h-4 w-4 text-ink-400" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/></svg>`,
    upload: `<svg class="h-4 w-4 text-coral-700" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>`,
    download: `<svg class="h-4 w-4 text-jade-700" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>`,
    plus: `<svg class="h-4 w-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>`,
    save: `<svg class="h-4 w-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/></svg>`,
    edit: `<svg class="h-4 w-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M17 3a2.85 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5Z"/></svg>`,
    trash: `<svg class="h-4 w-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/><path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/></svg>`,
    reset: `<svg class="h-3.5 w-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 12a9 9 0 1 0 9-9 9.75 9.75 0 0 0-6.74 2.74L3 8"/><path d="M3 3v5h5"/></svg>`,
    close: `<svg class="h-5 w-5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>`,
  };

  function renderIntFilterSelect(id, label, options, currentVal) {
    return `
      <select id="${id}" class="rounded-full border border-sand-300 bg-white px-3.5 py-2 text-xs font-semibold text-ink-800 outline-none focus:border-coral-500">
        <option value="ALL">${esc(label)}: All</option>
        ${options.hasBlank ? `<option value="UNASSIGNED" ${currentVal === "UNASSIGNED" ? "selected" : ""}>${esc(label)}: Unassigned</option>` : ""}
        ${options.values
          .map(
            (n) =>
              `<option value="${n}" ${currentVal === String(n) ? "selected" : ""}>${esc(label)}: ${n}</option>`
          )
          .join("")}
      </select>
    `;
  }

  function render() {
    const root = document.getElementById("app-root");
    const meta = getActiveTableMeta();
    const isDelegate = DB.isDelegateTable(state.activeTab);
    const currentList = state.rows[state.activeTab] || [];
    const filteredRows = getFilteredRows();
    const dirtyTables = getDirtyTables();
    const hasUnsaved = dirtyTables.length > 0;

    const centers = isDelegate
      ? Array.from(new Set(currentList.map((d) => d.Center))).sort()
      : [];
    const mandals = isDelegate
      ? Array.from(new Set(currentList.map((d) => d.Mandal))).sort()
      : [];
    const goshthiOpts = isDelegate
      ? getUniqueIntOptions(currentList, meta.goshthiCol)
      : null;
    const b1Opts = isDelegate
      ? getUniqueIntOptions(currentList, "Breakout 1 Group")
      : null;
    const b2Opts = isDelegate
      ? getUniqueIntOptions(currentList, "Breakout 2 Group")
      : null;
    const hotelOpts = isDelegate
      ? getUniqueIntOptions(currentList, "Hotel Room")
      : null;

    const events = !isDelegate
      ? Array.from(
          new Set(currentList.map((g) => g.Event).filter(Boolean))
        ).sort()
      : [];

    root.innerHTML = `
      <div class="min-h-screen pb-12">
        <!-- Horizontal Top Bar -->
        <header class="glass sticky top-0 z-30 border-b border-white/70">
          <div class="mx-auto flex max-w-[1440px] items-center justify-between gap-4 px-6 py-3.5">
            <div class="flex items-center gap-3.5">
              <img src="assets/brand/sachu/mark-full.webp" alt="RKC 2027 Mark" class="h-10 w-auto select-none object-contain" />
              <div>
                <p class="flex items-center gap-2 text-[10px] font-bold uppercase tracking-[0.24em] text-coral-800">
                  <span aria-hidden="true" class="h-[3px] w-5 rounded-full bg-gradient-to-r from-coral-400 to-coral-700"></span>
                  RKC 2027 · Houston, TX
                </p>
                <h1 class="font-display text-xl leading-tight text-ink-900">Hospitality Admin Hub</h1>
              </div>
            </div>

            <nav aria-label="Database tables" class="flex items-center gap-1 rounded-full border border-sand-200 bg-sand-100/90 p-1">
              ${TABLES.map((t) => {
                const count = (state.rows[t.key] || []).length;
                const active = state.activeTab === t.key;
                const dirty = isTableDirty(t.key);
                return `
                  <button type="button" data-tab="${t.key}" class="flex items-center gap-1.5 rounded-full px-3.5 py-2 text-xs font-bold transition ${
                    active
                      ? "bg-ink-900 text-white shadow-sm"
                      : "text-ink-600 hover:text-ink-900"
                  }">
                    ${dirty ? `<span class="h-2 w-2 rounded-full bg-coral-400" title="Unsaved changes"></span>` : ""}
                    ${esc(t.label)}
                    <span class="rounded-full px-2 py-0.5 text-[11px] ${
                      active
                        ? "bg-white/20 text-white"
                        : "bg-sand-200 text-ink-700"
                    }">${count}</span>
                  </button>
                `;
              }).join("")}
            </nav>

            <div class="flex items-center gap-2">
              ${
                hasUnsaved
                  ? `<button type="button" id="btn-discard-changes" class="rounded-full border border-sand-300 bg-white px-3.5 py-2 text-xs font-semibold text-ink-700 transition hover:bg-sand-100">
                      Discard
                    </button>`
                  : ""
              }
              <button type="button" id="btn-save-db" ${hasUnsaved ? "" : "disabled"} class="inline-flex items-center gap-2 rounded-full px-4 py-2 text-xs font-bold transition ${
                hasUnsaved
                  ? "bg-jade-600 text-white shadow-sm hover:bg-jade-700"
                  : "cursor-not-allowed border border-sand-300 bg-white/70 text-ink-400"
              }">
                ${ICONS.save}
                ${hasUnsaved ? `Save Changes (${dirtyTables.length})` : "Saved"}
              </button>
              <button type="button" id="btn-reset-demo" class="inline-flex items-center gap-1.5 rounded-full border border-sand-300 bg-white px-3 py-2 text-xs font-semibold text-ink-700 transition hover:bg-sand-100" title="Reset local preview data">
                ${ICONS.reset}
              </button>
            </div>
          </div>
        </header>

        <main class="mx-auto max-w-[1440px] space-y-5 px-6 pt-6">
          ${
            hasUnsaved
              ? `<div class="flex items-center justify-between rounded-2xl border border-coral-300 bg-coral-50 px-5 py-2.5 text-xs font-semibold text-coral-900">
                  <span>You have unsaved changes. Click <strong>Save Changes</strong> in the top bar to update the database.</span>
                  <button type="button" id="btn-save-banner" class="rounded-full bg-coral-700 px-3.5 py-1 text-xs font-bold text-white hover:bg-coral-800">Save Now</button>
                </div>`
              : ""
          }

          ${
            state.toast
              ? `<div class="flex items-center justify-between rounded-2xl border border-jade-300 bg-jade-50 px-5 py-3 text-sm font-semibold text-jade-700 shadow-sm">
                  <span>${esc(state.toast)}</span>
                  <button type="button" id="btn-dismiss-toast" class="text-xs font-bold uppercase tracking-wider text-jade-700 hover:underline">Dismiss</button>
                </div>`
              : ""
          }

          <!-- Horizontal Toolbar -->
          <section class="card space-y-3 px-5 py-4">
            <div class="flex flex-wrap items-center justify-between gap-4">
              <div class="relative min-w-[280px] flex-1 max-w-md">
                <span class="pointer-events-none absolute left-3.5 top-1/2 -translate-y-1/2">${ICONS.search}</span>
                <input
                  id="search-input"
                  type="text"
                  value="${esc(state.search)}"
                  placeholder="${
                    isDelegate
                      ? "Search by BAPS ID, BKMS ID, name, center, seva, or room..."
                      : "Search by event, group #, lead, or location..."
                  }"
                  class="w-full rounded-full border border-sand-300 bg-sand-50/70 py-2 pl-10 pr-4 text-sm text-ink-900 outline-none transition focus:border-coral-500 focus:bg-white focus:ring-2 focus:ring-coral-200"
                />
              </div>

              <div class="flex items-center gap-2.5">
                <button type="button" id="btn-upload-excel" class="inline-flex items-center gap-2 rounded-full border border-ink-200 bg-white px-4 py-2 text-sm font-bold text-ink-800 transition hover:bg-ink-50">
                  ${ICONS.upload}
                  Upload Excel
                </button>
                <button type="button" id="btn-download-excel" class="inline-flex items-center gap-2 rounded-full border border-ink-200 bg-white px-4 py-2 text-sm font-bold text-ink-800 transition hover:bg-ink-50">
                  ${ICONS.download}
                  Download Excel
                </button>
                <button type="button" id="btn-add-entry" class="inline-flex items-center gap-2 rounded-full bg-coral-700 px-5 py-2 text-sm font-bold text-white shadow-glow transition hover:bg-coral-800">
                  ${ICONS.plus}
                  ${esc(meta.addLabel)}
                </button>
              </div>
            </div>

            <!-- Filters Row -->
            <div class="flex flex-wrap items-center gap-2.5 border-t border-sand-200/70 pt-3">
              <span class="text-[11px] font-bold uppercase tracking-wider text-ink-500">Filters:</span>
              ${
                isDelegate
                  ? `
                    <select id="filter-center" class="rounded-full border border-sand-300 bg-white px-3.5 py-2 text-xs font-semibold text-ink-800 outline-none focus:border-coral-500">
                      <option value="ALL">Center: All</option>
                      ${centers
                        .map(
                          (c) =>
                            `<option value="${esc(c)}" ${state.centerFilter === c ? "selected" : ""}>Center: ${esc(c)}</option>`
                        )
                        .join("")}
                    </select>
                    <select id="filter-mandal" class="rounded-full border border-sand-300 bg-white px-3.5 py-2 text-xs font-semibold text-ink-800 outline-none focus:border-coral-500">
                      <option value="ALL">Mandal: All</option>
                      ${mandals
                        .map(
                          (m) =>
                            `<option value="${esc(m)}" ${state.mandalFilter === m ? "selected" : ""}>Mandal: ${esc(m)}</option>`
                        )
                        .join("")}
                    </select>
                    ${renderIntFilterSelect("filter-goshthi", meta.goshthiCol.replace(" Group", ""), goshthiOpts, state.goshthiFilter)}
                    ${renderIntFilterSelect("filter-breakout1", "Breakout 1", b1Opts, state.breakout1Filter)}
                    ${renderIntFilterSelect("filter-breakout2", "Breakout 2", b2Opts, state.breakout2Filter)}
                    ${renderIntFilterSelect("filter-hotel", "Hotel Room", hotelOpts, state.hotelFilter)}
                  `
                  : `
                    <select id="filter-event" class="rounded-full border border-sand-300 bg-white px-3.5 py-2 text-xs font-semibold text-ink-800 outline-none focus:border-coral-500">
                      <option value="ALL">Event: All</option>
                      ${events
                        .map(
                          (ev) =>
                            `<option value="${esc(ev)}" ${state.eventFilter === ev ? "selected" : ""}>Event: ${esc(ev)}</option>`
                        )
                        .join("")}
                    </select>
                  `
              }
              ${
                hasActiveFilters()
                  ? `<button type="button" id="btn-clear-filters" class="rounded-full px-3 py-1.5 text-xs font-bold text-coral-700 hover:bg-coral-50">Clear Filters</button>`
                  : ""
              }
              <span class="ml-auto text-xs font-semibold text-ink-500">
                Showing ${filteredRows.length} of ${currentList.length}
              </span>
            </div>
          </section>

          <!-- Horizontal Data Table -->
          <section class="card overflow-hidden">
            ${
              isDelegate
                ? renderDelegatesTable(filteredRows, meta.goshthiCol)
                : renderGroupsTable(filteredRows)
            }
          </section>
        </main>
      </div>
    `;

    bindEvents();
  }

  function renderDelegatesTable(rows, goshthiCol) {
    return `
      <div class="overflow-x-auto">
        <table class="w-full min-w-[1120px] border-collapse text-left text-sm">
          <thead>
            <tr class="border-b border-sand-200 bg-sand-50/90 text-[11px] font-bold uppercase tracking-wider text-ink-600">
              <th class="px-4 py-3.5">BKMS ID</th>
              <th class="px-4 py-3.5">BAPS ID</th>
              <th class="px-4 py-3.5">Name</th>
              <th class="px-4 py-3.5">Seva</th>
              <th class="px-4 py-3.5">Center</th>
              <th class="px-4 py-3.5">Mandal</th>
              <th class="px-4 py-3.5 text-center">${esc(goshthiCol)}</th>
              <th class="px-4 py-3.5 text-center">Breakout 1</th>
              <th class="px-4 py-3.5 text-center">Breakout 2</th>
              <th class="px-4 py-3.5 text-center">Hotel Room</th>
              <th class="px-4 py-3.5 text-right">Actions</th>
            </tr>
          </thead>
          <tbody class="divide-y divide-sand-200/70">
            ${
              rows.length === 0
                ? `<tr><td colspan="11" class="px-6 py-12 text-center text-sm text-ink-500">No delegates match your current search or filters.</td></tr>`
                : rows
                    .map(
                      (d) => `
                  <tr class="transition hover:bg-sand-50/80">
                    <td class="px-4 py-3 font-mono text-xs font-semibold text-ink-700">${esc(d["BKMS ID"])}</td>
                    <td class="px-4 py-3 font-mono text-xs font-bold text-ink-900">${esc(d["BAPS ID"])}</td>
                    <td class="px-4 py-3 font-semibold text-ink-900">
                      ${esc(d["First Name"])} ${d["Middle Name"] ? esc(d["Middle Name"]) + " " : ""}${esc(d["Last Name"])}
                    </td>
                    <td class="px-4 py-3">
                      <span class="inline-flex rounded-full bg-coral-50 px-2.5 py-0.5 text-xs font-bold text-coral-800 ring-1 ring-coral-200">${esc(d.Seva)}</span>
                    </td>
                    <td class="px-4 py-3 text-ink-700">${esc(d.Center)}</td>
                    <td class="px-4 py-3">
                      <span class="inline-flex rounded-full bg-ink-50 px-2.5 py-0.5 text-xs font-semibold text-ink-700 ring-1 ring-ink-200">${esc(d.Mandal)}</span>
                    </td>
                    <td class="px-4 py-3 text-center font-semibold text-ink-800">${d[goshthiCol] ?? "—"}</td>
                    <td class="px-4 py-3 text-center font-semibold text-ink-800">${d["Breakout 1 Group"] ?? "—"}</td>
                    <td class="px-4 py-3 text-center font-semibold text-ink-800">${d["Breakout 2 Group"] ?? "—"}</td>
                    <td class="px-4 py-3 text-center font-mono text-xs font-semibold text-ink-700">${d["Hotel Room"] !== null && d["Hotel Room"] !== undefined ? esc(d["Hotel Room"]) : `<span class="font-sans text-ink-300">—</span>`}</td>
                    <td class="px-4 py-3 text-right">
                      <div class="inline-flex items-center gap-1.5">
                        <button type="button" data-edit-delegate="${esc(d["BAPS ID"])}" class="rounded-lg p-1.5 text-ink-600 transition hover:bg-ink-100 hover:text-ink-900" title="Edit delegate">${ICONS.edit}</button>
                        <button type="button" data-delete-delegate="${esc(d["BAPS ID"])}" class="rounded-lg p-1.5 text-coral-600 transition hover:bg-coral-50 hover:text-coral-800" title="Remove delegate">${ICONS.trash}</button>
                      </div>
                    </td>
                  </tr>
                `
                    )
                    .join("")
            }
          </tbody>
        </table>
      </div>
    `;
  }

  function renderGroupsTable(rows) {
    return `
      <div class="overflow-x-auto">
        <table class="w-full min-w-[780px] border-collapse text-left text-sm">
          <thead>
            <tr class="border-b border-sand-200 bg-sand-50/90 text-[11px] font-bold uppercase tracking-wider text-ink-600">
              <th class="px-5 py-3.5">Event</th>
              <th class="px-5 py-3.5">Group Number</th>
              <th class="px-5 py-3.5">Lead</th>
              <th class="px-5 py-3.5">Location</th>
              <th class="px-5 py-3.5 text-right">Actions</th>
            </tr>
          </thead>
          <tbody class="divide-y divide-sand-200/70">
            ${
              rows.length === 0
                ? `<tr><td colspan="5" class="px-6 py-12 text-center text-sm text-ink-500">No groups match your current search or filters.</td></tr>`
                : rows
                    .map((g) => {
                      const key = DB.groupKey(g);
                      return `
                  <tr class="transition hover:bg-sand-50/80">
                    <td class="px-5 py-3.5">
                      ${
                        g.Event
                          ? `<span class="inline-flex rounded-full bg-jade-50 px-3 py-0.5 text-xs font-bold text-jade-700 ring-1 ring-jade-200">${esc(g.Event)}</span>`
                          : `<span class="text-ink-300">—</span>`
                      }
                    </td>
                    <td class="px-5 py-3.5 font-display text-base text-ink-900">
                      ${g["Group Number"] !== null && g["Group Number"] !== undefined ? `Group ${esc(g["Group Number"])}` : `<span class="font-sans text-sm text-ink-300">—</span>`}
                    </td>
                    <td class="px-5 py-3.5 font-medium text-ink-800">${g.Lead ? esc(g.Lead) : `<span class="text-ink-300">Unassigned</span>`}</td>
                    <td class="px-5 py-3.5 font-mono text-xs font-semibold text-ink-700">${g.Location !== null && g.Location !== undefined ? `Room ${esc(g.Location)}` : `<span class="font-sans text-ink-300">—</span>`}</td>
                    <td class="px-5 py-3.5 text-right">
                      <div class="inline-flex items-center gap-1.5">
                        <button type="button" data-edit-group="${esc(key)}" class="rounded-lg p-1.5 text-ink-600 transition hover:bg-ink-100 hover:text-ink-900" title="Edit group">${ICONS.edit}</button>
                        <button type="button" data-delete-group="${esc(key)}" class="rounded-lg p-1.5 text-coral-600 transition hover:bg-coral-50 hover:text-coral-800" title="Remove group">${ICONS.trash}</button>
                      </div>
                    </td>
                  </tr>
                `;
                    })
                    .join("")
            }
          </tbody>
        </table>
      </div>
    `;
  }

  async function handleSaveToDatabase() {
    const dirty = getDirtyTables();
    if (dirty.length === 0) return;

    await Promise.all(
      dirty.map(async (tableKey) => {
        const saved = await DB.saveTable(tableKey, state.rows[tableKey]);
        state.savedRows[tableKey] = saved;
      })
    );
    showToast(`Saved changes to database (${dirty.length} table(s) updated).`);
  }

  function bindEvents() {
    document.querySelectorAll("[data-tab]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.activeTab = btn.getAttribute("data-tab");
        clearFilters();
        render();
      });
    });

    const searchInput = document.getElementById("search-input");
    if (searchInput) {
      searchInput.addEventListener("input", (e) => {
        const pos = e.target.selectionStart;
        state.search = e.target.value;
        render();
        const el = document.getElementById("search-input");
        if (el) {
          el.focus();
          el.setSelectionRange(pos, pos);
        }
      });
    }

    document.getElementById("filter-center")?.addEventListener("change", (e) => {
      state.centerFilter = e.target.value;
      render();
    });
    document.getElementById("filter-mandal")?.addEventListener("change", (e) => {
      state.mandalFilter = e.target.value;
      render();
    });
    document.getElementById("filter-goshthi")?.addEventListener("change", (e) => {
      state.goshthiFilter = e.target.value;
      render();
    });
    document.getElementById("filter-breakout1")?.addEventListener("change", (e) => {
      state.breakout1Filter = e.target.value;
      render();
    });
    document.getElementById("filter-breakout2")?.addEventListener("change", (e) => {
      state.breakout2Filter = e.target.value;
      render();
    });
    document.getElementById("filter-hotel")?.addEventListener("change", (e) => {
      state.hotelFilter = e.target.value;
      render();
    });
    document.getElementById("filter-event")?.addEventListener("change", (e) => {
      state.eventFilter = e.target.value;
      render();
    });

    document.getElementById("btn-clear-filters")?.addEventListener("click", () => {
      clearFilters();
      render();
    });

    document.getElementById("btn-save-db")?.addEventListener("click", handleSaveToDatabase);
    document.getElementById("btn-save-banner")?.addEventListener("click", handleSaveToDatabase);

    document.getElementById("btn-discard-changes")?.addEventListener("click", () => {
      TABLES.forEach((t) => {
        state.rows[t.key] = clone(state.savedRows[t.key]);
      });
      showToast("Discarded unsaved changes.");
    });

    document.getElementById("btn-reset-demo")?.addEventListener("click", () => {
      const fresh = DB.resetAllDemoData();
      state.savedRows = clone(fresh);
      state.rows = clone(fresh);
      showToast("Reset database to default demo data.");
    });

    document.getElementById("btn-dismiss-toast")?.addEventListener("click", () => {
      state.toast = null;
      render();
    });

    document.getElementById("btn-download-excel")?.addEventListener("click", () => {
      EXCEL.exportToExcel(state.activeTab, getFilteredRows());
    });

    document.getElementById("btn-upload-excel")?.addEventListener("click", () => {
      openExcelModal();
    });

    document.getElementById("btn-add-entry")?.addEventListener("click", () => {
      if (DB.isDelegateTable(state.activeTab)) {
        openDelegateModal(null);
      } else {
        openGroupModal(null);
      }
    });

    document.querySelectorAll("[data-edit-delegate]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const bapsId = btn.getAttribute("data-edit-delegate");
        const found = state.rows[state.activeTab].find(
          (d) => d["BAPS ID"] === bapsId
        );
        if (found) openDelegateModal(found);
      });
    });

    document.querySelectorAll("[data-delete-delegate]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const bapsId = btn.getAttribute("data-delete-delegate");
        const found = state.rows[state.activeTab].find(
          (d) => d["BAPS ID"] === bapsId
        );
        if (found) {
          openDeleteModal(
            "Remove Delegate",
            `Stage removal of ${found["First Name"]} ${found["Last Name"]} (${found["BAPS ID"]})? Click Save Changes afterward to update the database.`,
            () => {
              const norm = found["BAPS ID"].trim().toLowerCase();
              state.rows[state.activeTab] = state.rows[state.activeTab].filter(
                (d) => d["BAPS ID"].trim().toLowerCase() !== norm
              );
              showToast(`Staged removal of ${found["First Name"]} ${found["Last Name"]} (unsaved).`);
            }
          );
        }
      });
    });

    document.querySelectorAll("[data-edit-group]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const key = btn.getAttribute("data-edit-group");
        const found = state.rows[state.activeTab].find(
          (g) => DB.groupKey(g) === key
        );
        if (found) openGroupModal(found);
      });
    });

    document.querySelectorAll("[data-delete-group]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const key = btn.getAttribute("data-delete-group");
        const found = state.rows[state.activeTab].find(
          (g) => DB.groupKey(g) === key
        );
        if (found) {
          openDeleteModal(
            "Remove Group",
            `Stage removal of ${found.Event || "this"} Group${found["Group Number"] !== null ? " #" + found["Group Number"] : ""}? Click Save Changes afterward to update the database.`,
            () => {
              state.rows[state.activeTab] = state.rows[state.activeTab].filter(
                (g) => DB.groupKey(g) !== key
              );
              showToast("Staged group removal (unsaved).");
            }
          );
        }
      });
    });
  }

  // -------------------------------------------------------------------------
  // Modals (stage edits into state.rows without touching DB until Save)
  // -------------------------------------------------------------------------
  const inputCls =
    "w-full rounded-xl border border-sand-300 bg-white px-3.5 py-2 text-sm text-ink-900 outline-none transition focus:border-coral-500 focus:ring-2 focus:ring-coral-200";

  function closeModal() {
    document.getElementById("modal-root").innerHTML = "";
  }

  function openDelegateModal(initial) {
    const meta = getActiveTableMeta();
    const goshthiCol = meta.goshthiCol;
    const modalRoot = document.getElementById("modal-root");
    const defaultMandal = meta.mandals[1] || meta.mandals[0];

    modalRoot.innerHTML = `
      <div class="fixed inset-0 z-50 flex items-center justify-center bg-ink-950/40 p-4 backdrop-blur-sm" role="dialog" aria-modal="true">
        <div class="card w-full max-w-2xl overflow-hidden bg-sand-50">
          <div class="flex items-center justify-between border-b border-sand-200 px-6 py-4">
            <div>
              <p class="text-[11px] font-bold uppercase tracking-[0.2em] text-coral-700">${esc(meta.sqlName)}</p>
              <h2 class="font-display text-2xl text-ink-900">${initial ? "Edit Delegate" : esc(meta.addLabel)}</h2>
            </div>
            <button type="button" data-close-modal class="rounded-full p-2 text-ink-500 transition hover:bg-sand-200/70 hover:text-ink-900">${ICONS.close}</button>
          </div>
          <form id="delegate-form" class="space-y-4 px-6 py-5">
            <div id="delegate-form-error" class="hidden rounded-2xl border border-coral-300 bg-coral-50 px-4 py-2.5 text-sm font-medium text-coral-800"></div>
            <div class="grid grid-cols-3 gap-4">
              <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">BKMS ID *</span>
                <input name="bkmsId" type="number" required value="${initial ? esc(initial["BKMS ID"]) : ""}" placeholder="2306" class="${inputCls}" />
              </label>
              <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">BAPS ID *</span>
                <input name="bapsId" type="text" required value="${initial ? esc(initial["BAPS ID"]) : ""}" placeholder="AP6912001" class="${inputCls}" />
              </label>
              <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">Seva *</span>
                <input name="seva" type="text" required value="${initial ? esc(initial.Seva) : ""}" placeholder="RC / Karyakar / AV" class="${inputCls}" />
              </label>
            </div>
            <div class="grid grid-cols-3 gap-4">
              <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">First Name *</span>
                <input name="firstName" type="text" required value="${initial ? esc(initial["First Name"]) : ""}" placeholder="Aadi" class="${inputCls}" />
              </label>
              <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">Middle Name</span>
                <input name="middleName" type="text" value="${initial && initial["Middle Name"] ? esc(initial["Middle Name"]) : ""}" placeholder="Ashish" class="${inputCls}" />
              </label>
              <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">Last Name *</span>
                <input name="lastName" type="text" required value="${initial ? esc(initial["Last Name"]) : ""}" placeholder="Patel" class="${inputCls}" />
              </label>
            </div>
            <div class="grid grid-cols-2 gap-4">
              <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">Center *</span>
                <input name="center" type="text" required value="${initial ? esc(initial.Center) : ""}" placeholder="Dallas" class="${inputCls}" />
              </label>
              <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">Mandal *</span>
                <input name="mandal" type="text" list="rkc-mandal-options" required value="${initial ? esc(initial.Mandal) : esc(defaultMandal)}" class="${inputCls}" />
                <datalist id="rkc-mandal-options">
                  ${meta.mandals.map((m) => `<option value="${esc(m)}"></option>`).join("")}
                </datalist>
              </label>
            </div>
            <div class="grid grid-cols-4 gap-4">
              <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">${esc(goshthiCol)}</span>
                <input name="goshthiGroup" type="number" value="${initial && initial[goshthiCol] !== null && initial[goshthiCol] !== undefined ? esc(initial[goshthiCol]) : ""}" placeholder="9" class="${inputCls}" />
              </label>
              <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">Breakout 1 Group</span>
                <input name="breakout1Group" type="number" value="${initial && initial["Breakout 1 Group"] !== null && initial["Breakout 1 Group"] !== undefined ? esc(initial["Breakout 1 Group"]) : ""}" placeholder="2" class="${inputCls}" />
              </label>
              <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">Breakout 2 Group</span>
                <input name="breakout2Group" type="number" value="${initial && initial["Breakout 2 Group"] !== null && initial["Breakout 2 Group"] !== undefined ? esc(initial["Breakout 2 Group"]) : ""}" placeholder="5" class="${inputCls}" />
              </label>
              <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">Hotel Room</span>
                <input name="hotelRoom" type="number" value="${initial && initial["Hotel Room"] !== null && initial["Hotel Room"] !== undefined ? esc(initial["Hotel Room"]) : ""}" placeholder="221" class="${inputCls}" />
              </label>
            </div>
            <div class="flex items-center justify-end gap-3 border-t border-sand-200 pt-4">
              <button type="button" data-close-modal class="rounded-full border border-sand-300 bg-white px-5 py-2 text-sm font-semibold text-ink-700 transition hover:bg-sand-100">Cancel</button>
              <button type="submit" class="rounded-full bg-coral-700 px-6 py-2 text-sm font-bold text-white shadow-glow transition hover:bg-coral-800">${initial ? "Apply Edit" : "Stage Delegate"}</button>
            </div>
          </form>
        </div>
      </div>
    `;

    modalRoot.querySelectorAll("[data-close-modal]").forEach((el) => {
      el.addEventListener("click", closeModal);
    });

    document
      .getElementById("delegate-form")
      .addEventListener("submit", (e) => {
        e.preventDefault();
        const fd = new FormData(e.target);
        const errBox = document.getElementById("delegate-form-error");
        const toIntOrNull = (v) => {
          const s = String(v || "").trim();
          if (!s) return null;
          const n = Number(s);
          return Number.isInteger(n) ? n : null;
        };

        const bkmsId = toIntOrNull(fd.get("bkmsId"));
        if (bkmsId === null) {
          errBox.textContent = "BKMS ID must be a valid integer.";
          errBox.classList.remove("hidden");
          return;
        }

        const payload = {
          "BKMS ID": bkmsId,
          "BAPS ID": String(fd.get("bapsId")).trim(),
          Seva: String(fd.get("seva")).trim(),
          "First Name": String(fd.get("firstName")).trim(),
          "Last Name": String(fd.get("lastName")).trim(),
          "Middle Name": String(fd.get("middleName") || "").trim() || null,
          Center: String(fd.get("center")).trim(),
          Mandal: String(fd.get("mandal")).trim(),
          [goshthiCol]: toIntOrNull(fd.get("goshthiGroup")),
          "Breakout 1 Group": toIntOrNull(fd.get("breakout1Group")),
          "Breakout 2 Group": toIntOrNull(fd.get("breakout2Group")),
          "Hotel Room": toIntOrNull(fd.get("hotelRoom")),
        };

        const current = state.rows[state.activeTab];
        const newBapsNorm = payload["BAPS ID"].toLowerCase();

        if (initial) {
          const targetNorm = initial["BAPS ID"].trim().toLowerCase();
          const conflict = current.find(
            (d) =>
              d["BAPS ID"].trim().toLowerCase() !== targetNorm &&
              (d["BAPS ID"].trim().toLowerCase() === newBapsNorm ||
                d["BKMS ID"] === payload["BKMS ID"])
          );
          if (conflict) {
            errBox.textContent = `BAPS ID "${payload["BAPS ID"]}" or BKMS ID ${payload["BKMS ID"]} belongs to another delegate.`;
            errBox.classList.remove("hidden");
            return;
          }
          state.rows[state.activeTab] = current.map((d) =>
            d["BAPS ID"].trim().toLowerCase() === targetNorm ? payload : d
          );
          showToast(`Staged update for ${payload["First Name"]} ${payload["Last Name"]} (unsaved).`);
        } else {
          const conflict = current.find(
            (d) =>
              d["BAPS ID"].trim().toLowerCase() === newBapsNorm ||
              d["BKMS ID"] === payload["BKMS ID"]
          );
          if (conflict) {
            errBox.textContent = `Duplicate delegate: BAPS ID "${payload["BAPS ID"]}" or BKMS ID ${payload["BKMS ID"]} already exists.`;
            errBox.classList.remove("hidden");
            return;
          }
          state.rows[state.activeTab] = [payload, ...current];
          showToast(`Staged new delegate ${payload["First Name"]} ${payload["Last Name"]} (unsaved).`);
        }

        closeModal();
        render();
      });
  }

  function openGroupModal(initial) {
    const meta = getActiveTableMeta();
    const isBehno = state.activeTab === "behno-groups";
    const modalRoot = document.getElementById("modal-root");
    const originalKey = initial ? DB.groupKey(initial) : null;

    modalRoot.innerHTML = `
      <div class="fixed inset-0 z-50 flex items-center justify-center bg-ink-950/40 p-4 backdrop-blur-sm" role="dialog" aria-modal="true">
        <div class="card w-full max-w-lg overflow-hidden bg-sand-50">
          <div class="flex items-center justify-between border-b border-sand-200 px-6 py-4">
            <div>
              <p class="text-[11px] font-bold uppercase tracking-[0.2em] text-jade-700">${esc(meta.sqlName)}</p>
              <h2 class="font-display text-2xl text-ink-900">${initial ? "Edit Group" : esc(meta.addLabel)}</h2>
            </div>
            <button type="button" data-close-modal class="rounded-full p-2 text-ink-500 transition hover:bg-sand-200/70 hover:text-ink-900">${ICONS.close}</button>
          </div>
          <form id="group-form" class="space-y-4 px-6 py-5">
            <div id="group-form-error" class="hidden rounded-2xl border border-coral-300 bg-coral-50 px-4 py-2.5 text-sm font-medium text-coral-800"></div>
            <div class="grid grid-cols-2 gap-4">
              <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">Event ${isBehno ? "" : "*"}</span>
                <input name="event" type="text" list="rkc-event-options" ${isBehno ? "" : "required"} value="${initial && initial.Event ? esc(initial.Event) : isBehno ? "" : "Goshthi"}" placeholder="Goshthi" class="${inputCls}" />
                <datalist id="rkc-event-options">
                  <option value="Goshthi"></option>
                  <option value="Breakout 1"></option>
                  <option value="Breakout 2"></option>
                </datalist>
              </label>
              <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">Group Number ${isBehno ? "" : "*"}</span>
                <input name="groupNumber" type="number" ${isBehno ? "" : "required"} value="${initial && initial["Group Number"] !== null && initial["Group Number"] !== undefined ? esc(initial["Group Number"]) : ""}" placeholder="1" class="${inputCls}" />
              </label>
            </div>
            <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">Lead ${isBehno ? "*" : ""}</span>
              <input name="lead" type="text" ${isBehno ? "required" : ""} value="${initial && initial.Lead ? esc(initial.Lead) : ""}" placeholder="${isBehno ? "Priyanka Nair" : "Aadi Patel"}" class="${inputCls}" />
            </label>
            <label class="block space-y-1"><span class="text-xs font-bold uppercase tracking-wider text-ink-600">Location (Room #) ${isBehno ? "*" : ""}</span>
              <input name="location" type="number" ${isBehno ? "required" : ""} value="${initial && initial.Location !== null && initial.Location !== undefined ? esc(initial.Location) : ""}" placeholder="109" class="${inputCls}" />
            </label>
            <div class="flex items-center justify-end gap-3 border-t border-sand-200 pt-4">
              <button type="button" data-close-modal class="rounded-full border border-sand-300 bg-white px-5 py-2 text-sm font-semibold text-ink-700 transition hover:bg-sand-100">Cancel</button>
              <button type="submit" class="rounded-full bg-coral-700 px-6 py-2 text-sm font-bold text-white shadow-glow transition hover:bg-coral-800">${initial ? "Apply Edit" : "Stage Group"}</button>
            </div>
          </form>
        </div>
      </div>
    `;

    modalRoot.querySelectorAll("[data-close-modal]").forEach((el) => {
      el.addEventListener("click", closeModal);
    });

    document
      .getElementById("group-form")
      .addEventListener("submit", (e) => {
        e.preventDefault();
        const fd = new FormData(e.target);
        const errBox = document.getElementById("group-form-error");
        const toIntOrNull = (v) => {
          const s = String(v || "").trim();
          if (!s) return null;
          const n = Number(s);
          return Number.isInteger(n) ? n : null;
        };

        const eventVal = String(fd.get("event") || "").trim() || null;
        const groupNumVal = toIntOrNull(fd.get("groupNumber"));
        const leadVal = String(fd.get("lead") || "").trim() || null;
        const locationVal = toIntOrNull(fd.get("location"));

        if (!isBehno) {
          if (!eventVal) {
            errBox.textContent = "Event is required for bhaiyo groups.";
            errBox.classList.remove("hidden");
            return;
          }
          if (groupNumVal === null) {
            errBox.textContent = "Group Number must be a valid integer.";
            errBox.classList.remove("hidden");
            return;
          }
        } else {
          if (!leadVal) {
            errBox.textContent = "Lead is required for behno groups.";
            errBox.classList.remove("hidden");
            return;
          }
          if (locationVal === null) {
            errBox.textContent = "Location must be a valid integer.";
            errBox.classList.remove("hidden");
            return;
          }
        }

        const payload = {
          Event: eventVal,
          "Group Number": groupNumVal,
          Lead: leadVal,
          Location: locationVal,
        };

        const current = state.rows[state.activeTab];
        const newKey = DB.groupKey(payload);

        if (initial) {
          const conflict = current.find(
            (g) => DB.groupKey(g) !== originalKey && DB.groupKey(g) === newKey
          );
          if (conflict) {
            errBox.textContent = "A matching group entry already exists.";
            errBox.classList.remove("hidden");
            return;
          }
          state.rows[state.activeTab] = current.map((g) =>
            DB.groupKey(g) === originalKey ? payload : g
          );
          showToast("Staged group update (unsaved).");
        } else {
          if (current.some((g) => DB.groupKey(g) === newKey)) {
            errBox.textContent = "Duplicate group entry already exists.";
            errBox.classList.remove("hidden");
            return;
          }
          state.rows[state.activeTab] = [payload, ...current];
          showToast("Staged new group (unsaved).");
        }

        closeModal();
        render();
      });
  }

  function openDeleteModal(title, description, onConfirm) {
    const modalRoot = document.getElementById("modal-root");
    modalRoot.innerHTML = `
      <div class="fixed inset-0 z-50 flex items-center justify-center bg-ink-950/40 p-4 backdrop-blur-sm" role="dialog" aria-modal="true">
        <div class="card w-full max-w-md overflow-hidden bg-sand-50">
          <div class="flex items-center justify-between border-b border-sand-200 px-6 py-4">
            <div class="flex items-center gap-2.5 text-coral-700">
              ${ICONS.trash}
              <h2 class="font-display text-xl text-ink-900">${esc(title)}</h2>
            </div>
            <button type="button" data-close-modal class="rounded-full p-1.5 text-ink-500 transition hover:bg-sand-200/70">${ICONS.close}</button>
          </div>
          <div class="px-6 py-5">
            <p class="text-sm leading-relaxed text-ink-700">${esc(description)}</p>
            <div class="mt-6 flex items-center justify-end gap-3">
              <button type="button" data-close-modal class="rounded-full border border-sand-300 bg-white px-5 py-2 text-sm font-semibold text-ink-700 transition hover:bg-sand-100">Cancel</button>
              <button type="button" id="btn-confirm-delete" class="rounded-full bg-coral-700 px-5 py-2 text-sm font-bold text-white shadow-glow transition hover:bg-coral-800">Remove Entry</button>
            </div>
          </div>
        </div>
      </div>
    `;

    modalRoot.querySelectorAll("[data-close-modal]").forEach((el) => {
      el.addEventListener("click", closeModal);
    });
    document
      .getElementById("btn-confirm-delete")
      .addEventListener("click", () => {
        onConfirm();
        closeModal();
        render();
      });
  }

  function openExcelModal() {
    state.excelFile = null;
    state.excelFileName = null;
    state.excelAnalysis = null;
    state.excelError = null;
    renderExcelModal();
  }

  async function reanalyzeSelectedExcel() {
    if (!state.excelFile) return;
    try {
      state.excelAnalysis = await EXCEL.analyzeExcel(
        state.activeTab,
        state.excelFile,
        state.rows[state.activeTab],
        { keepExistingOnBlank: state.excelKeepBlank }
      );
      state.excelError = null;
    } catch (err) {
      state.excelError = err.message;
      state.excelAnalysis = null;
    }
    renderExcelModal();
  }

  function renderExcelModal() {
    const modalRoot = document.getElementById("modal-root");
    const meta = getActiveTableMeta();
    const a = state.excelAnalysis;
    const isDelegate = DB.isDelegateTable(state.activeTab);
    const totalApplicable = a ? a.newItems.length + a.updatedItems.length : 0;

    modalRoot.innerHTML = `
      <div class="fixed inset-0 z-50 flex items-center justify-center bg-ink-950/40 p-4 backdrop-blur-sm" role="dialog" aria-modal="true">
        <div class="card flex max-h-[88vh] w-full max-w-3xl flex-col overflow-hidden bg-sand-50">
          <div class="flex items-center justify-between border-b border-sand-200 px-6 py-4">
            <div>
              <p class="text-[11px] font-bold uppercase tracking-[0.2em] text-coral-700">Excel Upload · ${esc(meta.sqlName)}</p>
              <h2 class="font-display text-2xl text-ink-900">Import &amp; Update ${esc(meta.label)}</h2>
            </div>
            <button type="button" data-close-modal class="rounded-full p-2 text-ink-500 transition hover:bg-sand-200/70 hover:text-ink-900">${ICONS.close}</button>
          </div>

          <div class="flex-1 space-y-4 overflow-y-auto px-6 py-5">
            <div id="excel-dropzone" class="flex cursor-pointer flex-col items-center justify-center rounded-2xl border-2 border-dashed border-sand-300 bg-white/70 px-6 py-7 text-center transition hover:border-coral-400 hover:bg-coral-50/40">
              <div class="mb-2.5 flex h-11 w-11 items-center justify-center rounded-2xl bg-coral-100 text-coral-700">
                ${ICONS.upload}
              </div>
              <p class="text-sm font-bold text-ink-900">
                ${state.excelFileName ? `Selected: ${esc(state.excelFileName)}` : "Drop an Excel (.xlsx, .xls, .csv) file here or click to browse"}
              </p>
              <p class="mt-1 max-w-lg text-xs text-ink-500">
                ${
                  isDelegate
                    ? "New rows are added, and existing rows (matched by BAPS ID / BKMS ID) are compared field-by-field so any changed fields are updated."
                    : "New groups are added, and existing groups are compared field-by-field so any changed fields are updated."
                }
              </p>
              <input id="excel-file-input" type="file" accept=".xlsx,.xls,.csv" class="hidden" />
            </div>

            <label class="flex cursor-pointer items-center gap-2.5 rounded-xl border border-sand-200 bg-white px-4 py-2.5 text-xs font-semibold text-ink-800">
              <input id="excel-keep-blank" type="checkbox" ${state.excelKeepBlank ? "checked" : ""} class="h-4 w-4 accent-coral-700" />
              Keep existing values when a cell in the uploaded Excel is blank
            </label>

            ${
              state.excelError
                ? `<div class="rounded-2xl border border-coral-300 bg-coral-50 px-4 py-3 text-sm font-medium text-coral-800">${esc(state.excelError)}</div>`
                : ""
            }

            ${
              a
                ? `
                  <div class="grid grid-cols-4 gap-3">
                    <div class="rounded-2xl border border-jade-200 bg-jade-50 px-4 py-3">
                      <p class="text-[11px] font-bold uppercase tracking-wider text-jade-700">New (Add)</p>
                      <p class="font-display mt-1 text-2xl text-jade-700">${a.newItems.length}</p>
                    </div>
                    <div class="rounded-2xl border border-coral-200 bg-coral-50 px-4 py-3">
                      <p class="text-[11px] font-bold uppercase tracking-wider text-coral-700">Changed (Update)</p>
                      <p class="font-display mt-1 text-2xl text-coral-700">${a.updatedItems.length}</p>
                    </div>
                    <div class="rounded-2xl border border-sand-300 bg-white px-4 py-3">
                      <p class="text-[11px] font-bold uppercase tracking-wider text-ink-500">Unchanged</p>
                      <p class="font-display mt-1 text-2xl text-ink-800">${a.unchangedItems.length}</p>
                    </div>
                    <div class="rounded-2xl border border-sand-300 bg-white px-4 py-3">
                      <p class="text-[11px] font-bold uppercase tracking-wider text-ink-500">Invalid / Dup</p>
                      <p class="font-display mt-1 text-2xl text-ink-800">${a.invalidRows.length + a.duplicateInFile.length}</p>
                    </div>
                  </div>
                  ${
                    a.updatedItems.length > 0
                      ? `<div class="rounded-2xl border border-coral-200 bg-white p-4">
                          <p class="mb-2 text-xs font-bold uppercase tracking-wider text-coral-800">Detected Updates (${a.updatedItems.length})</p>
                          <ul class="max-h-36 space-y-1.5 overflow-y-auto text-xs text-ink-700">
                            ${a.updatedItems
                              .slice(0, 30)
                              .map(
                                (u) =>
                                  `<li><strong class="text-ink-900">${esc(u.label)}:</strong> ${u.changes
                                    .map(
                                      (c) =>
                                        `${esc(c.field)} (${esc(c.from ?? "—")} → ${esc(c.to ?? "—")})`
                                    )
                                    .join(", ")}</li>`
                              )
                              .join("")}
                            ${a.updatedItems.length > 30 ? `<li class="italic text-ink-400">…and ${a.updatedItems.length - 30} more</li>` : ""}
                          </ul>
                        </div>`
                      : ""
                  }
                  ${
                    a.invalidRows.length > 0 || a.duplicateInFile.length > 0
                      ? `<div class="rounded-2xl border border-sand-200 bg-white p-4">
                          <p class="mb-2 text-xs font-bold uppercase tracking-wider text-ink-600">Skipped Invalid / In-File Duplicates</p>
                          <ul class="max-h-24 space-y-1 overflow-y-auto text-xs text-ink-600">
                            ${a.invalidRows.slice(0, 15).map((inv) => `<li>• Row ${inv.rowNumber}: ${esc(inv.reason)}</li>`).join("")}
                            ${a.duplicateInFile.slice(0, 15).map((d) => `<li>• ${esc(d.reason)}</li>`).join("")}
                          </ul>
                        </div>`
                      : ""
                  }
                `
                : ""
            }
          </div>

          <div class="flex items-center justify-between border-t border-sand-200 px-6 py-4">
            <span class="text-xs text-ink-500">
              ${a ? `Scanned ${a.totalRows} row(s) · Stages changes until you click Save Changes` : "No file selected yet"}
            </span>
            <div class="flex items-center gap-3">
              <button type="button" data-close-modal class="rounded-full border border-sand-300 bg-white px-5 py-2 text-sm font-semibold text-ink-700 transition hover:bg-sand-100">Cancel</button>
              <button type="button" id="btn-confirm-excel" ${totalApplicable === 0 ? "disabled" : ""} class="rounded-full bg-coral-700 px-6 py-2 text-sm font-bold text-white shadow-glow transition hover:bg-coral-800 disabled:cursor-not-allowed disabled:opacity-50">
                Stage ${a ? `${a.newItems.length} New + ${a.updatedItems.length} Updated` : "Changes"}
              </button>
            </div>
          </div>
        </div>
      </div>
    `;

    modalRoot.querySelectorAll("[data-close-modal]").forEach((el) => {
      el.addEventListener("click", closeModal);
    });

    document
      .getElementById("excel-keep-blank")
      .addEventListener("change", (e) => {
        state.excelKeepBlank = e.target.checked;
        reanalyzeSelectedExcel();
      });

    const dropzone = document.getElementById("excel-dropzone");
    const fileInput = document.getElementById("excel-file-input");

    const processFile = async (file) => {
      if (!file) return;
      state.excelFile = file;
      state.excelFileName = file.name;
      await reanalyzeSelectedExcel();
    };

    dropzone.addEventListener("click", () => fileInput.click());
    dropzone.addEventListener("dragover", (e) => e.preventDefault());
    dropzone.addEventListener("drop", (e) => {
      e.preventDefault();
      processFile(e.dataTransfer.files?.[0]);
    });
    fileInput.addEventListener("change", (e) => processFile(e.target.files?.[0]));

    document
      .getElementById("btn-confirm-excel")
      .addEventListener("click", () => {
        if (!state.excelAnalysis) return;
        const { newItems, updatedItems } = state.excelAnalysis;
        if (newItems.length === 0 && updatedItems.length === 0) return;

        let next = state.rows[state.activeTab].slice();

        if (isDelegate) {
          const updateMap = new Map(
            updatedItems.map((u) => [u.matchKey.trim().toLowerCase(), u.merged])
          );
          next = next.map((d) => {
            const m = updateMap.get(d["BAPS ID"].trim().toLowerCase());
            return m ? m : d;
          });
        } else {
          const updateMap = new Map(
            updatedItems.map((u) => [u.matchKey, u.merged])
          );
          next = next.map((g) => {
            const m = updateMap.get(DB.groupKey(g));
            return m ? m : g;
          });
        }

        state.rows[state.activeTab] = [...newItems, ...next];
        showToast(
          `Staged ${newItems.length} new and ${updatedItems.length} updated record(s) for ${meta.label}. Click Save Changes to update the database.`
        );
        closeModal();
        render();
      });
  }

  global.addEventListener("beforeunload", (e) => {
    if (getDirtyTables().length > 0) {
      e.preventDefault();
      e.returnValue = "";
    }
  });

  async function init() {
    const [bd, bhd, bg, bhg] = await Promise.all([
      DB.getRows("bhaiyo-delegates"),
      DB.getRows("behno-delegates"),
      DB.getRows("bhaiyo-groups"),
      DB.getRows("behno-groups"),
    ]);
    const loaded = {
      "bhaiyo-delegates": bd,
      "behno-delegates": bhd,
      "bhaiyo-groups": bg,
      "behno-groups": bhg,
    };
    state.savedRows = clone(loaded);
    state.rows = clone(loaded);
    render();
  }

  init();
})(window);
