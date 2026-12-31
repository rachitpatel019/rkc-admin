/**
 * Excel (.xlsx / .xls / .csv) import with full field-level change detection & export.
 * Categories returned by analyzeExcel:
 *   - newItems: rows not yet in table
 *   - updatedItems: existing rows (matched by BAPS ID / BKMS ID or groupKey) where >=1 field changed
 *   - unchangedItems: existing rows where all fields match
 *   - duplicateInFile: repeated rows within the same spreadsheet
 *   - invalidRows: rows missing required NOT NULL fields
 */
(function (global) {
  "use strict";

  const DB = global.RKC_ADMIN_DB;

  function normalizeHeader(key) {
    return String(key).toLowerCase().replace(/[^a-z0-9]/g, "");
  }

  function getCell(row, candidates) {
    const map = new Map();
    for (const [k, v] of Object.entries(row)) {
      map.set(normalizeHeader(k), v);
    }
    for (const candidate of candidates) {
      const val = map.get(normalizeHeader(candidate));
      if (val !== undefined && val !== null && String(val).trim() !== "") {
        return val;
      }
    }
    return undefined;
  }

  function toRequiredString(val) {
    return val === undefined || val === null ? "" : String(val).trim();
  }

  function toOptionalString(val) {
    const s = toRequiredString(val);
    return s === "" ? null : s;
  }

  function toOptionalInt(val) {
    if (val === undefined || val === null || String(val).trim() === "") {
      return null;
    }
    const num = Number(String(val).trim());
    return Number.isInteger(num)
      ? num
      : Number.isNaN(num)
        ? null
        : Math.trunc(num);
  }

  function ensureXlsx() {
    if (!global.XLSX) {
      throw new Error(
        "Excel library (SheetJS) failed to load. Check your internet connection."
      );
    }
    return global.XLSX;
  }

  function valuesEqual(a, b) {
    const norm = (v) => (v === undefined || v === null || v === "" ? null : v);
    return norm(a) === norm(b);
  }

  function diffObjects(existing, incoming, fields, keepExistingOnBlank) {
    const merged = { ...existing };
    const changes = [];

    for (const field of fields) {
      const oldVal = existing[field] ?? null;
      const newVal = incoming[field] ?? null;

      if (keepExistingOnBlank && newVal === null && oldVal !== null) {
        continue;
      }

      if (!valuesEqual(oldVal, newVal)) {
        merged[field] = newVal;
        changes.push({
          field,
          from: oldVal,
          to: newVal,
        });
      }
    }

    return { merged, changes };
  }

  async function analyzeExcel(tableKey, file, existingRows, options = {}) {
    const keepExistingOnBlank = options.keepExistingOnBlank !== false;
    const XLSX = ensureXlsx();
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array" });
    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
    const rawRows = XLSX.utils.sheet_to_json(firstSheet, { defval: "" });

    if (DB.isDelegateTable(tableKey)) {
      return analyzeDelegates(
        tableKey,
        rawRows,
        existingRows,
        keepExistingOnBlank
      );
    }
    return analyzeGroups(tableKey, rawRows, existingRows, keepExistingOnBlank);
  }

  function analyzeDelegates(
    tableKey,
    rawRows,
    existingDelegates,
    keepExistingOnBlank
  ) {
    const goshthiCol =
      tableKey === "behno-delegates" ? "Ghoshti Group" : "Goshthi Group";

    const fields = [
      "BKMS ID",
      "BAPS ID",
      "Seva",
      "First Name",
      "Last Name",
      "Middle Name",
      "Center",
      "Mandal",
      goshthiCol,
      "Breakout 1 Group",
      "Breakout 2 Group",
      "Hotel Room",
    ];

    const byBaps = new Map();
    const byBkms = new Map();
    existingDelegates.forEach((d, idx) => {
      byBaps.set(d["BAPS ID"].trim().toLowerCase(), { row: d, index: idx });
      byBkms.set(d["BKMS ID"], { row: d, index: idx });
    });

    const seenBapsInFile = new Set();
    const seenBkmsInFile = new Set();

    const newItems = [];
    const updatedItems = [];
    const unchangedItems = [];
    const duplicateInFile = [];
    const invalidRows = [];

    rawRows.forEach((raw, idx) => {
      const rowNumber = idx + 2;
      const bkmsId = toOptionalInt(
        getCell(raw, ["BKMS ID", "bkms_id", "bkms", "BKMSID"])
      );
      const bapsId = toRequiredString(
        getCell(raw, ["BAPS ID", "baps_id", "baps", "BAPSID"])
      );
      const seva = toRequiredString(getCell(raw, ["Seva", "sevas"]));
      const firstName = toRequiredString(
        getCell(raw, ["First Name", "first_name", "First"])
      );
      const lastName = toRequiredString(
        getCell(raw, ["Last Name", "last_name", "Last"])
      );
      const middleName = toOptionalString(
        getCell(raw, ["Middle Name", "middle_name", "Middle"])
      );
      const center = toRequiredString(getCell(raw, ["Center", "Mandir"]));
      const mandal = toRequiredString(getCell(raw, ["Mandal"]));

      const missing = [];
      if (bkmsId === null) missing.push("BKMS ID");
      if (!bapsId) missing.push("BAPS ID");
      if (!seva) missing.push("Seva");
      if (!firstName) missing.push("First Name");
      if (!lastName) missing.push("Last Name");
      if (!center) missing.push("Center");
      if (!mandal) missing.push("Mandal");

      if (missing.length > 0 || bkmsId === null) {
        invalidRows.push({
          rowNumber,
          reason: `Missing required field(s): ${missing.join(", ")}`,
        });
        return;
      }

      const incoming = {
        "BKMS ID": bkmsId,
        "BAPS ID": bapsId,
        Seva: seva,
        "First Name": firstName,
        "Last Name": lastName,
        "Middle Name": middleName,
        Center: center,
        Mandal: mandal,
        [goshthiCol]: toOptionalInt(
          getCell(raw, [
            "Goshthi Group",
            "Ghoshti Group",
            "goshthi_group",
            "ghoshti_group",
            "Goshthi",
            "Ghoshti",
          ])
        ),
        "Breakout 1 Group": toOptionalInt(
          getCell(raw, ["Breakout 1 Group", "breakout_1_group", "Breakout 1"])
        ),
        "Breakout 2 Group": toOptionalInt(
          getCell(raw, ["Breakout 2 Group", "breakout_2_group", "Breakout 2"])
        ),
        "Hotel Room": toOptionalInt(
          getCell(raw, ["Hotel Room", "hotel_room", "Room"])
        ),
      };

      const bapsKey = bapsId.toLowerCase();
      if (seenBapsInFile.has(bapsKey) || seenBkmsInFile.has(bkmsId)) {
        duplicateInFile.push({
          row: incoming,
          reason: `Row ${rowNumber}: Duplicate BAPS ID "${bapsId}" or BKMS ID ${bkmsId} within Excel file`,
        });
        return;
      }
      seenBapsInFile.add(bapsKey);
      seenBkmsInFile.add(bkmsId);

      const existingMatch = byBaps.get(bapsKey) || byBkms.get(bkmsId);
      if (!existingMatch) {
        newItems.push(incoming);
        return;
      }

      const { merged, changes } = diffObjects(
        existingMatch.row,
        incoming,
        fields,
        keepExistingOnBlank
      );

      if (changes.length === 0) {
        unchangedItems.push(existingMatch.row);
      } else {
        updatedItems.push({
          matchKey: existingMatch.row["BAPS ID"],
          label: `${merged["First Name"]} ${merged["Last Name"]} (${merged["BAPS ID"]})`,
          merged,
          changes,
        });
      }
    });

    return {
      totalRows: rawRows.length,
      newItems,
      updatedItems,
      unchangedItems,
      duplicateInFile,
      invalidRows,
    };
  }

  function analyzeGroups(
    tableKey,
    rawRows,
    existingGroups,
    keepExistingOnBlank
  ) {
    const isBehno = tableKey === "behno-groups";
    const fields = ["Event", "Group Number", "Lead", "Location"];

    const existingMap = new Map();
    existingGroups.forEach((g) => {
      existingMap.set(DB.groupKey(g), g);
    });
    const seenInFile = new Set();

    const newItems = [];
    const updatedItems = [];
    const unchangedItems = [];
    const duplicateInFile = [];
    const invalidRows = [];

    rawRows.forEach((raw, idx) => {
      const rowNumber = idx + 2;
      const event = toOptionalString(getCell(raw, ["Event", "Session"]));
      const groupNumber = toOptionalInt(
        getCell(raw, ["Group Number", "group_number", "Group", "Number"])
      );
      const lead = toOptionalString(getCell(raw, ["Lead", "Leader"]));
      const location = toOptionalInt(
        getCell(raw, ["Location", "Room", "Room Number"])
      );

      const missing = [];
      if (isBehno) {
        if (!lead) missing.push("Lead");
        if (location === null) missing.push("Location (integer)");
      } else {
        if (!event) missing.push("Event");
        if (groupNumber === null) missing.push("Group Number");
      }

      if (missing.length > 0) {
        invalidRows.push({
          rowNumber,
          reason: `Missing required field(s): ${missing.join(", ")}`,
        });
        return;
      }

      const incoming = {
        Event: event,
        "Group Number": groupNumber,
        Lead: lead,
        Location: location,
      };

      const key = DB.groupKey(incoming);
      if (seenInFile.has(key)) {
        duplicateInFile.push({
          row: incoming,
          reason: `Row ${rowNumber}: Duplicate group within Excel file`,
        });
        return;
      }
      seenInFile.add(key);

      const existingMatch = existingMap.get(key);
      if (!existingMatch) {
        newItems.push(incoming);
        return;
      }

      const { merged, changes } = diffObjects(
        existingMatch,
        incoming,
        fields,
        keepExistingOnBlank
      );

      if (changes.length === 0) {
        unchangedItems.push(existingMatch);
      } else {
        updatedItems.push({
          matchKey: key,
          label: `${merged.Event || "Group"} #${merged["Group Number"] ?? "—"}`,
          merged,
          changes,
        });
      }
    });

    return {
      totalRows: rawRows.length,
      newItems,
      updatedItems,
      unchangedItems,
      duplicateInFile,
      invalidRows,
    };
  }

  const SHEET_NAMES = {
    "bhaiyo-delegates": "bhaiyo delegates",
    "behno-delegates": "behno delegates",
    "bhaiyo-groups": "bhaiyo groups",
    "behno-groups": "behno groups",
  };

  function exportToExcel(tableKey, rows) {
    const XLSX = ensureXlsx();
    const worksheet = XLSX.utils.json_to_sheet(rows);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, SHEET_NAMES[tableKey]);
    XLSX.writeFile(workbook, `rkc-2027-${tableKey}.xlsx`);
  }

  global.RKC_EXCEL = {
    analyzeExcel,
    exportToExcel,
  };
})(window);
