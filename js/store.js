/**
 * RKC 2027 Admin Data Store (Plain JS)
 * Mirrors the four PostgreSQL tables:
 *   - public."bhaiyo delegates"
 *   - public."behno delegates"
 *   - public."bhaiyo groups"
 *   - public."behno groups"
 *
 * Uses localStorage as the persistent database layer.
 * Changes are staged in memory in app.js and only persisted here when Save is clicked.
 */
(function (global) {
  "use strict";

  const STORAGE_KEYS = {
    "bhaiyo-delegates": "rkc_admin_bhaiyo_delegates_v2",
    "behno-delegates": "rkc_admin_behno_delegates_v2",
    "bhaiyo-groups": "rkc_admin_bhaiyo_groups_v2",
    "behno-groups": "rkc_admin_behno_groups_v2",
  };

  const API_PATHS = {
    "bhaiyo-delegates": "/api/bhaiyo-delegates",
    "behno-delegates": "/api/behno-delegates",
    "bhaiyo-groups": "/api/bhaiyo-groups",
    "behno-groups": "/api/behno-groups",
  };

  const SEED_DATA = {
    "bhaiyo-delegates": [
      {
        "BKMS ID": 2306,
        "BAPS ID": "AP6912001",
        Seva: "RC",
        "First Name": "Aadi",
        "Last Name": "Patel",
        "Middle Name": "Ashish",
        Center: "Dallas",
        Mandal: "Kishore",
        "Goshthi Group": 9,
        "Breakout 1 Group": 2,
        "Breakout 2 Group": 5,
        "Hotel Room": 221,
      },
      {
        "BKMS ID": 2418,
        "BAPS ID": "KK8821004",
        Seva: "Karyakar",
        "First Name": "Karan",
        "Last Name": "Khambhati",
        "Middle Name": null,
        Center: "Jackson",
        Mandal: "Yuvak",
        "Goshthi Group": 4,
        "Breakout 1 Group": 1,
        "Breakout 2 Group": 3,
        "Hotel Room": 221,
      },
      {
        "BKMS ID": 2501,
        "BAPS ID": "ND4410002",
        Seva: "Hospitality",
        "First Name": "Nilesh",
        "Last Name": "Dalal",
        "Middle Name": "Ramesh",
        Center: "Little Rock",
        Mandal: "Yuvak",
        "Goshthi Group": 9,
        "Breakout 1 Group": 2,
        "Breakout 2 Group": 4,
        "Hotel Room": 221,
      },
    ],
    "behno-delegates": [
      {
        "BKMS ID": 3102,
        "BAPS ID": "PN7741001",
        Seva: "RC",
        "First Name": "Priyanka",
        "Last Name": "Nair",
        "Middle Name": null,
        Center: "Houston",
        Mandal: "Yuvati",
        "Ghoshti Group": 2,
        "Breakout 1 Group": 1,
        "Breakout 2 Group": 4,
        "Hotel Room": 304,
      },
      {
        "BKMS ID": 3215,
        "BAPS ID": "ST5520003",
        Seva: "Hospitality",
        "First Name": "Shreya",
        "Last Name": "Trivedi",
        "Middle Name": "Kiran",
        Center: "Dallas",
        Mandal: "Kishori",
        "Ghoshti Group": 2,
        "Breakout 1 Group": 3,
        "Breakout 2 Group": 2,
        "Hotel Room": 304,
      },
    ],
    "bhaiyo-groups": [
      {
        Event: "Goshthi",
        "Group Number": 9,
        Lead: "Aadi Patel",
        Location: 109,
      },
      {
        Event: "Breakout 1",
        "Group Number": 1,
        Lead: "Karan Khambhati",
        Location: 201,
      },
    ],
    "behno-groups": [
      {
        Event: "Goshthi",
        "Group Number": 2,
        Lead: "Priyanka Nair",
        Location: 112,
      },
      {
        Event: "Breakout 1",
        "Group Number": 3,
        Lead: "Shreya Trivedi",
        Location: 208,
      },
    ],
  };

  function isDelegateTable(tableKey) {
    return tableKey === "bhaiyo-delegates" || tableKey === "behno-delegates";
  }

  function groupKey(g) {
    const ev = (g.Event || "").trim().toLowerCase();
    const num = g["Group Number"] ?? "";
    if (ev && num !== "") {
      return `ev::${ev}::${num}`;
    }
    const lead = (g.Lead || "").trim().toLowerCase();
    const loc = g.Location ?? "";
    return `raw::${ev}::${num}::${lead}::${loc}`;
  }

  function readStorage(tableKey) {
    const storageKey = STORAGE_KEYS[tableKey];
    const fallback = SEED_DATA[tableKey];
    try {
      const raw = global.localStorage.getItem(storageKey);
      if (!raw) {
        global.localStorage.setItem(storageKey, JSON.stringify(fallback));
        return JSON.parse(JSON.stringify(fallback));
      }
      return JSON.parse(raw);
    } catch {
      return JSON.parse(JSON.stringify(fallback));
    }
  }

  function writeStorage(tableKey, items) {
    global.localStorage.setItem(STORAGE_KEYS[tableKey], JSON.stringify(items));
  }

  const adminDb = {
    isDelegateTable,
    groupKey,

    async getRows(tableKey) {
      // TODO: return fetch(API_PATHS[tableKey]).then((r) => r.json());
      void API_PATHS[tableKey];
      return readStorage(tableKey);
    },

    /**
     * Persist the entire table snapshot to the database when the user clicks Save.
     */
    async saveTable(tableKey, rows) {
      // TODO: await fetch(API_PATHS[tableKey], { method: "PUT", headers: { "Content-Type": "application/json" }, body: JSON.stringify(rows) });
      writeStorage(tableKey, rows);
      return JSON.parse(JSON.stringify(rows));
    },

    resetAllDemoData() {
      Object.keys(STORAGE_KEYS).forEach((k) => {
        writeStorage(k, SEED_DATA[k]);
      });
      return {
        "bhaiyo-delegates": JSON.parse(
          JSON.stringify(SEED_DATA["bhaiyo-delegates"])
        ),
        "behno-delegates": JSON.parse(
          JSON.stringify(SEED_DATA["behno-delegates"])
        ),
        "bhaiyo-groups": JSON.parse(
          JSON.stringify(SEED_DATA["bhaiyo-groups"])
        ),
        "behno-groups": JSON.parse(JSON.stringify(SEED_DATA["behno-groups"])),
      };
    },
  };

  global.RKC_ADMIN_DB = adminDb;
})(window);
