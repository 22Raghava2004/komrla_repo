import type { ChartSuggestion, ColumnDef, ShareConfig, SheetRow } from "@/types/sheet";

export interface SeedWorkbook {
  fileName: string;
  shareConfig: ShareConfig;
  tabs: {
    name: string;
    mode: "spares" | "stock" | "reference" | "generic";
    anchorDateCol: string | null;
    columns: ColumnDef[];
    rows: SheetRow[];
    operations: string[];
    suggestions: ChartSuggestion[];
  }[];
}

export const DEFAULT_FACTORY_SHARE: ShareConfig = {
  owner: { name: "Factory Owner (You)", email: "owner@komarla.com" },
  people: [{ name: "Plant Manager", email: "manager@komarla.com", role: "editor" }],
  generalAccess: "restricted",
  linkRole: "viewer",
};

export const SEED_WORKBOOKS: SeedWorkbook[] = [
  {
    fileName: "Spare_Parts_Master.gsheet",
    shareConfig: DEFAULT_FACTORY_SHARE,
    tabs: [
      {
        name: "Rollers",
        mode: "spares",
        anchorDateCol: "fixed",
        operations: ["COST+GST / PROD (MTS) = COST/MTS"],
        columns: [
          { key: "date", label: "DATE", type: "date", width: 96 },
          { key: "material", label: "MATERIAL", type: "char", width: 170 },
          { key: "vendor", label: "VENDOR (AUTO)", type: "char", virtual: true },
          { key: "fixed", label: "FIXED DATE", type: "date", width: 100 },
          { key: "removed", label: "REMOVED DATE", type: "date", width: 108 },
          { key: "fixedToRemoved", label: "FIXED → REMOVED (SPAN)", type: "span", virtual: true },
          { key: "reason", label: "REASON", type: "char", width: 115 },
          { key: "production", label: "PROD (MTS)", type: "num", width: 95 },
          { key: "costGst", label: "COST+GST", type: "num", width: 92 },
          { key: "costMts", label: "COST/MTS", type: "num", width: 85 },
        ],
        rows: [
          { date: "2018-08-06", material: "RK ROLLERS", fixed: "2018-04-22", removed: "2018-06-07", reason: "worn out 1set", production: 3905, costGst: 21562.66, costMts: 5.52 },
          { date: "2018-09-07", material: "RK pellet mill rollers", fixed: "2018-06-07", removed: "2018-07-08", reason: "worn out 1set", production: 3333.3, costGst: 21562.66, costMts: 6.47 },
          { date: "2018-08-22", material: "RK pellet mill rollers", fixed: "2018-07-07", removed: "2018-08-22", reason: "worn out 1set", production: 4100, costGst: 21562.66, costMts: 5.26 },
          { date: "2018-12-02", material: "hindustan rollers", fixed: "2018-10-05", removed: "2018-12-02", reason: "worn out 1set", production: 3454.35, costGst: 21238, costMts: 6.15 },
          { date: "2019-01-05", material: "Hindustan rollers", fixed: "2018-12-02", removed: "2019-01-05", reason: "worn out", production: 3102, costGst: 21238, costMts: 6.85 },
          { date: "2019-06-03", material: "rollers RK", fixed: "2019-04-23", removed: "2019-06-03", reason: "worn out", production: 3757.1, costGst: 21562.66, costMts: 5.74 },
          { date: "2020-08-30", material: "Rk-roller", fixed: "2020-07-27", removed: "2020-08-30", reason: "bearing jamed", production: 1658.15, costGst: 21431, costMts: 12.92 },
          { date: "2023-04-04", material: "RK Rollers", fixed: "2023-03-02", removed: "2023-04-04", reason: "WORN OUT", production: 3905, costGst: 21431, costMts: 5.49 },
          { date: "2023-05-13", material: "RK pellet mill rollers", fixed: "2023-04-04", removed: "2023-05-13", reason: "WORN OUT", production: 4120, costGst: 21431, costMts: 5.2 },
          { date: "2023-06-18", material: "Hindustan rollers", fixed: "2023-05-13", removed: "2023-06-18", reason: "WORN OUT", production: 2950, costGst: 21238, costMts: 7.2 },
          { date: "2023-07-29", material: "RK Rollers", fixed: "2023-06-18", removed: "2023-07-29", reason: "WORN OUT", production: 3880, costGst: 21431, costMts: 5.52 },
          { date: "2023-09-05", material: "hindustan rollers", fixed: "2023-07-29", removed: "2023-09-05", reason: "bearing jamed", production: 2140, costGst: 21238, costMts: 9.92 },
          { date: "2024-01-04", material: "RK Rollers", fixed: "2023-12-02", removed: "2024-01-04", reason: "WORN OUT", production: 4290, costGst: 21431, costMts: 4.99 },
          { date: "2024-02-11", material: "RK Rollers", fixed: "2024-01-04", removed: "2024-02-11", reason: "WORN OUT", production: 4010, costGst: 21562, costMts: 5.38 },
          { date: "2024-03-19", material: "Hindustan rollers", fixed: "2024-02-11", removed: "2024-03-19", reason: "worn out", production: 3180, costGst: 21238, costMts: 6.68 },
        ],
        suggestions: [
          { title: "Fixed → Removed Span", desc: "Lifespan vs MTS", type: "span", x: "fixedToRemoved", y: "production", agg: "sum" },
          { title: "Vendor Cost / MTS", desc: "RK vs Hindustan", type: "bar", x: "vendor", y: "costMts", agg: "avg" },
          { title: "Production Share", desc: "Vendor split", type: "pie", x: "vendor", y: "production", agg: "sum" },
        ],
      },
      {
        name: "Die",
        mode: "spares",
        anchorDateCol: "fixed",
        operations: ["COST+GST / PROD (MTS) = COST/MTS"],
        columns: [
          { key: "date", label: "DATE", type: "date", width: 96 },
          { key: "material", label: "MATERIAL", type: "char", width: 175 },
          { key: "vendor", label: "VENDOR (AUTO)", type: "char", virtual: true },
          { key: "fixed", label: "FIXED DATE", type: "date", width: 98 },
          { key: "removed", label: "REMOVED DATE", type: "date", width: 108 },
          { key: "fixedToRemoved", label: "FIXED → REMOVED (SPAN)", type: "span", virtual: true },
          { key: "reason", label: "REASON", type: "char", width: 110 },
          { key: "production", label: "PROD (MTS)", type: "num", width: 95 },
          { key: "costGst", label: "COST+GST", type: "num", width: 92 },
          { key: "costMts", label: "COST/MTS", type: "num", width: 85 },
        ],
        rows: [
          { date: "2023-03-10", material: "Pellet mill die RK", fixed: "2023-01-12", removed: "2023-03-10", reason: "worn out", production: 9200, costGst: 68500, costMts: 7.45 },
          { date: "2023-05-18", material: "Pellet mill die hindustan", fixed: "2023-03-10", removed: "2023-05-18", reason: "hole blocked", production: 7800, costGst: 64200, costMts: 8.23 },
          { date: "2023-08-02", material: "Pellet mill die RK", fixed: "2023-05-18", removed: "2023-08-02", reason: "worn out", production: 9650, costGst: 68500, costMts: 7.1 },
          { date: "2023-10-15", material: "Pellet mill die hindustan", fixed: "2023-08-02", removed: "2023-10-15", reason: "cracked", production: 6400, costGst: 64200, costMts: 10.03 },
        ],
        suggestions: [
          { title: "Die Span Timeline", desc: "Fixed → Removed", type: "span", x: "fixedToRemoved", y: "production", agg: "sum" },
          { title: "Die Cost / MTS", desc: "RK vs Hindustan", type: "bar", x: "vendor", y: "costMts", agg: "avg" },
          { title: "Die Output Share", desc: "Vendor split", type: "pie", x: "vendor", y: "production", agg: "sum" },
        ],
      },
      {
        name: "Vendor_Contacts (No Report)",
        mode: "reference",
        anchorDateCol: null,
        operations: [],
        columns: [
          { key: "vendor", label: "VENDOR NAME", type: "char", width: 160 },
          { key: "person", label: "CONTACT PERSON", type: "char", width: 150 },
          { key: "phone", label: "PHONE", type: "char", width: 130 },
          { key: "city", label: "CITY", type: "char", width: 110 },
          { key: "active", label: "ACTIVE", type: "boolean", width: 85 },
        ],
        rows: [
          { vendor: "RK Engineering", person: "Rajesh Kumar", phone: "+91 98450 11223", city: "Bengaluru", active: true },
          { vendor: "Hindustan Spares", person: "Vikram Patel", phone: "+91 98801 44556", city: "Tumkur", active: true },
          { vendor: "SKF Bearings", person: "Anil Sharma", phone: "+91 99002 77889", city: "Bengaluru", active: false },
        ],
        suggestions: [],
      },
    ],
  },
  {
    fileName: "Store_Stock_Register.gsheet",
    shareConfig: DEFAULT_FACTORY_SHARE,
    tabs: [
      {
        name: "JAN-2023 (Test Set Headings)",
        mode: "stock",
        anchorDateCol: null,
        operations: ["OPENING + INWARD = TOTAL", "TOTAL - USED = CLOSING", "CLOSING < 5"],
        columns: [
          { key: "c1", label: "COL A", type: "char", width: 65 },
          { key: "c2", label: "COL B", type: "char", width: 215 },
          { key: "c3", label: "COL C", type: "char", width: 70 },
          { key: "c4", label: "COL D", type: "char", width: 85 },
          { key: "c5", label: "COL E", type: "char", width: 80 },
          { key: "c6", label: "COL F", type: "char", width: 80 },
          { key: "c7", label: "COL G", type: "char", width: 80 },
          { key: "c8", label: "COL H", type: "char", width: 85 },
        ],
        rows: [
          { c1: "KOMARLA FEEDS AND FOODS PVT LTD DABASPET", c2: "", c3: "", c4: "", c5: "", c6: "", c7: "", c8: "" },
          { c1: "STORE STOCK JAN-2023", c2: "", c3: "", c4: "", c5: "", c6: "", c7: "", c8: "" },
          { c1: "SL", c2: "MATERIAL NAME", c3: "UOS", c4: "OPENING", c5: "INWARD", c6: "TOTAL", c7: "USED", c8: "CLOSING" },
          { c1: 1, c2: "Pellet mill die RK", c3: "NOS", c4: 0, c5: 0, c6: 0, c7: 0, c8: 0 },
          { c1: 2, c2: "Pellet mill die hindustan", c3: "NOS", c4: 0, c5: 0, c6: 0, c7: 0, c8: 0 },
          { c1: 3, c2: "pellet mill roller", c3: "SET", c4: 5, c5: 0, c6: 5, c7: 1, c8: 4 },
          { c1: 4, c2: "Hammer mill betars", c3: "NOS", c4: 326, c5: 216, c6: 542, c7: 108, c8: 434 },
          { c1: 9, c2: "Hammer mill screen 3MM", c3: "NOS", c4: 11, c5: 0, c6: 11, c7: 2, c8: 9 },
          { c1: 39, c2: "M24*60 ALLEN KEY BULTS", c3: "NOS", c4: 0, c5: 0, c6: 0, c7: 3, c8: -3 },
          { c1: 71, c2: "UCF 208", c3: "NOS", c4: 3, c5: 0, c6: 3, c7: 1, c8: 2 },
          { c1: 136, c2: "GREASE AP-2", c3: "KGS", c4: 441, c5: 0, c6: 441, c7: 80, c8: 361 },
        ],
        suggestions: [],
      },
      {
        name: "JAN-2023 (Clean)",
        mode: "stock",
        anchorDateCol: null,
        operations: ["OPENING + INWARD = TOTAL", "TOTAL - USED = CLOSING", "CLOSING < 5"],
        columns: [
          { key: "sl", label: "SL", type: "num", width: 60 },
          { key: "material", label: "MATERIAL NAME", type: "char", width: 205 },
          { key: "uos", label: "UOS", type: "char", width: 70 },
          { key: "opening", label: "OPENING", type: "num", width: 85 },
          { key: "inward", label: "INWARD", type: "num", width: 80 },
          { key: "total", label: "TOTAL", type: "num", width: 80 },
          { key: "used", label: "USED", type: "num", width: 80 },
          { key: "closing", label: "CLOSING", type: "num", width: 85 },
        ],
        rows: [
          { sl: 1, material: "Pellet mill die RK", uos: "NOS", opening: 0, inward: 0, total: 0, used: 0, closing: 0 },
          { sl: 2, material: "Pellet mill die hindustan", uos: "NOS", opening: 0, inward: 0, total: 0, used: 0, closing: 0 },
          { sl: 3, material: "pellet mill roller", uos: "SET", opening: 5, inward: 0, total: 5, used: 1, closing: 4 },
          { sl: 4, material: "Hammer mill betars", uos: "NOS", opening: 326, inward: 216, total: 542, used: 108, closing: 434 },
          { sl: 9, material: "Hammer mill screen 3MM", uos: "NOS", opening: 11, inward: 0, total: 11, used: 2, closing: 9 },
          { sl: 18, material: "Gear oil 320 make", uos: "LTS", opening: 18, inward: 0, total: 18, used: 0, closing: 18 },
          { sl: 39, material: "M24*60 ALLEN KEY BULTS", uos: "NOS", opening: 0, inward: 0, total: 0, used: 3, closing: -3 },
          { sl: 71, material: "UCF 208", uos: "NOS", opening: 3, inward: 0, total: 3, used: 1, closing: 2 },
          { sl: 136, material: "GREASE AP-2", uos: "KGS", opening: 441, inward: 0, total: 441, used: 80, closing: 361 },
        ],
        suggestions: [
          { title: "Used Stock", desc: "Top consumed items", type: "bar", x: "material", y: "used", agg: "sum" },
          { title: "Closing by Unit", desc: "Share across UOS", type: "pie", x: "uos", y: "closing", agg: "sum" },
          { title: "Total by Unit", desc: "Volume per UOS", type: "bar", x: "uos", y: "total", agg: "sum" },
        ],
      },
    ],
  },
  {
    fileName: "Boiler_Log_2026.gsheet",
    shareConfig: DEFAULT_FACTORY_SHARE,
    tabs: [
      {
        name: "Daily Log",
        mode: "generic",
        anchorDateCol: "date",
        operations: [],
        columns: [
          { key: "date", label: "DATE", type: "date", width: 96 },
          { key: "time", label: "TIME", type: "time", width: 80 },
          { key: "shift", label: "SHIFT", type: "char", width: 90 },
          { key: "machine", label: "MACHINE", type: "char", width: 95 },
          { key: "coal", label: "COAL (KG)", type: "num", width: 95 },
          { key: "steam", label: "STEAM PSI", type: "num", width: 90 },
          { key: "ok", label: "NORMAL", type: "boolean", width: 80 },
        ],
        rows: [
          { date: "2023-05-01", time: "08:30", shift: "Morning", machine: "Boiler 1", coal: 1420, steam: 145, ok: true },
          { date: "2023-05-01", time: "16:15", shift: "Evening", machine: "Boiler 2", coal: 1180, steam: 138, ok: true },
          { date: "2023-05-02", time: "08:45", shift: "Morning", machine: "Boiler 1", coal: 1510, steam: 148, ok: true },
          { date: "2023-05-02", time: "23:10", shift: "Night", machine: "Boiler 2", coal: 980, steam: 132, ok: false },
          { date: "2023-05-03", time: "09:00", shift: "Morning", machine: "Boiler 1", coal: 1490, steam: 150, ok: true },
        ],
        suggestions: [
          { title: "Coal Used by Shift", desc: "Morning vs Evening", type: "bar", x: "shift", y: "coal", agg: "sum" },
          { title: "Steam PSI Trend", desc: "Over daily entries", type: "line", x: "date", y: "steam", agg: "avg" },
          { title: "Coal by Machine", desc: "Boiler 1 vs 2", type: "pie", x: "machine", y: "coal", agg: "sum" },
        ],
      },
    ],
  },
];
