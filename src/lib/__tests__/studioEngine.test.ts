import { describe, expect, it } from "vitest";
import {
  applyLayoutToTab,
  autoCollideSimilarValues,
  computeColumnStats,
  doesRowMatchMark,
  evaluateCriticalCells,
  excelSerialToIsoDate,
  getAvailableYears,
  getUniqueValueCounts,
  normalizeBannerMatrix,
  normalizeExistingDateCols,
  promoteRowToHeaders,
  toIsoDateStr,
} from "../studioEngine";
import type { ColumnDef, SheetRow } from "@/types/sheet";

describe("studioEngine", () => {
  it("parses ISO and DD/MM/YYYY dates reliably", () => {
    expect(toIsoDateStr("2024-03-19")).toBe("2024-03-19");
    expect(toIsoDateStr("19/03/2024")).toBe("2024-03-19");
    expect(toIsoDateStr("5-8-23 14:30")).toBe("2023-08-05");
    expect(toIsoDateStr("invalid")).toBeNull();
    expect(excelSerialToIsoDate(45717)).toBe("2025-03-01");

    const fixed = normalizeExistingDateCols(
      [
        { key: "fixed", label: "FIXED DATE", type: "num" },
        { key: "cost", label: "COST+GST", type: "num" },
      ],
      [{ fixed: 45717, cost: 9623.5 }]
    );
    expect(fixed.columns[0].type).toBe("date");
    expect(fixed.rows[0].fixed).toBe("2025-03-01");
    expect(fixed.columns[1].type).toBe("num");
  });

  it("normalizes banner title rows above table headers on import", () => {
    const matrix = [
      ["KOMARLA FEEDS & FOODS - SPARE PARTS LEDGER", "", "", ""],
      ["Generated FY 2023-24", "", "", ""],
      ["DATE", "MATERIAL", "COST+GST", "PROD (MTS)"],
      ["12/05/2023", "RK Rollers", "12,500", "450"],
      ["18/06/2024", "Die Set", "8,000", "510"],
    ];
    const { columns, rows } = normalizeBannerMatrix(matrix);
    expect(columns.map((c) => c.label)).toEqual([
      "DATE",
      "MATERIAL",
      "COST+GST",
      "PROD (MTS)",
    ]);
    expect(columns.map((c) => c.type)).toEqual(["date", "char", "num", "num"]);
    expect(rows).toHaveLength(2);
    expect(rows[0].cost_gst).toBe(12500);
  });

  it("computes Full and Year-wise stats with exact 1-based Min/Max row numbers", () => {
    const cols: ColumnDef[] = [
      { key: "date", label: "DATE", type: "date" },
      { key: "material", label: "MATERIAL", type: "char" },
      { key: "cost", label: "COST+GST", type: "num" },
    ];
    const rows: SheetRow[] = [
      { date: "2023-04-01", material: "RK Rollers", cost: 4000 },
      { date: "2023-09-10", material: "RK Rollers", cost: 9000 },
      { date: "2024-01-15", material: "Die", cost: 2500 },
    ];

    expect(getAvailableYears(cols, rows)).toEqual(["2023", "2024"]);

    const full = computeColumnStats(rows, cols, "cost", "full", "all");
    expect(full).not.toBeNull();
    expect(full?.total).toBe(15500);
    expect(full?.min).toBe(2500);
    expect(full?.minRow).toBe(3);
    expect(full?.max).toBe(9000);
    expect(full?.maxRow).toBe(2);

    const y2023 = computeColumnStats(rows, cols, "cost", "year", "2023");
    expect(y2023?.total).toBe(13000);
    expect(y2023?.minRow).toBe(1);
    expect(y2023?.maxRow).toBe(2);
  });

  it("detects both critical stock (< CRITICAL STOCK) and card threshold alerts (> COST)", () => {
    const cols: ColumnDef[] = [
      { key: "material", label: "MATERIAL", type: "char" },
      { key: "closing", label: "CLOSING", type: "num" },
      { key: "crit", label: "CRITICAL STOCK", type: "num" },
      { key: "cost", label: "COST+GST", type: "num" },
    ];
    const rows: SheetRow[] = [
      { material: "Beaters", closing: 2, crit: 5, cost: 3000 },
      { material: "Die 4mm", closing: 8, crit: 5, cost: 12000 },
    ];

    const res = evaluateCriticalCells({
      columns: cols,
      rows,
      dropCards: [
        {
          id: "c1",
          colKey: "cost",
          configuring: false,
          scope: "full",
          year: "all",
          selectedMetrics: ["total", "min", "max", "avg"],
          critEnabled: true,
          critOp: ">",
          critMode: "fixed",
          critColKey: "",
          critThreshold: 10000,
        },
      ],
    });

    expect(res.criticalColKeys.has("closing")).toBe(true);
    expect(res.criticalColKeys.has("cost")).toBe(true);
    expect(res.criticalRows.has(0)).toBe(true);
    expect(res.criticalRows.has(1)).toBe(true);
    expect(res.buyItems).toHaveLength(2);
    expect(res.buyItems[0].orderQty).toBe(3);
  });

  it("auto-collides similar spelling variants and supports All marking", () => {
    const cols: ColumnDef[] = [{ key: "mat", label: "MATERIAL", type: "char" }];
    const rows: SheetRow[] = [
      { mat: "RK Rollers" },
      { mat: "rk-roller" },
      { mat: "RK  Rollers" },
      { mat: "Die Set" },
    ];

    const collided = autoCollideSimilarValues(rows, "mat");
    expect(collided.mergedCount).toBeGreaterThan(0);

    const uniq = getUniqueValueCounts(collided.rows, cols, "mat", "full", "all");
    expect(uniq[0][0]).toBe("RK Rollers");
    expect(uniq[0][1]).toBe(3);

    expect(
      doesRowMatchMark(collided.rows[3], cols, {
        colKey: "mat",
        matchVal: "__ALL__",
        scope: "full",
        year: "all",
        cardLabel: "MATERIAL",
      })
    ).toBe(true);
  });

  it("supports tied minRows/maxRows and column-reference critical alerts", () => {
    const cols: ColumnDef[] = [
      { key: "item", label: "MATERIAL", type: "char" },
      { key: "closing", label: "CLOSING", type: "num" },
      { key: "minlvl", label: "REORDER LEVEL", type: "num" },
    ];
    const rows: SheetRow[] = [
      { item: "Roller A", closing: 2, minlvl: 5 },
      { item: "Roller B", closing: 2, minlvl: 1 },
      { item: "Die C", closing: 9, minlvl: 5 },
    ];

    const st = computeColumnStats(rows, cols, "closing", "full", "all");
    expect(st?.minRows).toEqual([1, 2]);
    expect(st?.maxRows).toEqual([3]);

    const res = evaluateCriticalCells({
      columns: cols,
      rows,
      dropCards: [
        {
          id: "c_col",
          colKey: "closing",
          configuring: false,
          scope: "full",
          year: "all",
          selectedMetrics: ["critical"],
          critEnabled: true,
          critOp: "<",
          critMode: "col",
          critColKey: "minlvl",
          critThreshold: 0,
        },
      ],
    });
    expect(res.cardHitMap.get("c_col")).toBe(1);
    expect(res.criticalRows.has(0)).toBe(true);
    expect(res.criticalRows.has(1)).toBe(false);
  });

  it("prefers text header rows over wider data rows and detects headerless imports", () => {
    // Real header has 4 cols while a data row has an extra 5th remark cell
    const withExtraRemark = [
      ["DATE", "MATERIAL", "COST+GST", "PROD (MTS)"],
      ["12/05/2023", "RK Rollers", "12,500", "450", "urgent note"],
      ["18/06/2024", "Die Set", "8,000", "510"],
    ];
    const parsedA = normalizeBannerMatrix(withExtraRemark);
    expect(parsedA.columns.slice(0, 4).map((c) => c.label)).toEqual([
      "DATE",
      "MATERIAL",
      "COST+GST",
      "PROD (MTS)",
    ]);
    expect(parsedA.rows).toHaveLength(2);

    // Headerless export where row 0 is already a data row
    const headerless = [
      ["12/05/2023", "RK Rollers", "12,500", "450"],
      ["18/06/2024", "Die Set", "8,000", "510"],
    ];
    const parsedB = normalizeBannerMatrix(headerless);
    expect(parsedB.columns.map((c) => c.label)).toEqual(["COL A", "COL B", "COL C", "COL D"]);
    expect(parsedB.rows).toHaveLength(2);
    expect(parsedB.columns[0].type).toBe("date");
    expect(parsedB.rows[0][parsedB.columns[0].key]).toBe("12/05/2023");
    expect(parsedB.rows[0][parsedB.columns[2].key]).toBe(12500);
  });

  it("restores mistaken header row as Row 1 when applying a saved layout or promoting rows", () => {
    const wrongCols: ColumnDef[] = [
      { key: "col_0", label: "12/05/2023", type: "char" },
      { key: "col_1", label: "RK Rollers", type: "char" },
      { key: "col_2", label: "12500", type: "char" },
    ];
    const wrongRows: SheetRow[] = [
      { col_0: "18/06/2024", col_1: "Die Set", col_2: 8000 },
    ];
    const targetLayout: ColumnDef[] = [
      { key: "date", label: "DATE", type: "date" },
      { key: "material", label: "MATERIAL", type: "char" },
      { key: "cost", label: "COST+GST", type: "num" },
    ];
    const fixed = applyLayoutToTab({
      currentColumns: wrongCols,
      currentRows: wrongRows,
      layoutColumns: targetLayout,
      restoreCurrentHeadersAsFirstRow: true,
    });
    expect(fixed.columns.map((c) => c.label)).toEqual(["DATE", "MATERIAL", "COST+GST"]);
    expect(fixed.rows).toHaveLength(2);
    expect(fixed.rows[0]).toEqual({ date: "2023-05-12", material: "RK Rollers", cost: 12500 });
    expect(fixed.rows[1]).toEqual({ date: "2024-06-18", material: "Die Set", cost: 8000 });

    const promoted = promoteRowToHeaders(
      [
        { key: "c0", label: "Banner Title", type: "char" },
        { key: "c1", label: "COL B", type: "char" },
      ],
      [
        { c0: "DATE", c1: "ITEM" },
        { c0: "2024-01-01", c1: "Bearing" },
      ],
      0
    );
    expect(promoted.columns.map((c) => c.label)).toEqual(["DATE", "ITEM"]);
    expect(promoted.rows).toHaveLength(1);
    expect(promoted.rows[0].item).toBe("Bearing");
  });
});
