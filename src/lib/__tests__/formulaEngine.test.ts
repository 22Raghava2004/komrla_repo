import { describe, expect, it } from "vitest";
import {
  buildOperationEngine,
  evaluateOperations,
  getUsefulColumns,
  inferColumnTypes,
} from "../formulaEngine";
import type { ColumnDef, SheetRow } from "@/types/sheet";

describe("formulaEngine", () => {
  it("evaluates Target = Expr and Expr = Target and <= alert rules", () => {
    const cols: ColumnDef[] = [
      { key: "opening", label: "OPENING", type: "num" },
      { key: "inward", label: "INWARD", type: "num" },
      { key: "total", label: "TOTAL", type: "num" },
      { key: "used", label: "USED", type: "num" },
      { key: "closing", label: "CLOSING", type: "num" },
    ];
    const rows: SheetRow[] = [
      { opening: "1,000", inward: "200", total: "", used: "150", closing: "" },
      { opening: 3, inward: 0, total: "", used: 1, closing: "" },
      { opening: "", inward: "", total: "", used: "", closing: "" },
    ];
    const res = evaluateOperations(
      cols,
      rows,
      ["TOTAL = OPENING + INWARD", "TOTAL - USED = CLOSING", "CLOSING <= 5"],
      "stock"
    );
    expect(res.rows[0].total).toBe(1200);
    expect(res.rows[0].closing).toBe(1050);
    expect(res.rows[1].closing).toBe(2);
    expect(res.rows[2].closing).toBe("");
    expect([...res.alertRows]).toEqual([1]);
  });

  it("evaluates PROD (MTS) + COST/MTS = poke without eval()", () => {
    const cols: ColumnDef[] = [
      { key: "production", label: "PROD (MTS)", type: "num" },
      { key: "costMts", label: "COST/MTS", type: "num" },
      { key: "poke", label: "poke", type: "num" },
    ];
    const rows: SheetRow[] = [{ production: 3905, costMts: 5.52, poke: "" }];
    const res = evaluateOperations(cols, rows, ["PROD (MTS) +  COST/MTS = poke"], "spares");
    expect(res.rows[0].poke).toBe(3910.52);

    const eng = buildOperationEngine(cols);
    expect(eng.parseRule("C = A + B").ok).toBe(true);
    expect(eng.parseRule("= A * 10%", 2).ok).toBe(true);
    expect(eng.parseRule("poke = PROD (MTS) +").ok).toBe(false);
  });

  it("infers all 5 data types and filters useful columns", () => {
    const rawCols: ColumnDef[] = [
      { key: "d", label: "DATE", type: "char" },
      { key: "t", label: "TIME", type: "char" },
      { key: "m", label: "MATERIAL", type: "char" },
      { key: "p", label: "PHONE", type: "char" },
      { key: "n", label: "QTY", type: "char" },
      { key: "b", label: "ACTIVE", type: "char" },
    ];
    const rows: SheetRow[] = [
      { d: "2024-01-04", t: "08:30", m: "RK", p: "9845011223", n: "42", b: true },
      { d: "2024-01-05", t: "14:15", m: "RK", p: "9880144556", n: "18", b: false },
    ];
    const typed = inferColumnTypes(rawCols, rows);
    expect(typed.map((c) => c.type)).toEqual(["date", "time", "char", "num", "num", "boolean"]);

    const { xUseful, yUseful } = getUsefulColumns(typed, rows);
    expect(xUseful.some((c) => c.key === "m")).toBe(true);
    expect(xUseful.some((c) => c.key === "p")).toBe(false);
    expect(yUseful.some((c) => c.key === "n")).toBe(true);
  });
});
