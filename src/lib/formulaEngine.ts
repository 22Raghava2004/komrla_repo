import type { ColumnDataType, ColumnDef, SheetRow } from "@/types/sheet";

export function colIdxToLetters(idx: number): string {
  let n = idx;
  let s = "";
  while (n >= 0) {
    s = String.fromCharCode(65 + (n % 26)) + s;
    n = Math.floor(n / 26) - 1;
  }
  return s || "A";
}

export function normVendor(mat: unknown): string {
  const s = String(mat || "").toLowerCase();
  if (s.includes("rk")) return "RK";
  if (s.includes("hindustan")) return "Hindustan";
  return s.trim() ? String(mat).trim().split(/\s+/)[0] : "Other";
}

export function parseSheetNum(raw: unknown): { blank: boolean; num: number } {
  if (raw === "" || raw === null || raw === undefined) return { blank: true, num: 0 };
  if (typeof raw === "boolean") return { blank: false, num: raw ? 1 : 0 };
  const cleaned = String(raw).trim().replace(/[,₹$]/g, "");
  if (!cleaned) return { blank: true, num: 0 };
  const n = Number(cleaned);
  return Number.isFinite(n) ? { blank: false, num: n } : { blank: true, num: 0 };
}

export function getVisibleColumns(columns: ColumnDef[]): ColumnDef[] {
  return columns.filter((c) => !c.virtual);
}

type CompiledEval = {
  ok: true;
  refs: ColumnDef[];
  evalRow: (row: SheetRow, requireAllNonBlank?: boolean) => { skip: boolean; val: number | null };
};

type CompileResult = CompiledEval | { ok: false; error: string };

export type ParsedRule =
  | {
      ok: true;
      kind: "assign";
      targetCol: ColumnDef;
      compiled: CompiledEval;
      normalized: string;
    }
  | {
      ok: true;
      kind: "cmp";
      op: "<" | "<=" | ">" | ">=";
      lc: CompiledEval;
      rc: CompiledEval;
      normalized: string;
    }
  | { ok: false; error: string };

type Token =
  | { t: "ref"; idx: number }
  | { t: "op"; v: string }
  | { t: "num"; v: number };

export function buildOperationEngine(columns: ColumnDef[]) {
  const visCols = getVisibleColumns(columns);
  const escapeRx = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const lettersToIdx = (str: string) => {
    let idx = 0;
    for (const ch of str.toLowerCase()) idx = idx * 26 + (ch.charCodeAt(0) - 96);
    return idx - 1;
  };

  const findTargetCol = (token: string): ColumnDef | null => {
    const clean = token.trim().toLowerCase();
    if (!clean) return null;
    const byLabelOrKey =
      visCols.find(
        (c) =>
          (c.label || "").trim().toLowerCase() === clean ||
          (c.key || "").toLowerCase() === clean
      ) ||
      columns.find(
        (c) =>
          (c.label || "").trim().toLowerCase() === clean ||
          (c.key || "").toLowerCase() === clean
      );
    if (byLabelOrKey) return byLabelOrKey;
    const colNumMatch = clean.match(/^col\s*(\d+)$/);
    if (colNumMatch) return visCols[Number(colNumMatch[1]) - 1] || null;
    const colLetMatch = clean.match(/^col\s*([a-z]{1,2})$/);
    if (colLetMatch) return visCols[lettersToIdx(colLetMatch[1])] || null;
    const bareLetMatch = clean.match(/^([a-z]{1,2})$/);
    if (bareLetMatch) return visCols[lettersToIdx(bareLetMatch[1])] || null;
    return null;
  };

  const sortedCols = [...visCols, ...columns.filter((c) => !visCols.includes(c))]
    .filter((c) => (c.label || "").trim().length > 0)
    .sort((a, b) => (b.label || "").trim().length - (a.label || "").trim().length);

  const compileExpr = (expr: string): CompileResult => {
    let tpl = " " + String(expr || "").trim() + " ";
    if (!tpl.trim()) return { ok: false, error: "Expression cannot be empty." };
    const refs: ColumnDef[] = [];
    const addRef = (col: ColumnDef) => {
      const idx = refs.length;
      refs.push(col);
      return ` \u0001${idx}\u0002 `;
    };

    for (const c of sortedCols) {
      const lbl = (c.label || "").trim();
      const esc = escapeRx(lbl);
      const rx = /^[a-z0-9_]+$/i.test(lbl) ? new RegExp(`\\b${esc}\\b`, "gi") : new RegExp(esc, "gi");
      tpl = tpl.replace(rx, () => addRef(c));
    }

    let missingRef: string | null = null;
    tpl = tpl.replace(/\bcol\s*(\d+)\b/gi, (m, num) => {
      const c = visCols[Number(num) - 1];
      if (!c) {
        missingRef = m.trim();
        return m;
      }
      return addRef(c);
    });
    tpl = tpl.replace(/\bcol\s*([a-z]{1,2})\b/gi, (m, ch) => {
      const c = visCols[lettersToIdx(ch)];
      if (!c) {
        missingRef = m.trim();
        return m;
      }
      return addRef(c);
    });
    if (missingRef) return { ok: false, error: `Column "${missingRef}" does not exist.` };

    tpl = tpl.replace(/\b([a-z]{1,2})\b/gi, (m, ch) => {
      const idx = lettersToIdx(ch);
      const c = visCols[idx];
      if (!c) {
        missingRef = ch.toUpperCase();
        return m;
      }
      return addRef(c);
    });
    if (missingRef) return { ok: false, error: `Column "${missingRef}" does not exist in this sheet.` };

    tpl = tpl.replace(/(\d+(?:\.\d+)?)\s*%/g, "($1*0.01)").replace(/\)\s*%/g, ")*0.01");

    const tokens: Token[] = [];
    let ti = 0;
    while (ti < tpl.length) {
      const ch = tpl[ti];
      if (/\s/.test(ch)) {
        ti++;
        continue;
      }
      if (ch === "\u0001") {
        const end = tpl.indexOf("\u0002", ti + 1);
        if (end === -1) return { ok: false, error: "Invalid column reference." };
        tokens.push({ t: "ref", idx: Number(tpl.slice(ti + 1, end)) });
        ti = end + 1;
        continue;
      }
      if ("+-*/()".includes(ch)) {
        tokens.push({ t: "op", v: ch });
        ti++;
        continue;
      }
      const numMatch = tpl.slice(ti).match(/^(?:\d+(?:\.\d*)?|\.\d+)/);
      if (numMatch) {
        tokens.push({ t: "num", v: Number(numMatch[0]) });
        ti += numMatch[0].length;
        continue;
      }
      const bad = tpl.slice(ti).match(/^[^\s\u0001+\-*/()]+/)?.[0] || ch;
      return { ok: false, error: `Unknown column or symbol: "${bad}".` };
    }

    let pos = 0;
    const peek = () => tokens[pos] || null;
    const consume = () => tokens[pos++] || null;

    const parseFactor = (): ((vals: number[]) => number) => {
      const tok = peek();
      if (!tok) throw new Error("Expected a value or column.");
      if (tok.t === "op" && (tok.v === "+" || tok.v === "-")) {
        consume();
        const inner = parseFactor();
        return tok.v === "-" ? (vals) => -inner(vals) : inner;
      }
      if (tok.t === "op" && tok.v === "(") {
        consume();
        const inner = parseExpr();
        const close = peek();
        if (!close || close.t !== "op" || close.v !== ")") {
          throw new Error("Unmatched parenthesis ')'.");
        }
        consume();
        return inner;
      }
      if (tok.t === "num") {
        consume();
        const numVal = tok.v;
        return () => numVal;
      }
      if (tok.t === "ref") {
        consume();
        const refIdx = tok.idx;
        return (vals) => vals[refIdx];
      }
      throw new Error(`Unexpected "${tok.v}".`);
    };

    const parseTerm = (): ((vals: number[]) => number) => {
      let left = parseFactor();
      while (true) {
        const cur = peek();
        if (!cur || cur.t !== "op" || (cur.v !== "*" && cur.v !== "/")) break;
        const opTok = consume() as { t: "op"; v: string };
        const right = parseFactor();
        const prevLeft = left;
        left =
          opTok.v === "*"
            ? (vals) => prevLeft(vals) * right(vals)
            : (vals) => {
                const d = right(vals);
                return d === 0 ? NaN : prevLeft(vals) / d;
              };
      }
      return left;
    };

    const parseExpr = (): ((vals: number[]) => number) => {
      let left = parseTerm();
      while (true) {
        const cur = peek();
        if (!cur || cur.t !== "op" || (cur.v !== "+" && cur.v !== "-")) break;
        const opTok = consume() as { t: "op"; v: string };
        const right = parseTerm();
        const prevLeft = left;
        left =
          opTok.v === "+"
            ? (vals) => prevLeft(vals) + right(vals)
            : (vals) => prevLeft(vals) - right(vals);
      }
      return left;
    };

    let fn: (vals: number[]) => number;
    try {
      fn = parseExpr();
      if (pos < tokens.length) {
        const nextTok = tokens[pos];
        const label = nextTok.t === "ref" ? "column" : String(nextTok.v);
        throw new Error(`Missing operator before "${label}".`);
      }
    } catch (err) {
      return {
        ok: false,
        error: `Invalid math syntax: ${err instanceof Error ? err.message : "check expression"}`,
      };
    }

    return {
      ok: true,
      refs,
      evalRow: (row: SheetRow, requireAllNonBlank = false) => {
        let anyNonBlank = false;
        let allNonBlank = true;
        const vals = refs.map((col) => {
          const p = parseSheetNum(row[col.key]);
          if (p.blank) allNonBlank = false;
          else anyNonBlank = true;
          return p.num;
        });
        if (refs.length > 0 && !anyNonBlank) return { skip: true, val: null };
        if (requireAllNonBlank && refs.length > 0 && !allNonBlank) return { skip: true, val: null };
        try {
          const res = fn(vals);
          return typeof res === "number" && Number.isFinite(res)
            ? { skip: false, val: Math.round(res * 100) / 100 }
            : { skip: false, val: null };
        } catch {
          return { skip: false, val: null };
        }
      },
    };
  };

  const parseRule = (rawRule: string, activeColIdx: number | null = null): ParsedRule => {
    const rule = String(rawRule || "").trim();
    if (!rule) return { ok: false, error: "Enter a rule first." };

    const cmpMatch = rule.match(/^(.*?)\s*(<=|>=|<|>)\s*(.*)$/);
    if (cmpMatch && !rule.startsWith("=")) {
      const [, lhs, op, rhs] = cmpMatch;
      const lc = compileExpr(lhs);
      if (!lc.ok) return lc;
      const rc = compileExpr(rhs);
      if (!rc.ok) return rc;
      return { ok: true, kind: "cmp", op: op as "<" | "<=" | ">" | ">=", lc, rc, normalized: rule };
    }

    if (!rule.includes("=")) {
      return { ok: false, error: "Include = (e.g. C = A + B or A + B = C) or < > <= >=" };
    }

    let targetCol: ColumnDef | null = null;
    let expr = "";
    let normalized = rule;

    if (rule.startsWith("=")) {
      const fallbackCol = visCols[activeColIdx ?? 0];
      if (!fallbackCol) return { ok: false, error: "Select a target column first." };
      targetCol = fallbackCol;
      expr = rule.slice(1).trim();
      normalized = `${fallbackCol.label || colIdxToLetters(visCols.indexOf(fallbackCol))} = ${expr}`;
    } else {
      const eqIdx = rule.indexOf("=");
      const lhs = rule.slice(0, eqIdx).trim();
      const rhs = rule.slice(eqIdx + 1).trim();
      const lhsCol = findTargetCol(lhs);
      const rhsCol = findTargetCol(rhs);

      if (rhsCol && !lhsCol) {
        targetCol = rhsCol;
        expr = lhs;
      } else if (lhsCol && !rhsCol) {
        targetCol = lhsCol;
        expr = rhs;
      } else if (lhsCol && rhsCol) {
        targetCol = lhsCol;
        expr = rhs;
      } else {
        return {
          ok: false,
          error: "Target column not found. Use column name, A/B/C, or Col 1/2/3.",
        };
      }
    }

    const compiled = compileExpr(expr);
    if (!compiled.ok) return compiled;
    return { ok: true, kind: "assign", targetCol, compiled, normalized };
  };

  return { parseRule };
}

export function evaluateOperations(
  columns: ColumnDef[],
  rows: SheetRow[],
  operations: string[],
  mode: string
): { rows: SheetRow[]; alertRows: Set<number> } {
  const alertRows = new Set<number>();
  const engine = buildOperationEngine(columns);
  const parsedOps = (operations || [])
    .map((rule) => engine.parseRule(rule))
    .filter((p): p is Extract<ParsedRule, { ok: true }> => p.ok);

  const nextRows = rows.map((orig, idx) => {
    const row = { ...orig };
    if (mode === "spares") row.vendor = normVendor(row.material);

    for (const p of parsedOps) {
      if (p.kind === "assign") {
        const res = p.compiled.evalRow(row, false);
        if (!res.skip && res.val !== null) row[p.targetCol.key] = res.val;
      } else if (p.kind === "cmp") {
        const l = p.lc.evalRow(row, true);
        const r = p.rc.evalRow(row, true);
        if (!l.skip && !r.skip && l.val !== null && r.val !== null) {
          const hit =
            (p.op === "<" && l.val < r.val) ||
            (p.op === "<=" && l.val <= r.val) ||
            (p.op === ">" && l.val > r.val) ||
            (p.op === ">=" && l.val >= r.val);
          if (hit) alertRows.add(idx);
        }
      }
    }
    return row;
  });

  return { rows: nextRows, alertRows };
}

export function inferColumnTypes(columns: ColumnDef[], rows: SheetRow[]): ColumnDef[] {
  return columns.map((col) => {
    if (col.virtual) return col;
    const vals = rows.map((r) => r[col.key]).filter((v) => v !== "" && v !== undefined && v !== null);
    if (!vals.length) return { ...col, type: "char" as ColumnDataType };
    const allBool = vals.every(
      (v) =>
        typeof v === "boolean" ||
        ["true", "false", "yes", "no"].includes(String(v).toLowerCase())
    );
    const allDate = vals.every(
      (v) =>
        /^\d{4}-\d{2}-\d{2}$/.test(String(v)) ||
        /^\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$/.test(String(v))
    );
    const allTime = vals.every((v) => /^\d{1,2}:\d{2}(\s?[APap][Mm])?$/.test(String(v)));
    const allNum = vals.every((v) => {
      const cleaned = String(v).trim().replace(/[,₹$]/g, "");
      return cleaned !== "" && !isNaN(Number(cleaned));
    });
    let type: ColumnDataType = "char";
    if (allBool) type = "boolean";
    else if (allDate) type = "date";
    else if (allTime) type = "time";
    else if (allNum) type = "num";
    return { ...col, type };
  });
}

export function getUsefulColumns(columns: ColumnDef[], rows: SheetRow[]) {
  const xUseful = columns.filter((c) => {
    if (c.type === "span" || c.type === "date" || c.type === "time" || c.type === "boolean") return true;
    if (c.type === "char") {
      const vals = rows.map((r) => String(r[c.key] ?? "").trim()).filter(Boolean);
      const uniq = new Set(vals);
      return vals.length > 0 && uniq.size <= 25 && !c.label.toLowerCase().includes("phone");
    }
    return false;
  });
  const yUseful = columns.filter((c) => c.type === "num");
  return { xUseful, yUseful };
}

export function hasReportableData(columns: ColumnDef[], rows: SheetRow[]): boolean {
  const { xUseful, yUseful } = getUsefulColumns(columns, rows);
  const hasNum = rows.some((r) =>
    yUseful.some((c) => r[c.key] !== "" && !isNaN(Number(String(r[c.key]).replace(/,/g, ""))))
  );
  return xUseful.length > 0 && yUseful.length > 0 && hasNum;
}
