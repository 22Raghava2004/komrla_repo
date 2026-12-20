import { GoogleGenAI, Type } from "@google/genai";
import { prisma } from "@/lib/prisma";
import { getUsefulColumns } from "@/lib/formulaEngine";
import type { ChartSuggestion, ChatProposedAction, ColumnDef, SheetRow } from "@/types/sheet";

export async function getEffectiveGeminiKey(userId?: string | null): Promise<string | null> {
  if (userId) {
    const user = await prisma.user.findUnique({ where: { id: userId } });
    if (user?.clientGeminiApiKey) return user.clientGeminiApiKey;
  }
  return process.env.GEMINI_API_KEY || null;
}

export async function analyzeSheetWithGemini(params: {
  userId?: string | null;
  sheetName: string;
  columns: ColumnDef[];
  rows: SheetRow[];
}): Promise<{ source: "gemini" | "heuristic"; suggestions: ChartSuggestion[]; note: string }> {
  const { xUseful, yUseful } = getUsefulColumns(params.columns, params.rows);
  const apiKey = await getEffectiveGeminiKey(params.userId);

  if (!apiKey || !xUseful.length || !yUseful.length) {
    const fallback: ChartSuggestion[] = [];
    if (xUseful[0] && yUseful[0]) {
      fallback.push({
        title: `${yUseful[0].label} by ${xUseful[0].label}`,
        desc: "Useful schema match",
        type: xUseful[0].type === "span" ? "span" : xUseful[0].type === "date" ? "line" : "bar",
        x: xUseful[0].key,
        y: yUseful[0].key,
        agg: "sum",
      });
    }
    return {
      source: "heuristic",
      suggestions: fallback,
      note: apiKey ? "Local schema match" : "Using local schema analyzer (add Gemini key in Settings for AI discovery)",
    };
  }

  try {
    const ai = new GoogleGenAI({ apiKey });
    const schemaSummary = params.columns.map((c) => ({ key: c.key, label: c.label, type: c.type }));
    const sampleRows = params.rows.slice(0, 3);
    const response = await ai.models.generateContent({
      model: "gemini-3-flash-preview",
      contents: `You are analyzing factory sheet "${params.sheetName}".
Columns & types: ${JSON.stringify(schemaSummary)}
3 Sample rows: ${JSON.stringify(sampleRows)}
Suggest up to 3 meaningful chart combinations using ONLY existing column keys. If this is a reference/contact sheet with no metrics, return an empty array.`,
      config: {
        responseMimeType: "application/json",
        responseJsonSchema: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              title: { type: Type.STRING },
              desc: { type: Type.STRING },
              type: { type: Type.STRING, enum: ["span", "bar", "line", "pie"] },
              x: { type: Type.STRING },
              y: { type: Type.STRING },
              agg: { type: Type.STRING, enum: ["sum", "avg", "count"] },
            },
            required: ["title", "desc", "type", "x", "y", "agg"],
          },
        },
      },
    });
    const parsed = JSON.parse(response.text || "[]") as ChartSuggestion[];
    return { source: "gemini", suggestions: parsed, note: "Gemini schema analysis ready" };
  } catch {
    return { source: "heuristic", suggestions: [], note: "Fallback local schema analysis" };
  }
}

export async function interpretChatWithGemini(params: {
  userId?: string | null;
  prompt: string;
  sheetName: string;
  mode: string;
  columns: ColumnDef[];
  rows: SheetRow[];
}): Promise<{ source: "gemini" | "local"; action: ChatProposedAction }> {
  const lower = params.prompt.toLowerCase();
  const apiKey = await getEffectiveGeminiKey(params.userId);

  if (apiKey) {
    try {
      const ai = new GoogleGenAI({ apiKey });
      const colSummary = params.columns
        .filter((c) => !c.virtual)
        .map((c) => ({ key: c.key, label: c.label, type: c.type }));

      const response = await ai.models.generateContent({
        model: "gemini-3-flash-preview",
        contents: `You are Komarla LiveOps Sheet Copilot for factory sheet "${params.sheetName}" (mode: ${params.mode}).
Columns: ${JSON.stringify(colSummary)}
First 5 rows: ${JSON.stringify(params.rows.slice(0, 5))}
User command: "${params.prompt}"

Choose the best action kind:
- "insert_rows_at": when user wants to import/paste/add rows from text/CSV (optionally specify 0-based rowIndex; omit to append). Return JSON rows in rowsJsonString as a JSON array of objects keyed by column keys.
- "update_stock": when user says "@item used N" or "@item inward N".
- "apply_formula": when user asks for a column calculation rule.
- "create_chart": when user asks for a graph/report/chart.
- "open_filter": when user asks to filter or highlight a column.
- "rollover_month": when user asks to create next month's stock sheet from closing balances.
- "message": otherwise.`,
        config: {
          responseMimeType: "application/json",
          responseJsonSchema: {
            type: Type.OBJECT,
            properties: {
              kind: {
                type: Type.STRING,
                enum: [
                  "insert_rows_at",
                  "update_stock",
                  "apply_formula",
                  "create_chart",
                  "open_filter",
                  "rollover_month",
                  "message",
                ],
              },
              summary: { type: Type.STRING },
              rowIndex: { type: Type.INTEGER },
              rowsJsonString: { type: Type.STRING },
              colKey: { type: Type.STRING },
              valueNumber: { type: Type.NUMBER },
              formula: { type: Type.STRING },
            },
            required: ["kind", "summary"],
          },
        },
      });

      const raw = JSON.parse(response.text || "{}") as {
        kind: ChatProposedAction["kind"];
        summary: string;
        rowIndex?: number;
        rowsJsonString?: string;
        colKey?: string;
        valueNumber?: number;
        formula?: string;
      };

      let parsedRows: SheetRow[] | undefined;
      if (raw.rowsJsonString) {
        try {
          parsedRows = JSON.parse(raw.rowsJsonString) as SheetRow[];
        } catch {
          parsedRows = undefined;
        }
      }

      return {
        source: "gemini",
        action: {
          kind: raw.kind,
          summary: raw.summary,
          rowIndex: raw.rowIndex,
          rows: parsedRows,
          colKey: raw.colKey,
          value: raw.valueNumber,
          formula: raw.formula,
        },
      };
    } catch {
      // Fall through cleanly
    }
  }

  if (lower.includes("rollover") || lower.includes("next month")) {
    return {
      source: "local",
      action: {
        kind: "rollover_month",
        summary: "Create next month stock tab carrying CLOSING balances into OPENING",
      },
    };
  }

  if (lower.includes("filter") || lower.includes("highlight")) {
    const matched = params.columns.find(
      (c) =>
        !c.virtual &&
        (lower.includes(c.key.toLowerCase()) || lower.includes(c.label.toLowerCase().split(" ")[0]))
    );
    if (matched) {
      return {
        source: "local",
        action: {
          kind: "open_filter",
          colKey: matched.key,
          summary: `Open Smart Filter for column "${matched.label}"`,
        },
      };
    }
  }

  if (lower.includes("report") || lower.includes("chart") || lower.includes("graph") || lower.includes("plot")) {
    return {
      source: "local",
      action: {
        kind: "create_chart",
        summary: `Generate report from prompt: "${params.prompt}"`,
      },
    };
  }

  const numMatch = params.prompt.match(/(\d+(?:\.\d+)?)/);
  const qty = numMatch ? Number(numMatch[1]) : 0;

  if (params.mode === "stock" && (lower.includes("used") || lower.includes("inward")) && qty > 0) {
    const matCol = params.columns.find((c) => c.label.toLowerCase().includes("material"))?.key || "material";
    const rowIdx = Math.max(
      0,
      params.rows.findIndex((r) => {
        const name = String(r[matCol] || r.c2 || "").toLowerCase();
        return name && lower.includes(name.slice(0, 8));
      })
    );
    const isInward = lower.includes("inward");
    const targetCol = isInward
      ? params.columns.find((c) => c.label.toLowerCase().includes("inward"))?.key || "inward"
      : params.columns.find((c) => c.label.toLowerCase().includes("used"))?.key || "used";
    const current = Number(params.rows[rowIdx]?.[targetCol]) || 0;
    const itemName = String(params.rows[rowIdx]?.[matCol] || params.rows[rowIdx]?.c2 || "Item");
    return {
      source: "local",
      action: {
        kind: "update_stock",
        rowIndex: rowIdx,
        colKey: targetCol,
        value: current + qty,
        summary: `Update "${itemName}": ${targetCol.toUpperCase()} ${current} → ${current + qty} (+${qty})`,
      },
    };
  }

  if (params.prompt.includes("\n") || (params.prompt.includes(",") && lower.includes("insert"))) {
    const lines = params.prompt
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter((l) => l && !l.toLowerCase().startsWith("insert"));
    const visCols = params.columns.filter((c) => !c.virtual);
    const rowIdxMatch = lower.match(/row\s+(\d+)/);
    const insertAt = rowIdxMatch ? Math.max(0, Number(rowIdxMatch[1]) - 1) : undefined;
    const newRows: SheetRow[] = lines.map((line) => {
      const parts = line.split(line.includes("\t") ? "\t" : ",").map((p) => p.trim());
      return Object.fromEntries(
        visCols.map((c, idx) => {
          const v = parts[idx] ?? "";
          return [c.key, v !== "" && !isNaN(Number(v)) ? Number(v) : v];
        })
      );
    });
    if (newRows.length) {
      return {
        source: "local",
        action: {
          kind: "insert_rows_at",
          rowIndex: insertAt,
          rows: newRows,
          summary: `Insert ${newRows.length} row(s) ${insertAt !== undefined ? `at row ${insertAt + 1}` : "at end"}`,
        },
      };
    }
  }

  return {
    source: "local",
    action: {
      kind: "message",
      summary: `Parsed prompt: "${params.prompt}" — try "@Hammer mill betars used 50", "rollover next month", or paste CSV lines to insert rows.`,
    },
  };
}
