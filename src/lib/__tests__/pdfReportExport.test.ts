import { describe, expect, it } from "vitest";
import { buildPrintableReportHtml } from "../pdfReportExport";

describe("buildPrintableReportHtml", () => {
  it("builds overlap-free landscape HTML with graphs, filter row, and report cards row", () => {
    const mockPane = {
      querySelectorAll: (sel: string) => {
        if (sel === '[data-pdf-section="graph"]') {
          const fakeSvg = {
            cloneNode: () => ({
              removeAttribute: () => {},
              setAttribute: () => {},
              outerHTML: '<svg viewBox="0 0 540 242"><rect width="30" height="80" /></svg>',
            }),
          };
          const fakeFilterCard = {
            getAttribute: (k: string) =>
              k === "data-pdf-filter-title"
                ? "F1 MATERIAL"
                : k === "data-pdf-filter-scope"
                ? "2023 • RK ROLLERS"
                : "",
          };
          return [
            {
              getAttribute: (k: string) =>
                k === "data-pdf-graph-title"
                  ? "GRAPH 1: FIXED DATE → REMOVED DATE × PROD (MTS)"
                  : "",
              querySelector: (sub: string) =>
                sub === '[data-pdf-graph-svg="1"] svg' ? fakeSvg : null,
              querySelectorAll: (sub: string) => {
                if (sub === '[data-pdf-graph-badges="1"] button') {
                  return [{ textContent: "★ Max (PROD): R18 (4,290)" }];
                }
                if (sub === '[data-pdf-filters-row="1"] [data-pdf-filter-card="1"]') {
                  return [fakeFilterCard];
                }
                return [];
              },
            },
          ];
        }
        if (sel === '[data-pdf-section="cards"] [data-pdf-card="1"]') {
          return [
            {
              cloneNode: () => ({
                querySelectorAll: () => [],
                innerHTML: "<div>PROD (MTS) Total: 68,138.65</div>",
              }),
            },
          ];
        }
        return [];
      },
      querySelector: () => null,
    } as unknown as HTMLElement;

    const html = buildPrintableReportHtml(mockPane, "Spare_Parts_Master - Rollers");
    expect(html).toContain("@page { size: A4 landscape; margin: 10mm; }");
    expect(html).toContain("GRAPH 1: FIXED DATE → REMOVED DATE × PROD (MTS)");
    expect(html).toContain("★ Max (PROD): R18 (4,290)");
    expect(html).toContain("F1 MATERIAL");
    expect(html).toContain("PROD (MTS) Total: 68,138.65");
    expect(html).toContain("pdf-row-3");
    expect(html).toContain("break-inside: avoid");
  });
});
