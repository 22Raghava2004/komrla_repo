function escHtml(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function sanitizeCardNode(node: Element): string {
  const clone = node.cloneNode(true) as HTMLElement;
  clone.querySelectorAll(".no-print").forEach((el) => el.remove());
  // Strip Tailwind flex/scroll/height/truncate classes that cause Chromium print overlap
  clone.querySelectorAll("[class]").forEach((el) => {
    const cls = el.getAttribute("class") || "";
    const cleaned = cls
      .split(/\s+/)
      .filter(
        (c) =>
          c &&
          !c.startsWith("max-h-") &&
          !c.startsWith("overflow-") &&
          c !== "truncate" &&
          c !== "flex-1"
      )
      .join(" ");
    el.setAttribute("class", cleaned);
  });
  return clone.innerHTML;
}

/**
 * Builds a self-contained, overlap-free Landscape A4 HTML document from `#report-pane`.
 * Avoids Tailwind flex-col/flex-1 height-collapse print bugs by laying out:
 *   1. Graphs (header + Max/Min badges + full-width vector SVG + horizontal Filter row)
 *   2. Marked Report section
 *   3. Report Cards row (3 columns side-by-side)
 */
export function buildPrintableReportHtml(
  reportPane: HTMLElement,
  title: string
): string {
  const safeTitle = escHtml(title);
  const parts: string[] = [];

  // 1. Graphs + their horizontal Filter Rows
  const graphEls = Array.from(
    reportPane.querySelectorAll('[data-pdf-section="graph"]')
  );
  for (const gEl of graphEls) {
    const gTitle = escHtml(gEl.getAttribute("data-pdf-graph-title") || "Graph");
    const badgeTexts = Array.from(
      gEl.querySelectorAll('[data-pdf-graph-badges="1"] button')
    )
      .map((b) => (b.textContent || "").trim())
      .filter(Boolean);

    const svgEl = gEl.querySelector('[data-pdf-graph-svg="1"] svg');
    let svgHtml = "";
    if (svgEl) {
      const svgClone = svgEl.cloneNode(true) as SVGElement;
      svgClone.removeAttribute("class");
      svgClone.setAttribute(
        "style",
        "width:100%;max-width:100%;height:auto;max-height:245px;display:block;"
      );
      svgHtml = svgClone.outerHTML;
    } else {
      const emptyMsg =
        gEl.querySelector('[data-pdf-graph-svg="1"]')?.textContent?.trim() || "";
      if (emptyMsg) {
        svgHtml = `<div class="pdf-empty">${escHtml(emptyMsg)}</div>`;
      }
    }

    const filterCards = Array.from(
      gEl.querySelectorAll('[data-pdf-filters-row="1"] [data-pdf-filter-card="1"]')
    );
    const filtersHtml = filterCards.length
      ? `<div class="pdf-row-3 pdf-mt">${filterCards
          .map((fc) => {
            const ft = escHtml(fc.getAttribute("data-pdf-filter-title") || "Filter");
            const fs = escHtml(fc.getAttribute("data-pdf-filter-scope") || "All");
            return `<div class="pdf-chip-card"><div class="pdf-chip-title">${ft}</div><div class="pdf-chip-sub">${fs}</div></div>`;
          })
          .join("")}</div>`
      : "";

    parts.push(`
      <section class="pdf-block">
        <div class="pdf-block-head">
          <strong>${gTitle}</strong>
          ${
            badgeTexts.length
              ? `<div class="pdf-badges">${badgeTexts
                  .map((t) => `<span class="pdf-badge">${escHtml(t)}</span>`)
                  .join("")}</div>`
              : ""
          }
        </div>
        <div class="pdf-svg-wrap">${svgHtml}</div>
        ${filtersHtml}
      </section>
    `);
  }

  // 2. Marked Report Section
  const markedEl = reportPane.querySelector('[data-pdf-section="marked"]');
  if (markedEl) {
    parts.push(`
      <section class="pdf-block">
        ${sanitizeCardNode(markedEl)}
      </section>
    `);
  }

  // 3. Report Cards Row (3-column clean grid)
  const cardEls = Array.from(
    reportPane.querySelectorAll('[data-pdf-section="cards"] [data-pdf-card="1"]')
  );
  if (cardEls.length > 0) {
    parts.push(`
      <section class="pdf-row-3">
        ${cardEls
          .map((cardEl) => `<div class="pdf-card">${sanitizeCardNode(cardEl)}</div>`)
          .join("")}
      </section>
    `);
  }

  const bodyContent =
    parts.length > 0
      ? parts.join("\n")
      : `<div class="pdf-empty">No report cards or graphs to export.</div>`;

  return `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <title>${safeTitle} - Report</title>
  <style>
    :root {
      --background: #f8fafc;
      --foreground: #0b1220;
      --card: #ffffff;
      --border: #cbd5e1;
      --muted-foreground: #475569;
      --primary: #0f766e;
      --primary-foreground: #ffffff;
      --warn: #b45309;
      --error: #dc2626;
      --success: #059669;
      --chart-1: #0d9488;
      --chart-2: #0284c7;
      --chart-3: #d97706;
      --chart-4: #7c3aed;
    }
    @page { size: A4 landscape; margin: 10mm; }
    * { box-sizing: border-box; }
    html, body {
      margin: 0;
      padding: 0;
      background: #ffffff;
      color: var(--foreground);
      font-family: "Segoe UI", system-ui, -apple-system, Roboto, sans-serif;
      font-size: 11px;
      line-height: 1.4;
      -webkit-print-color-adjust: exact;
      print-color-adjust: exact;
    }
    .pdf-doc-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      border-bottom: 1.5px solid #cbd5e1;
      padding-bottom: 6px;
      margin-bottom: 12px;
      font-size: 11px;
      color: #475569;
    }
    .pdf-doc-header strong { color: #0b1220; font-size: 13px; }
    .pdf-block {
      display: block;
      border: 1px solid #cbd5e1;
      border-radius: 10px;
      padding: 10px 12px;
      margin-bottom: 12px;
      background: #ffffff;
      break-inside: avoid;
      page-break-inside: avoid;
    }
    .pdf-block-head {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 8px;
      margin-bottom: 8px;
      font-size: 11px;
    }
    .pdf-badges { display: flex; flex-wrap: wrap; gap: 6px; }
    .pdf-badge {
      display: inline-block;
      padding: 2px 7px;
      border-radius: 5px;
      border: 1px solid #cbd5e1;
      background: #f8fafc;
      font-size: 10px;
      font-weight: 600;
    }
    .pdf-svg-wrap {
      display: block;
      width: 100%;
      border: 1px solid #e2e8f0;
      border-radius: 8px;
      padding: 6px;
      background: #ffffff;
    }
    .pdf-row-3 {
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 10px;
      align-items: stretch;
      margin-bottom: 12px;
    }
    .pdf-mt { margin-top: 10px; margin-bottom: 0; }
    .pdf-chip-card {
      border: 1px solid #cbd5e1;
      border-radius: 7px;
      padding: 6px 8px;
      background: #f8fafc;
      break-inside: avoid;
      page-break-inside: avoid;
    }
    .pdf-chip-title { font-weight: 700; font-size: 10.5px; margin-bottom: 2px; }
    .pdf-chip-sub { font-size: 10px; color: #475569; word-break: break-word; }
    .pdf-card {
      border: 1px solid #cbd5e1;
      border-radius: 9px;
      padding: 9px 10px;
      background: #ffffff;
      break-inside: avoid;
      page-break-inside: avoid;
    }
    .pdf-card table, .pdf-block table {
      width: 100%;
      border-collapse: collapse;
      font-size: 10.5px;
      margin-top: 6px;
    }
    .pdf-card th, .pdf-card td, .pdf-block th, .pdf-block td {
      border-bottom: 1px solid #e2e8f0;
      padding: 3px 6px;
      text-align: left;
    }
    .pdf-empty {
      padding: 16px;
      text-align: center;
      color: #64748b;
    }
    button {
      border: 1px solid #e2e8f0;
      background: #f8fafc;
      border-radius: 4px;
      padding: 1px 5px;
      font-size: 10px;
      color: inherit;
    }
  </style>
</head>
<body>
  <div class="pdf-doc-header">
    <strong>${safeTitle}</strong>
    <span>Generated ${escHtml(new Date().toLocaleString())}</span>
  </div>
  ${bodyContent}
</body>
</html>`;
}

/**
 * Exports `#report-pane` into an offscreen landscape A4 print-to-PDF iframe.
 */
export function downloadReportAsPdf(title: string): boolean {
  if (typeof window === "undefined" || typeof document === "undefined") return false;
  const source = document.getElementById("report-pane");
  if (!source) return false;

  const html = buildPrintableReportHtml(source, title);

  const iframe = document.createElement("iframe");
  iframe.style.position = "fixed";
  iframe.style.right = "0";
  iframe.style.bottom = "0";
  iframe.style.width = "0";
  iframe.style.height = "0";
  iframe.style.border = "0";
  iframe.setAttribute("aria-hidden", "true");
  document.body.appendChild(iframe);

  const doc = iframe.contentDocument || iframe.contentWindow?.document;
  if (!doc) {
    iframe.remove();
    return false;
  }

  doc.open();
  doc.write(html);
  doc.close();

  let printed = false;
  const triggerPrint = () => {
    if (printed) return;
    printed = true;
    try {
      iframe.contentWindow?.focus();
      iframe.contentWindow?.print();
    } finally {
      setTimeout(() => iframe.remove(), 1200);
    }
  };

  iframe.onload = () => setTimeout(triggerPrint, 60);
  setTimeout(triggerPrint, 180);
  return true;
}
