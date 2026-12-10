// Polyfill for older Safari versions that lack Promise.withResolvers
if (typeof Promise.withResolvers !== "function") {
  Promise.withResolvers = function () {
    let resolve, reject;
    const promise = new Promise((res, rej) => {
      resolve = res;
      reject = rej;
    });
    return { promise, resolve, reject };
  };
}

import * as pdfjsLib from "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.5.136/build/pdf.min.mjs";
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
  HeadingLevel,
  PageBreak,
  ShadingType,
  AlignmentType,
} from "https://cdn.jsdelivr.net/npm/docx@9.16.2/+esm";

pdfjsLib.GlobalWorkerOptions.workerSrc =
  "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.5.136/build/pdf.worker.min.mjs";

const pdfInput = document.getElementById("pdfInput");
const pickBtn = document.getElementById("pickBtn");
const dropzone = document.getElementById("dropzone");
const fileMeta = document.getElementById("fileMeta");
const convertBtn = document.getElementById("convertBtn");
const detectTablesEl = document.getElementById("detectTables");
const pageBreaksEl = document.getElementById("pageBreaks");
const statusBox = document.getElementById("statusBox");

let selectedFile = null;

function setStatus(msg) {
  statusBox.textContent = msg;
}

function handleFile(file) {
  if (!file) return;
  const isPdf =
    file.type === "application/pdf" || file.name.toLowerCase().endsWith(".pdf");
  if (!isPdf) {
    selectedFile = null;
    convertBtn.disabled = true;
    fileMeta.textContent = "Please select a valid .pdf file.";
    return;
  }
  selectedFile = file;
  const kb = (file.size / 1024).toFixed(1);
  fileMeta.textContent = `${file.name} (${kb} KB)`;
  convertBtn.disabled = false;
  setStatus("Ready to convert.");
}

pickBtn.addEventListener("click", () => pdfInput.click());
pdfInput.addEventListener("change", (e) => handleFile(e.target.files?.[0]));

dropzone.addEventListener("dragover", (e) => {
  e.preventDefault();
  dropzone.classList.add("dragover");
});

dropzone.addEventListener("dragleave", () => {
  dropzone.classList.remove("dragover");
});

dropzone.addEventListener("drop", (e) => {
  e.preventDefault();
  dropzone.classList.remove("dragover");
  handleFile(e.dataTransfer?.files?.[0]);
});

function rgbToHex(r, g, b) {
  const clamp = (v) =>
    Math.max(0, Math.min(255, Math.round(v <= 1 ? v * 255 : v)));
  return [clamp(r), clamp(g), clamp(b)]
    .map((n) => n.toString(16).padStart(2, "0").toUpperCase())
    .join("");
}

function cmykToHex(c, m, y, k) {
  const r = (1 - c) * (1 - k);
  const g = (1 - m) * (1 - k);
  const b = (1 - y) * (1 - k);
  return rgbToHex(r, g, b);
}

/**
 * Extracts a timeline of fill colors from the page's operator list.
 * PDF.js OPS constants map to drawing commands.
 */
async function extractFillColors(page, viewport) {
  const OPS = pdfjsLib.OPS;
  const opList = await page.getOperatorList();
  const colorEvents = [];

  let currentColor = "000000";
  const colorStack = [];
  let ctm = [1, 0, 0, 1, 0, 0];
  const ctmStack = [];

  const multiplyMatrix = (m1, m2) => [
    m1[0] * m2[0] + m1[2] * m2[1],
    m1[1] * m2[0] + m1[3] * m2[1],
    m1[0] * m2[2] + m1[2] * m2[3],
    m1[1] * m2[2] + m1[3] * m2[3],
    m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
    m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
  ];

  for (let i = 0; i < opList.fnArray.length; i++) {
    const fn = opList.fnArray[i];
    const args = opList.argsArray[i] || [];

    if (fn === OPS.save) {
      colorStack.push(currentColor);
      ctmStack.push([...ctm]);
    } else if (fn === OPS.restore) {
      if (colorStack.length) currentColor = colorStack.pop();
      if (ctmStack.length) ctm = ctmStack.pop();
    } else if (fn === OPS.transform) {
      ctm = multiplyMatrix(ctm, args);
    } else if (fn === OPS.setFillRGBColor) {
      currentColor = rgbToHex(args[0] ?? 0, args[1] ?? 0, args[2] ?? 0);
    } else if (fn === OPS.setFillGray) {
      currentColor = rgbToHex(args[0] ?? 0, args[0] ?? 0, args[0] ?? 0);
    } else if (fn === OPS.setFillCMYKColor) {
      currentColor = cmykToHex(
        args[0] ?? 0,
        args[1] ?? 0,
        args[2] ?? 0,
        args[3] ?? 1
      );
    } else if (fn === OPS.showText || fn === OPS.showSpacedText) {
      const ty = ctm[5];
      const yFromTop = viewport.height - ty;
      colorEvents.push({ y: yFromTop, color: currentColor });
    }
  }

  return colorEvents;
}

function findNearestColor(colorEvents, y, defaultColor = "1F2937") {
  if (!colorEvents.length) return defaultColor;
  let best = colorEvents[0];
  let bestDist = Math.abs(best.y - y);
  for (const ev of colorEvents) {
    const d = Math.abs(ev.y - y);
    if (d < bestDist) {
      best = ev;
      bestDist = d;
    }
  }
  return bestDist <= 18 ? best.color : defaultColor;
}

/**
 * Normalizes PDF font names (strips subset prefixes and style suffixes)
 * into clean Word-compatible font families.
 */
function normalizeFontStyle(rawFontName, styleObj) {
  const cleanRaw = (rawFontName || "").replace(/^[A-Z]{6}\+/, "");
  const lower = `${cleanRaw} ${styleObj?.fontFamily || ""}`.toLowerCase();

  const isBold =
    lower.includes("bold") ||
    lower.includes("black") ||
    lower.includes("heavy") ||
    lower.includes("semibold") ||
    lower.includes("demi");

  const isItalic =
    lower.includes("italic") ||
    lower.includes("oblique") ||
    lower.includes("slant");

  let wordFont = "Calibri";
  if (
    lower.includes("mono") ||
    lower.includes("courier") ||
    lower.includes("consolas") ||
    lower.includes("menlo")
  ) {
    wordFont = "Consolas";
  } else if (
    lower.includes("times") ||
    lower.includes("georgia") ||
    lower.includes("garamond") ||
    lower.includes("palatino") ||
    lower.includes("serif") && !lower.includes("sans")
  ) {
    wordFont = "Georgia";
  } else if (
    lower.includes("arial") ||
    lower.includes("helvetica") ||
    lower.includes("calibri") ||
    lower.includes("segoe") ||
    lower.includes("inter") ||
    lower.includes("sans")
  ) {
    wordFont = "Calibri";
  } else if (cleanRaw) {
    const baseName = cleanRaw
      .split("-")[0]
      .replace(/(Bold|Italic|Oblique|Regular|MT|PS|Pro)/gi, "")
      .trim();
    if (baseName.length >= 2 && baseName.length <= 32) {
      wordFont = baseName;
    }
  }

  return { font: wordFont, isBold, isItalic };
}

async function extractPageRuns(page) {
  const viewport = page.getViewport({ scale: 1.0 });
  const [textContent, colorEvents] = await Promise.all([
    page.getTextContent(),
    extractFillColors(page, viewport).catch(() => []),
  ]);

  const stylesMap = textContent.styles || {};
  const runs = [];

  for (const item of textContent.items) {
    if (!("str" in item) || !item.str.trim()) continue;
    const [, , , d, tx, ty] = item.transform;
    const fontSize = Math.max(8, Math.round(Math.abs(d) || item.height || 11));
    const x = tx;
    const y = viewport.height - ty;
    const width = Math.max(4, item.width || item.str.length * fontSize * 0.45);
    const { font, isBold, isItalic } = normalizeFontStyle(
      item.fontName,
      stylesMap[item.fontName]
    );
    const color = findNearestColor(colorEvents, y, "1F2937");

    runs.push({
      text: item.str,
      x,
      y,
      width,
      fontSize,
      font,
      isBold,
      isItalic,
      color,
    });
  }

  return { runs, pageWidth: viewport.width };
}

/**
 * Detects multi-column x-bands on a page if runs cluster into 2+ distinct columns.
 * Returns null if the page is single-column.
 */
function detectColumnBands(runs, pageWidth) {
  if (runs.length < 12) return null;

  // Bucket left-edge x positions into 24pt bins
  const binSize = 24;
  const bins = new Map();
  for (const r of runs) {
    const b = Math.floor(r.x / binSize);
    bins.set(b, (bins.get(b) || 0) + 1);
  }

  const activeBins = [...bins.entries()]
    .filter(([, count]) => count >= 4)
    .sort((a, b) => a[0] - b[0]);

  if (activeBins.length < 2) return null;

  // Merge adjacent active bins into column start anchors
  const anchors = [];
  for (const [binIdx, count] of activeBins) {
    const startX = binIdx * binSize;
    const prev = anchors[anchors.length - 1];
    if (prev && startX - prev.endX < pageWidth * 0.14) {
      prev.endX = Math.max(prev.endX, startX + binSize);
      prev.count += count;
    } else {
      anchors.push({
        startX,
        endX: startX + binSize,
        count,
      });
    }
  }

  if (anchors.length < 2 || anchors.length > 4) return null;

  // Build column ranges with midpoints as boundaries
  const bands = anchors.map((a, idx) => {
    const left =
      idx === 0 ? 0 : (anchors[idx - 1].startX + a.startX) / 2;
    const right =
      idx === anchors.length - 1
        ? pageWidth
        : (a.startX + anchors[idx + 1].startX) / 2;
    return { left, right, anchorX: a.startX };
  });

  // Verify that a significant portion of runs fall cleanly inside distinct bands
  let assigned = 0;
  for (const r of runs) {
    if (bands.some((b) => r.x >= b.left && r.x < b.right)) assigned++;
  }
  if (assigned / runs.length < 0.75) return null;

  return bands;
}

/**
 * Orders runs into natural reading order:
 * - Wide elements (likely spanning headers/tables) stay at their y position.
 * - Multi-column elements are ordered column-by-column, top-to-bottom.
 */
function orderRunsInReadingOrder(runs, pageWidth) {
  const bands = detectColumnBands(runs, pageWidth);
  if (!bands) {
    return [...runs].sort((a, b) =>
      Math.abs(a.y - b.y) > 4 ? a.y - b.y : a.x - b.x
    );
  }

  const wideRuns = runs.filter((r) => r.width > pageWidth * 0.48);
  const colBuckets = bands.map(() => []);

  for (const r of runs) {
    if (r.width > pageWidth * 0.48) continue;
    const bandIdx = bands.findIndex((b) => r.x >= b.left && r.x < b.right);
    const targetIdx = bandIdx >= 0 ? bandIdx : 0;
    colBuckets[targetIdx].push(r);
  }

  const ordered = [];
  for (const bucket of colBuckets) {
    bucket.sort((a, b) =>
      Math.abs(a.y - b.y) > 4 ? a.y - b.y : a.x - b.x
    );
    ordered.push(...bucket);
  }

  // Append wide spanning elements sorted by y
  wideRuns.sort((a, b) =>
    Math.abs(a.y - b.y) > 4 ? a.y - b.y : a.x - b.x
  );
  ordered.push(...wideRuns);

  return ordered;
}

function groupIntoLines(runs, yTolerance = 4) {
  const lines = [];
  for (const run of runs) {
    let line = lines.find((l) => Math.abs(l.y - run.y) <= yTolerance);
    if (!line) {
      line = { y: run.y, runs: [] };
      lines.push(line);
    }
    line.runs.push(run);
  }

  for (const line of lines) {
    line.runs.sort((a, b) => a.x - b.x);
    line.maxFontSize = Math.max(...line.runs.map((r) => r.fontSize));
    line.minX = Math.min(...line.runs.map((r) => r.x));
    line.maxRight = Math.max(...line.runs.map((r) => r.x + r.width));
  }

  return lines;
}

/**
 * Splits a single line into horizontal segments if distinct gaps exist.
 */
function splitLineSegments(line, gapThreshold = 24) {
  if (line.runs.length <= 1) {
    const r = line.runs[0];
    return r
      ? [
          {
            x: r.x,
            text: r.text.trim(),
            runs: [r],
          },
        ]
      : [];
  }

  const segments = [];
  let current = [line.runs[0]];

  for (let i = 1; i < line.runs.length; i++) {
    const prev = line.runs[i - 1];
    const curr = line.runs[i];
    const prevEnd = Math.max(
      prev.x + prev.width,
      prev.x + prev.text.length * prev.fontSize * 0.45
    );
    const gap = curr.x - prevEnd;

    if (gap > gapThreshold) {
      segments.push({
        x: current[0].x,
        text: current
          .map((r) => r.text)
          .join(" ")
          .replace(/\s+/g, " ")
          .trim(),
        runs: current,
      });
      current = [curr];
    } else {
      current.push(curr);
    }
  }

  segments.push({
    x: current[0].x,
    text: current
      .map((r) => r.text)
      .join(" ")
      .replace(/\s+/g, " ")
      .trim(),
    runs: current,
  });

  return segments.filter((s) => s.text.length > 0);
}

/**
 * Builds column anchors from multi-segment lines and maps each row's
 * segments into aligned table columns.
 */
function buildAlignedTable(tableLines) {
  const lineSegments = tableLines.map((l) => splitLineSegments(l));
  const allStartXs = [];

  for (const segs of lineSegments) {
    for (const s of segs) {
      allStartXs.push(s.x);
    }
  }

  allStartXs.sort((a, b) => a - b);
  const colAnchors = [];
  const clusterTol = 22;

  for (const x of allStartXs) {
    const last = colAnchors[colAnchors.length - 1];
    if (!last || Math.abs(x - last.center) > clusterTol) {
      colAnchors.push({ center: x, count: 1 });
    } else {
      last.center = (last.center * last.count + x) / (last.count + 1);
      last.count += 1;
    }
  }

  const colCount = colAnchors.length;
  if (colCount < 2) return null;

  const cellBorders = {
    top: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
    bottom: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
    left: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
    right: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
  };

  const rows = lineSegments.map((segs, rowIdx) => {
    const gridCells = Array.from({ length: colCount }, () => []);

    for (const seg of segs) {
      let bestCol = 0;
      let bestDist = Math.abs(seg.x - colAnchors[0].center);
      for (let c = 1; c < colAnchors.length; c++) {
        const dist = Math.abs(seg.x - colAnchors[c].center);
        if (dist < bestDist) {
          bestDist = dist;
          bestCol = c;
        }
      }
      gridCells[bestCol].push(seg.text);
    }

    return new TableRow({
      tableHeader: rowIdx === 0,
      children: gridCells.map((parts, cIdx) => {
        const text = parts.join(" ").trim();
        const isHeader = rowIdx === 0;
        return new TableCell({
          width: {
            size: Math.floor(100 / colCount),
            type: WidthType.PERCENTAGE,
          },
          borders: cellBorders,
          shading: isHeader
            ? {
                type: ShadingType.SOLID,
                color: "EFF6FF",
                fill: "EFF6FF",
              }
            : undefined,
          children: [
            new Paragraph({
              children: [
                new TextRun({
                  text,
                  bold: isHeader,
                  font: "Calibri",
                  size: 20,
                  color: isHeader ? "1E3A8A" : "111827",
                }),
              ],
            }),
          ],
        });
      }),
    });
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows,
  });
}

function buildTextRunsFromLine(line, fontSizeOverride) {
  const runs = [];
  for (let i = 0; i < line.runs.length; i++) {
    const r = line.runs[i];
    const prev = i > 0 ? line.runs[i - 1] : null;
    const needsSpace =
      prev &&
      !prev.text.endsWith(" ") &&
      !r.text.startsWith(" ") &&
      r.x - (prev.x + prev.width) > 1.5;

    const text = (needsSpace ? " " : "") + r.text;
    const halfPoints = fontSizeOverride
      ? fontSizeOverride * 2
      : Math.min(72, Math.max(16, r.fontSize * 2));

    runs.push(
      new TextRun({
        text,
        bold: r.isBold,
        italics: r.isItalic,
        font: r.font,
        size: halfPoints,
        color: r.color,
      })
    );
  }
  return runs;
}

function buildDocxElementsFromLines(
  lines,
  { detectTables, bodyFontSize, pageWidth }
) {
  const elements = [];
  let tableBuffer = [];

  const flushTable = () => {
    if (tableBuffer.length === 0) return;

    if (tableBuffer.length >= 2) {
      const tableEl = buildAlignedTable(tableBuffer);
      if (tableEl) {
        elements.push(tableEl);
        elements.push(new Paragraph({ text: "" }));
        tableBuffer = [];
        return;
      }
    }

    // Fallback: emit buffered lines as regular paragraphs
    for (const line of tableBuffer) {
      elements.push(
        new Paragraph({
          children: buildTextRunsFromLine(line),
        })
      );
    }
    tableBuffer = [];
  };

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const prevLine = i > 0 ? lines[i - 1] : null;
    const segs = detectTables ? splitLineSegments(line) : [];
    const isMultiCellRow = detectTables && segs.length >= 2;

    if (isMultiCellRow) {
      tableBuffer.push(line);
      continue;
    }

    flushTable();

    const fullText = line.runs
      .map((r) => r.text)
      .join(" ")
      .replace(/\s+/g, " ")
      .trim();
    if (!fullText) continue;

    const verticalGap = prevLine ? Math.max(0, line.y - prevLine.y) : 14;
    const spacingBefore = verticalGap > bodyFontSize * 1.8 ? 140 : 60;

    let alignment = AlignmentType.LEFT;
    if (pageWidth) {
      const lineCenter = (line.minX + line.maxRight) / 2;
      const pageCenter = pageWidth / 2;
      const lineWidth = line.maxRight - line.minX;
      if (
        lineWidth < pageWidth * 0.65 &&
        Math.abs(lineCenter - pageCenter) < pageWidth * 0.08
      ) {
        alignment = AlignmentType.CENTER;
      }
    }

    if (line.maxFontSize >= bodyFontSize * 1.45) {
      elements.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          alignment,
          spacing: { before: spacingBefore, after: 80 },
          children: buildTextRunsFromLine(line, Math.round(bodyFontSize * 1.5)),
        })
      );
    } else if (line.maxFontSize >= bodyFontSize * 1.2) {
      elements.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          alignment,
          spacing: { before: spacingBefore, after: 60 },
          children: buildTextRunsFromLine(line, Math.round(bodyFontSize * 1.25)),
        })
      );
    } else {
      elements.push(
        new Paragraph({
          alignment,
          spacing: { before: spacingBefore, after: 60 },
          children: buildTextRunsFromLine(line),
        })
      );
    }
  }

  flushTable();
  return elements;
}

function estimateBodyFontSize(allRuns) {
  if (!allRuns.length) return 11;
  const counts = new Map();
  for (const r of allRuns) {
    counts.set(r.fontSize, (counts.get(r.fontSize) || 0) + r.text.length);
  }
  let bestSize = 11;
  let bestWeight = -1;
  for (const [size, weight] of counts.entries()) {
    if (weight > bestWeight) {
      bestWeight = weight;
      bestSize = size;
    }
  }
  return bestSize;
}

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

convertBtn.addEventListener("click", async () => {
  if (!selectedFile) return;
  convertBtn.disabled = true;

  try {
    setStatus("Loading PDF in Safari...");
    const arrayBuffer = await selectedFile.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
    const totalPages = pdf.numPages;

    const perPageData = [];
    const flatRuns = [];

    for (let p = 1; p <= totalPages; p++) {
      setStatus(`Analyzing page ${p} of ${totalPages}...`);
      const page = await pdf.getPage(p);
      const pageData = await extractPageRuns(page);
      perPageData.push(pageData);
      flatRuns.push(...pageData.runs);
    }

    const bodyFontSize = estimateBodyFontSize(flatRuns);
    const children = [];

    perPageData.forEach(({ runs, pageWidth }, index) => {
      const orderedRuns = orderRunsInReadingOrder(runs, pageWidth);
      const lines = groupIntoLines(orderedRuns);
      const pageElements = buildDocxElementsFromLines(lines, {
        detectTables: detectTablesEl.checked,
        bodyFontSize,
        pageWidth,
      });
      children.push(...pageElements);

      if (pageBreaksEl.checked && index < perPageData.length - 1) {
        children.push(
          new Paragraph({
            children: [new PageBreak()],
          })
        );
      }
    });

    if (children.length === 0) {
      children.push(
        new Paragraph(
          "No selectable text was found in this PDF. If it is a scanned document, OCR is required."
        )
      );
    }

    setStatus("Building .DOCX document...");
    const doc = new Document({
      sections: [{ children }],
    });

    const blob = await Packer.toBlob(doc);
    const baseName = selectedFile.name.replace(/\.pdf$/i, "") || "converted";
    triggerDownload(blob, `${baseName}.docx`);
    setStatus(
      `Done! Downloaded ${baseName}.docx (${totalPages} page(s) processed).`
    );
  } catch (err) {
    console.error(err);
    setStatus(`Conversion failed: ${err?.message || String(err)}`);
  } finally {
    convertBtn.disabled = false;
  }
});