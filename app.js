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

function multiplyMatrix(m1, m2) {
  return [
    m1[0] * m2[0] + m1[2] * m2[1],
    m1[1] * m2[0] + m1[3] * m2[1],
    m1[0] * m2[2] + m1[2] * m2[3],
    m1[1] * m2[2] + m1[3] * m2[3],
    m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
    m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
  ];
}

function applyMatrixToPoint(m, x, y) {
  return {
    x: m[0] * x + m[2] * y + m[4],
    y: m[1] * x + m[3] * y + m[5],
  };
}

async function extractVisualStyles(page, viewport) {
  const OPS = pdfjsLib.OPS;
  const opList = await page.getOperatorList();

  const textColors = [];
  const bgBoxes = [];

  let fillColor = "000000";
  const stateStack = [];

  let ctm = [1, 0, 0, 1, 0, 0];
  let textMatrix = [1, 0, 0, 1, 0, 0];
  let textLineMatrix = [1, 0, 0, 1, 0, 0];
  let pendingRects = [];

  const recordRect = (rx, ry, rw, rh) => {
    const p1 = applyMatrixToPoint(ctm, rx, ry);
    const p2 = applyMatrixToPoint(ctm, rx + rw, ry + rh);
    const topY = viewport.height - Math.max(p1.y, p2.y);
    const botY = viewport.height - Math.min(p1.y, p2.y);
    const leftX = Math.min(p1.x, p2.x);
    const rightX = Math.max(p1.x, p2.x);

    const w = rightX - leftX;
    const h = botY - topY;
    if (w < 6 || h < 4) return;
    if (w > viewport.width * 0.96 && h > viewport.height * 0.96) return;

    pendingRects.push({
      x1: leftX,
      y1: topY,
      x2: rightX,
      y2: botY,
    });
  };

  const commitFills = () => {
    if (!pendingRects.length) return;
    if (fillColor !== "FFFFFF") {
      for (const rect of pendingRects) {
        bgBoxes.push({ ...rect, color: fillColor });
      }
    }
    pendingRects = [];
  };

  for (let i = 0; i < opList.fnArray.length; i++) {
    const fn = opList.fnArray[i];
    const args = opList.argsArray[i] || [];

    if (fn === OPS.save) {
      stateStack.push({
        fillColor,
        ctm: [...ctm],
        textMatrix: [...textMatrix],
        textLineMatrix: [...textLineMatrix],
      });
    } else if (fn === OPS.restore) {
      const prev = stateStack.pop();
      if (prev) {
        fillColor = prev.fillColor;
        ctm = prev.ctm;
        textMatrix = prev.textMatrix;
        textLineMatrix = prev.textLineMatrix;
      }
      pendingRects = [];
    } else if (fn === OPS.transform) {
      ctm = multiplyMatrix(ctm, args);
    } else if (fn === OPS.setFillRGBColor) {
      fillColor = rgbToHex(args[0] ?? 0, args[1] ?? 0, args[2] ?? 0);
    } else if (fn === OPS.setFillGray) {
      fillColor = rgbToHex(args[0] ?? 0, args[0] ?? 0, args[0] ?? 0);
    } else if (fn === OPS.setFillCMYKColor) {
      fillColor = cmykToHex(
        args[0] ?? 0,
        args[1] ?? 0,
        args[2] ?? 0,
        args[3] ?? 1
      );
    } else if (fn === OPS.beginText) {
      textMatrix = [1, 0, 0, 1, 0, 0];
      textLineMatrix = [1, 0, 0, 1, 0, 0];
    } else if (fn === OPS.setTextMatrix) {
      textMatrix = [...args];
      textLineMatrix = [...args];
    } else if (fn === OPS.moveText || fn === OPS.setLeadingMoveText) {
      const [tx = 0, ty = 0] = args;
      textLineMatrix = multiplyMatrix(textLineMatrix, [1, 0, 0, 1, tx, ty]);
      textMatrix = [...textLineMatrix];
    } else if (fn === OPS.showText || fn === OPS.showSpacedText) {
      const combined = multiplyMatrix(ctm, textMatrix);
      const yFromTop = viewport.height - combined[5];
      textColors.push({
        x: combined[4],
        y: yFromTop,
        color: fillColor,
      });
    } else if (fn === OPS.constructPath) {
      const subOps = args[0] || [];
      const coords = args[1] || [];
      let cIdx = 0;
      for (const sop of subOps) {
        if (sop === OPS.rectangle) {
          const rx = coords[cIdx++];
          const ry = coords[cIdx++];
          const rw = coords[cIdx++];
          const rh = coords[cIdx++];
          recordRect(rx, ry, rw, rh);
        } else if (sop === OPS.moveTo || sop === OPS.lineTo) {
          cIdx += 2;
        } else if (sop === OPS.curveTo) {
          cIdx += 6;
        }
      }
    } else if (
      fn === OPS.fill ||
      fn === OPS.eoFill ||
      fn === OPS.fillStroke ||
      fn === OPS.eoFillStroke ||
      fn === OPS.closePathFillStroke ||
      fn === OPS.closePathEOFillStroke
    ) {
      commitFills();
    } else if (fn === OPS.endPath) {
      pendingRects = [];
    }
  }

  return { textColors, bgBoxes };
}

function findTextColorAt(textColors, x, y, fallbackY, defaultColor = "1F2937") {
  if (!textColors.length) return defaultColor;
  let best = null;
  let bestScore = Infinity;

  for (const tc of textColors) {
    const dy = Math.abs(tc.y - fallbackY);
    if (dy > 14) continue;
    const dx = Math.abs(tc.x - x);
    const score = dy * 4 + dx * 0.35;
    if (score < bestScore) {
      bestScore = score;
      best = tc;
    }
  }

  return best ? best.color : defaultColor;
}

function findBackgroundShading(bgBoxes, x1, y1, x2, y2) {
  if (!bgBoxes.length) return null;
  const cx = (x1 + x2) / 2;
  const cy = (y1 + y2) / 2;

  let bestBox = null;
  let bestArea = Infinity;

  for (const box of bgBoxes) {
    const overlapsX = box.x1 <= cx && box.x2 >= cx;
    const overlapsY = box.y1 <= cy && box.y2 >= cy;
    if (overlapsX && overlapsY) {
      const area = (box.x2 - box.x1) * (box.y2 - box.y1);
      if (area < bestArea) {
        bestArea = area;
        bestBox = box;
      }
    }
  }

  if (!bestBox) return null;
  if (bestBox.color === "FFFFFF" || bestBox.color === "000000") return null;
  return bestBox.color;
}

function normalizeFontStyle(rawFontName, styleObj) {
  const cleanRaw = (rawFontName || "").replace(/^[A-Z]{6}\+/, "");
  const lower = `${cleanRaw} ${styleObj?.fontFamily || ""}`.toLowerCase();

  const isBold =
    lower.includes("bold") ||
    lower.includes("black") ||
    lower.includes("heavy") ||
    lower.includes("semibold") ||
    lower.includes("demi") ||
    lower.includes("medium");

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
    (lower.includes("serif") && !lower.includes("sans"))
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
  const [textContent, styles] = await Promise.all([
    page.getTextContent(),
    extractVisualStyles(page, viewport).catch(() => ({
      textColors: [],
      bgBoxes: [],
    })),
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
    const color = findTextColorAt(styles.textColors, x, y, y, "1F2937");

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

  return {
    runs,
    pageWidth: viewport.width,
    bgBoxes: styles.bgBoxes,
  };
}

function detectColumnBands(runs, pageWidth) {
  if (runs.length < 12) return null;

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

  const bands = anchors.map((a, idx) => {
    const left =
      idx === 0 ? 0 : (anchors[idx - 1].startX + a.startX) / 2;
    const right =
      idx === anchors.length - 1
        ? pageWidth
        : (a.startX + anchors[idx + 1].startX) / 2;
    return { left, right, anchorX: a.startX };
  });

  let assigned = 0;
  for (const r of runs) {
    if (bands.some((b) => r.x >= b.left && r.x < b.right)) assigned++;
  }
  if (assigned / runs.length < 0.75) return null;

  return bands;
}

function orderRunsInReadingOrder(runs, pageWidth) {
  const bands = detectColumnBands(runs, pageWidth);
  if (!bands) {
    return [...runs].sort((a, b) =>
      Math.abs(a.y - b.y) > 4 ? a.y - b.y : a.x - b.x
    );
  }

  const wideRuns = runs.filter((r) => r.width > pageWidth * 0.56);
  const colBuckets = bands.map(() => []);

  for (const r of runs) {
    if (r.width > pageWidth * 0.56) continue;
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

function splitLineSegments(line, gapThreshold = 22) {
  if (line.runs.length <= 1) {
    const r = line.runs[0];
    return r
      ? [
          {
            x: r.x,
            maxRight: r.x + r.width,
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
        maxRight: Math.max(...current.map((r) => r.x + r.width)),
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
    maxRight: Math.max(...current.map((r) => r.x + r.width)),
    text: current
      .map((r) => r.text)
      .join(" ")
      .replace(/\s+/g, " ")
      .trim(),
    runs: current,
  });

  return segments.filter((s) => s.text.length > 0);
}

function buildTextRunsFromLine(line, fontSizeOverride) {
  const rawRuns = [];
  for (let i = 0; i < line.runs.length; i++) {
    const r = line.runs[i];
    const prev = i > 0 ? line.runs[i - 1] : null;
    const needsSpace =
      prev &&
      !prev.text.endsWith(" ") &&
      !r.text.startsWith(" ") &&
      r.x - (prev.x + prev.width) > 1.2;

    const text = (needsSpace ? " " : "") + r.text;
    const halfPoints = fontSizeOverride
      ? fontSizeOverride * 2
      : Math.min(72, Math.max(16, r.fontSize * 2));

    rawRuns.push({
      text,
      bold: r.isBold,
      italics: r.isItalic,
      font: r.font,
      size: halfPoints,
      color: r.color,
    });
  }

  const merged = [];
  for (const cur of rawRuns) {
    const last = merged[merged.length - 1];
    if (
      last &&
      last.bold === cur.bold &&
      last.italics === cur.italics &&
      last.font === cur.font &&
      last.size === cur.size &&
      last.color === cur.color
    ) {
      last.text += cur.text;
    } else {
      merged.push({ ...cur });
    }
  }

  return merged.map(
    (m) =>
      new TextRun({
        text: m.text,
        bold: m.bold,
        italics: m.italics,
        font: m.font,
        size: m.size,
        color: m.color,
      })
  );
}

/**
 * Builds a Word table with column-anchored placement and horizontal
 * columnSpan merging when a cell spans across multiple column anchors.
 */
function buildAlignedTable(tableLines, bgBoxes) {
  const lineSegments = tableLines.map((l) => ({
    y: l.y,
    maxFontSize: l.maxFontSize,
    segs: splitLineSegments(l),
  }));

  const allStartXs = [];
  for (const row of lineSegments) {
    for (const s of row.segs) {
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

  const rows = lineSegments.map((rowInfo, rowIdx) => {
    // Map each segment to its start column and how many columns it spans
    const placed = [];

    for (const seg of rowInfo.segs) {
      let startCol = 0;
      let bestDist = Math.abs(seg.x - colAnchors[0].center);
      for (let c = 1; c < colAnchors.length; c++) {
        const dist = Math.abs(seg.x - colAnchors[c].center);
        if (dist < bestDist) {
          bestDist = dist;
          startCol = c;
        }
      }

      // Check if segment extends across subsequent column anchors
      let endCol = startCol;
      for (let c = startCol + 1; c < colAnchors.length; c++) {
        const nextAnchor = colAnchors[c].center;
        const prevAnchor = colAnchors[c - 1].center;
        const threshold = (prevAnchor + nextAnchor) / 2;
        if (seg.maxRight > threshold) {
          endCol = c;
        }
      }

      placed.push({
        startCol,
        endCol,
        span: endCol - startCol + 1,
        seg,
      });
    }

    placed.sort((a, b) => a.startCol - b.startCol);

    const cells = [];
    let colCursor = 0;

    for (const item of placed) {
      if (item.startCol < colCursor) {
        // Append to previous cell if overlapping
        const prevCellObj = cells[cells.length - 1];
        if (prevCellObj) {
          prevCellObj.segs.push(item.seg);
          prevCellObj.endCol = Math.max(prevCellObj.endCol, item.endCol);
          prevCellObj.span = prevCellObj.endCol - prevCellObj.startCol + 1;
        }
        continue;
      }

      // Fill any empty leading columns before this item
      while (colCursor < item.startCol) {
        cells.push({
          startCol: colCursor,
          endCol: colCursor,
          span: 1,
          segs: [],
        });
        colCursor++;
      }

      cells.push({
        startCol: item.startCol,
        endCol: item.endCol,
        span: item.span,
        segs: [item.seg],
      });
      colCursor = item.endCol + 1;
    }

    // Pad trailing columns up to colCount
    while (colCursor < colCount) {
      cells.push({
        startCol: colCursor,
        endCol: colCursor,
        span: 1,
        segs: [],
      });
      colCursor++;
    }

    return new TableRow({
      tableHeader: rowIdx === 0,
      children: cells.map((cellInfo) => {
        const anchorX = colAnchors[cellInfo.startCol].center;
        const cellTop = rowInfo.y - rowInfo.maxFontSize;
        const cellBot = rowInfo.y + 4;
        const detectedBg = findBackgroundShading(
          bgBoxes,
          anchorX,
          cellTop,
          anchorX + 40,
          cellBot
        );

        const isHeader = rowIdx === 0;
        const fillHex = detectedBg || (isHeader ? "EFF6FF" : undefined);

        const cellRuns = [];
        for (const seg of cellInfo.segs) {
          for (const r of seg.runs) {
            cellRuns.push(
              new TextRun({
                text: (cellRuns.length ? " " : "") + r.text,
                bold: isHeader || r.isBold,
                italics: r.isItalic,
                font: r.font,
                size: Math.min(48, Math.max(18, r.fontSize * 2)),
                color: r.color || (isHeader ? "1E3A8A" : "111827"),
              })
            );
          }
        }

        const cellProps = {
          width: {
            size: Math.floor((100 / colCount) * cellInfo.span),
            type: WidthType.PERCENTAGE,
          },
          borders: cellBorders,
          shading: fillHex
            ? {
                type: ShadingType.SOLID,
                color: fillHex,
                fill: fillHex,
              }
            : undefined,
          children: [
            new Paragraph({
              spacing: { before: 20, after: 20 },
              children: cellRuns,
            }),
          ],
        };

        if (cellInfo.span > 1) {
          cellProps.columnSpan = cellInfo.span;
        }

        return new TableCell(cellProps);
      }),
    });
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows,
  });
}

function buildDocxElementsFromLines(
  lines,
  { detectTables, bodyFontSize, pageWidth, bgBoxes }
) {
  const elements = [];
  let tableBuffer = [];

  const flushTable = () => {
    if (tableBuffer.length === 0) return;

    if (tableBuffer.length >= 2) {
      const tableEl = buildAlignedTable(tableBuffer, bgBoxes);
      if (tableEl) {
        elements.push(tableEl);
        tableBuffer = [];
        return;
      }
    }

    for (const line of tableBuffer) {
      elements.push(
        new Paragraph({
          spacing: { before: 20, after: 40 },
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

    // Keep vertical spacing compact so extra blank lines don't creep into Word
    const verticalGap = prevLine ? Math.max(0, line.y - prevLine.y) : 12;
    const spacingBefore = verticalGap > bodyFontSize * 2.1 ? 90 : 20;
    const spacingAfter = verticalGap > bodyFontSize * 2.1 ? 60 : 30;

    const bgHex = findBackgroundShading(
      bgBoxes,
      line.minX,
      line.y - line.maxFontSize,
      line.maxRight,
      line.y + 4
    );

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

    const paragraphOpts = {
      alignment,
      spacing: { before: spacingBefore, after: spacingAfter },
      shading: bgHex
        ? {
            type: ShadingType.SOLID,
            color: bgHex,
            fill: bgHex,
          }
        : undefined,
    };

    if (line.maxFontSize >= bodyFontSize * 1.45) {
      elements.push(
        new Paragraph({
          ...paragraphOpts,
          heading: HeadingLevel.HEADING_1,
          children: buildTextRunsFromLine(line, Math.round(bodyFontSize * 1.5)),
        })
      );
    } else if (line.maxFontSize >= bodyFontSize * 1.2) {
      elements.push(
        new Paragraph({
          ...paragraphOpts,
          heading: HeadingLevel.HEADING_2,
          children: buildTextRunsFromLine(line, Math.round(bodyFontSize * 1.25)),
        })
      );
    } else {
      elements.push(
        new Paragraph({
          ...paragraphOpts,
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

    perPageData.forEach(({ runs, pageWidth, bgBoxes }, index) => {
      const orderedRuns = orderRunsInReadingOrder(runs, pageWidth);
      const lines = groupIntoLines(orderedRuns);
      const pageElements = buildDocxElementsFromLines(lines, {
        detectTables: detectTablesEl.checked,
        bodyFontSize,
        pageWidth,
        bgBoxes,
      });
      children.push(...pageElements);

      if (pageBreaksEl.checked && index < perPageData.length - 1) {
        children.push(
          new Paragraph({
            spacing: { before: 0, after: 0 },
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