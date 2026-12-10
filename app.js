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

/**
 * Extracts positioned text runs from a single PDF page.
 * PDF coordinates have origin at bottom-left; we normalize y from top.
 */
async function extractPageRuns(page) {
  const viewport = page.getViewport({ scale: 1.0 });
  const textContent = await page.getTextContent();
  const runs = [];

  for (const item of textContent.items) {
    if (!("str" in item) || !item.str.trim()) continue;
    // transform = [a, b, c, d, tx, ty]
    const [, , , d, tx, ty] = item.transform;
    const fontSize = Math.max(8, Math.round(Math.abs(d) || item.height || 11));
    const x = tx;
    const y = viewport.height - ty;
    const fontName = (item.fontName || "").toLowerCase();
    const isBold = fontName.includes("bold") || fontName.includes("black");
    const isItalic = fontName.includes("italic") || fontName.includes("oblique");

    runs.push({
      text: item.str,
      x,
      y,
      fontSize,
      isBold,
      isItalic,
    });
  }

  return runs;
}

/**
 * Groups runs into horizontal lines based on y proximity, sorted left-to-right.
 */
function groupIntoLines(runs, yTolerance = 4) {
  const sorted = [...runs].sort((a, b) => {
    if (Math.abs(a.y - b.y) > yTolerance) return a.y - b.y;
    return a.x - b.x;
  });

  const lines = [];
  for (const run of sorted) {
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
  }

  return lines;
}

/**
 * Splits a line into horizontal cells if large horizontal gaps exist between runs.
 */
function lineToCells(line, gapThreshold = 26) {
  if (line.runs.length <= 1) {
    return [line.runs.map((r) => r.text).join("").trim()];
  }

  const cells = [];
  let current = [line.runs[0]];

  for (let i = 1; i < line.runs.length; i++) {
    const prev = line.runs[i - 1];
    const curr = line.runs[i];
    const approxPrevEnd = prev.x + prev.text.length * prev.fontSize * 0.45;
    const gap = curr.x - approxPrevEnd;

    if (gap > gapThreshold) {
      cells.push(current.map((r) => r.text).join(" ").replace(/\s+/g, " ").trim());
      current = [curr];
    } else {
      current.push(curr);
    }
  }

  cells.push(current.map((r) => r.text).join(" ").replace(/\s+/g, " ").trim());
  return cells.filter(Boolean);
}

/**
 * Converts consecutive multi-column lines into a Word Table when enabled.
 */
function buildDocxElementsFromLines(lines, { detectTables, bodyFontSize }) {
  const elements = [];
  let tableBuffer = [];

  const flushTable = () => {
    if (tableBuffer.length === 0) return;

    // Single row with 2 columns is often a margin/header artifact rather than a table
    if (tableBuffer.length < 2) {
      for (const rowCells of tableBuffer) {
        elements.push(
          new Paragraph({
            children: [new TextRun(rowCells.join("    "))],
          })
        );
      }
      tableBuffer = [];
      return;
    }

    const colCount = Math.max(...tableBuffer.map((r) => r.length));
    const cellBorders = {
      top: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
      left: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
      right: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
    };

    const rows = tableBuffer.map((rowCells, rowIdx) => {
      const padded = Array.from({ length: colCount }, (_, idx) => rowCells[idx] || "");
      return new TableRow({
        tableHeader: rowIdx === 0,
        children: padded.map(
          (cellText) =>
            new TableCell({
              width: { size: Math.floor(100 / colCount), type: WidthType.PERCENTAGE },
              borders: cellBorders,
              children: [
                new Paragraph({
                  children: [
                    new TextRun({
                      text: cellText,
                      bold: rowIdx === 0,
                      size: 20, // 10pt
                    }),
                  ],
                }),
              ],
            })
        ),
      });
    });

    elements.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows,
      })
    );
    elements.push(new Paragraph({ text: "" }));
    tableBuffer = [];
  };

  for (const line of lines) {
    const cells = detectTables ? lineToCells(line) : [line.runs.map((r) => r.text).join(" ")];
    const isTableCandidate = detectTables && cells.length >= 2;

    if (isTableCandidate) {
      tableBuffer.push(cells);
      continue;
    }

    flushTable();

    const fullText = line.runs
      .map((r) => r.text)
      .join(" ")
      .replace(/\s+/g, " ")
      .trim();
    if (!fullText) continue;

    // Heuristic heading detection based on relative font size
    if (line.maxFontSize >= bodyFontSize * 1.45) {
      elements.push(
        new Paragraph({
          text: fullText,
          heading: HeadingLevel.HEADING_1,
        })
      );
    } else if (line.maxFontSize >= bodyFontSize * 1.2) {
      elements.push(
        new Paragraph({
          text: fullText,
          heading: HeadingLevel.HEADING_2,
        })
      );
    } else {
      const runs = line.runs.map(
        (r) =>
          new TextRun({
            text: r.text,
            bold: r.isBold,
            italics: r.isItalic,
            size: Math.min(72, Math.max(16, r.fontSize * 2)), // half-points
          })
      );
      elements.push(new Paragraph({ children: runs }));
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
  // Delay revoking slightly for Safari download stability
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

    const perPageRuns = [];
    const flatRuns = [];

    for (let p = 1; p <= totalPages; p++) {
      setStatus(`Extracting page ${p} of ${totalPages}...`);
      const page = await pdf.getPage(p);
      const runs = await extractPageRuns(page);
      perPageRuns.push(runs);
      flatRuns.push(...runs);
    }

    const bodyFontSize = estimateBodyFontSize(flatRuns);
    const children = [];

    perPageRuns.forEach((runs, index) => {
      const lines = groupIntoLines(runs);
      const pageElements = buildDocxElementsFromLines(lines, {
        detectTables: detectTablesEl.checked,
        bodyFontSize,
      });
      children.push(...pageElements);

      if (pageBreaksEl.checked && index < perPageRuns.length - 1) {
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
    setStatus(`Done! Downloaded ${baseName}.docx (${totalPages} page(s) processed).`);
  } catch (err) {
    console.error(err);
    setStatus(`Conversion failed: ${err?.message || String(err)}`);
  } finally {
    convertBtn.disabled = false;
  }
});