export const clean = (v = "") => String(v).replace(/\s+/g, " ").trim();

export function hasCompoundFileHeader(buffer) {
  const bytes = new Uint8Array(buffer || 0);
  const signature = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
  return signature.every((value, index) => bytes[index] === value);
}

const normalizeHeader = (value = "") => String(value || "").replace(/^[*\s]+|[*\s]+$/g, "").trim().toLowerCase();

const findQaHeaderRow = (rows = []) => {
  for (let rowIdx = 0; rowIdx < rows.length; rowIdx += 1) {
    const row = rows[rowIdx] || [];
    let qIdx = -1;
    const rCols = [];
    let cIdx = -1;
    for (let colIdx = 0; colIdx < row.length; colIdx += 1) {
      const raw = String(row[colIdx] ?? "").trim();
      const stripped = raw.replace(/^[*\s]+|[*\s]+$/g, "").trim();
      const lower = stripped.toLowerCase();
      if (lower === "question") {
        qIdx = colIdx;
      } else if (lower.includes("response")) {
        rCols.push({ colIdx, label: stripped || "Response" });
      } else if (lower === "comments") {
        cIdx = colIdx;
      }
    }
    if (qIdx >= 0) return { rowIdx, qIdx, rCols, cIdx };
  }
  return null;
};

const isRepeatedQaHeaderRow = (question = "", responses = [], comments = "") => {
  if (normalizeHeader(question) !== "question") return false;
  const responseValues = responses.map((resp) => normalizeHeader(resp.value));
  return responseValues.some((value) => value.includes("response")) || normalizeHeader(comments) === "comments";
};

const isSectionOnlyQaRow = (question = "", responses = [], comments = "") => {
  if (responses.some((resp) => String(resp.value || "").trim()) || String(comments || "").trim()) return false;
  const q = String(question || "").trim();
  if (!q || q.includes("?")) return false;
  if (/^please respond to the following confirmation table\b/i.test(q)) return true;
  const words = q.match(/[A-Za-z0-9]+/g) || [];
  return words.length > 0 && words.length <= 4;
};

const fillMergedRows = (rows, merges = []) => {
  if (!Array.isArray(merges) || !merges.length) return rows;
  const nextRows = rows.map((row) => [...row]);
  for (const merge of merges) {
    const start = merge.s || merge.start || {}; // xlsx may use s/e or start/end
    const end = merge.e || merge.end || {};
    const value = nextRows[start.r]?.[start.c];
    if (value === undefined || value === "") continue;
    for (let rowIdx = start.r; rowIdx <= end.r; rowIdx += 1) {
      for (let colIdx = start.c; colIdx <= end.c; colIdx += 1) {
        if (rowIdx === start.r && colIdx === start.c) continue;
        nextRows[rowIdx] = nextRows[rowIdx] || [];
        if (nextRows[rowIdx][colIdx] === undefined || nextRows[rowIdx][colIdx] === "") {
          nextRows[rowIdx][colIdx] = value;
        }
      }
    }
  }
  return nextRows;
};

const extractWorksheetComments = (worksheet) => {
  if (!worksheet || typeof worksheet !== "object") return new Map();
  const comments = new Map();

  const addComment = (ref, text) => {
    if (!ref || !text) return;
    const address = ref.match(/^([A-Z]+)(\d+)$/i);
    if (!address) return;
    const rowIdx = Number(address[2]) - 1;
    const colIdx = address[1]
      .toUpperCase()
      .split("")
      .reduce((sum, letter) => sum * 26 + (letter.charCodeAt(0) - 64), 0) - 1;
    const value = String(text || "").trim();
    if (!value) return;
    const key = `${rowIdx},${colIdx}`;
    const existing = comments.get(key);
    if (existing && existing.split("; ").includes(value)) return;
    comments.set(key, existing ? `${existing}; ${value}` : value);
  };

  const extractTextFromComment = (comment) => {
    if (!comment) return "";
    if (typeof comment === "string") return comment.trim();
    if (typeof comment.t === "string") return comment.t.trim();
    if (Array.isArray(comment.r)) {
      return comment.r
        .map((part) => String(part?.t || part?.text || "").trim())
        .filter(Boolean)
        .join("");
    }
    return String(comment?.text || "").trim();
  };

  const addCommentEntry = (commentEntry) => {
    if (!commentEntry) return;
    const ref = commentEntry.ref || commentEntry.R || commentEntry.r;
    const text = extractTextFromComment(commentEntry);
    addComment(ref, text);
  };

  if (worksheet["!comments"]) {
    if (Array.isArray(worksheet["!comments"])) {
      for (const commentEntry of worksheet["!comments"]) {
        addCommentEntry(commentEntry);
      }
    } else if (typeof worksheet["!comments"] === "object") {
      for (const commentEntry of Object.values(worksheet["!comments"])) {
        addCommentEntry(commentEntry);
      }
    }
  }

  for (const key of Object.keys(worksheet)) {
    if (key.startsWith("!")) continue;
    const cell = worksheet[key];
    if (!cell || !Array.isArray(cell.c) || !cell.c.length) continue;
    const text = cell.c
      .map(extractTextFromComment)
      .filter(Boolean)
      .join("; ");
    addComment(key, text);
  }

  return comments;
};

const renderStructuredQaSheet = (rows, sheetName, cellComments = new Map()) => {
  const header = findQaHeaderRow(rows);
  if (!header) return null;
  const { rowIdx, qIdx, rCols, cIdx } = header;
  const dataRows = rows.slice(rowIdx + 1);
  const maxCol = Math.max(qIdx, ...rCols.map((col) => col.colIdx), cIdx >= 0 ? cIdx : qIdx) + 1;
  const lines = [];
  let itemNum = 0;

  for (let rowIndex = 0; rowIndex < dataRows.length; rowIndex += 1) {
    const row = dataRows[rowIndex];
    const padded = Array.from({ length: maxCol }, (_, idx) => String(row[idx] ?? "").trim());
    const question = padded[qIdx] || "";
    const responses = rCols.map(({ colIdx, label }) => ({ label, value: padded[colIdx] || "" }));
    const comments = cIdx >= 0 ? padded[cIdx] || "" : "";
    const cellCommentValues = [];

    const questionCellComment = cellComments.get(`${rowIdx + 1 + rowIndex},${qIdx}`);
    if (questionCellComment) cellCommentValues.push(questionCellComment);

    responses.forEach(({ colIdx }) => {
      const responseComment = cellComments.get(`${rowIdx + 1 + rowIndex},${colIdx}`);
      if (responseComment) cellCommentValues.push(responseComment);
    });

    if (comments) cellCommentValues.push(comments);
    const mergedComments = cellCommentValues.join("; ").trim();

    if (isRepeatedQaHeaderRow(question, responses, comments)) continue;
    if (isSectionOnlyQaRow(question, responses, comments)) continue;

    const allValues = [question, ...responses.map((resp) => resp.value), mergedComments];
    if (!allValues.some(Boolean)) continue;

    itemNum += 1;
    const block = [`Q${itemNum}: ${question || "(no question text)"}`];
    responses.forEach((resp) => {
      block.push(`${resp.label}: ${resp.value || "(no response)"}`);
    });
    block.push(`Comments: ${mergedComments || "(none)"}`);
    lines.push(`---\n${block.join("\n")}`);
  }

  return lines.length ? `## ${sheetName}\n${lines.join("\n")}` : null;
};

const canonicalizeSheetRows = (sheetRows) => {
  if (!Array.isArray(sheetRows)) return [];
  const maxCols = Math.max(0, ...sheetRows.map((row) => (Array.isArray(row) ? row.length : 0)));
  return sheetRows.map((row) => {
    const normalized = Array.isArray(row) ? [...row] : [];
    return Array.from({ length: maxCols }, (_, idx) => {
      const value = normalized[idx];
      if (value === null || value === undefined) return "";
      return String(value).trim();
    });
  });
};

export async function parseUploadedFile(file) {
  const name = file?.name || "Uploaded file";
  const ext = name.split(".").pop()?.toLowerCase();
  if (["xlsx", "xls", "xlsm", "csv"].includes(ext)) {
    try {
      const XLSX = await import("xlsx");
      const buffer = await file.arrayBuffer();

      if (["xlsx", "xlsm"].includes(ext) && hasCompoundFileHeader(buffer)) {
        return {
          name,
          ext,
          sheetNames: [],
          text: `${name}\nLocal parser deferred this spreadsheet to the backend because it uses a compound-file container that may require a password or specialized Office parsing.`,
          sheets: [],
          unsupported: true,
        };
      }

      const workbook = XLSX.read(new Uint8Array(buffer), { type: "array", cellComments: true });
      const sheets = workbook.SheetNames.map((sheetName) => {
        const rawRows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1, blankrows: true, defval: "" });
        const rows = canonicalizeSheetRows(rawRows);
        const merges = workbook.Sheets[sheetName] && (workbook.Sheets[sheetName]["!merges"] || []);
        const mergedRows = fillMergedRows(rows, merges);
        const cellComments = extractWorksheetComments(workbook.Sheets[sheetName]);
        const structuredText = renderStructuredQaSheet(mergedRows, sheetName, cellComments);
        const text = structuredText || mergedRows.map((row) => row.map(clean).join(" | ")).join("\n");
        return { sheetName, rows: mergedRows, text, structured: Boolean(structuredText) };
      });
      return {
        name,
        ext,
        sheetNames: workbook.SheetNames,
        text: sheets.map((s) => `## ${s.sheetName}\n${s.text}`).join("\n\n"),
        sheets,
      };
    } catch (err) {
      const detail = String(err?.message || err || "Unknown parse error");
      return {
        name,
        ext,
        sheetNames: [],
        text: `${name}\nLocal parser could not open this spreadsheet (${detail}). Use backend extraction for this file.`,
        sheets: [],
        unsupported: true,
      };
    }
  }
  if (["txt", "md"].includes(ext)) return { name, ext, sheetNames: [], text: await file.text(), sheets: [] };
  return { name, ext, sheetNames: [], text: `${name}\nUnsupported local parser type: ${ext}. Use LLM/backend extraction for this file type.`, sheets: [], unsupported: true };
}

export async function parseUploadedFiles(files = []) {
  const parsedFiles = [];
  for (const file of files) {
    try {
      parsedFiles.push(await parseUploadedFile(file));
    } catch (err) {
      const name = file?.name || "Uploaded file";
      const ext = name.split(".").pop()?.toLowerCase() || "unknown";
      const detail = String(err?.message || err || "Unknown parse error");
      parsedFiles.push({
        name,
        ext,
        sheetNames: [],
        text: `${name}\nLocal parser failed (${detail}). Use backend extraction for this file.`,
        sheets: [],
        unsupported: true,
      });
    }
  }
  return { parsedFiles, rawText: parsedFiles.map((f) => `${f.name}\n${f.text}`).join("\n\n"), fileNames: parsedFiles.map((f) => f.name) };
}
