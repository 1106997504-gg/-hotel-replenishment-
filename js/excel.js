const REQUIRED_HEADERS = {
  room: "房号",
  item: "物品名称",
  unit: "单位",
  quantity: "补货数量",
};

const OPTIONAL_HEADERS = {
  basis: "数量依据",
  reportedAt: "上报时间",
};

function normalizeHeader(value) {
  return String(value ?? "")
    .replace(/\s+/g, "")
    .replace(/[（）()]/g, "")
    .trim();
}

function normalizeText(value) {
  return String(value ?? "").trim();
}

function parseQuantity(value) {
  if (typeof value === "number") return value;
  const normalized = String(value ?? "").replace(/[,，\s件个瓶套条双把张卷支包台]/g, "");
  if (!normalized) return Number.NaN;
  return Number(normalized);
}

function parseRoom(value) {
  const text = String(value ?? "").trim();
  if (!/^\d{3,5}$/.test(text)) return null;
  return {
    text,
    number: Number(text),
    floor: text.length >= 4 ? Number(text.slice(0, 2)) : Number(text.at(0)),
  };
}

function dateToLocalIso(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function parseDateLike(value, fallbackYear = new Date().getFullYear()) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return dateToLocalIso(value);
  }

  if (typeof value === "number" && value > 20000) {
    const parts = XLSX.SSF.parse_date_code(value);
    if (parts?.y && parts?.m && parts?.d) {
      return `${parts.y}-${String(parts.m).padStart(2, "0")}-${String(parts.d).padStart(2, "0")}`;
    }
  }

  const text = normalizeText(value);
  let match = text.match(/(20\d{2})[-/.年](\d{1,2})[-/.月](\d{1,2})/);
  if (match) {
    return `${match[1]}-${match[2].padStart(2, "0")}-${match[3].padStart(2, "0")}`;
  }

  match = text.match(/(\d{1,2})月(\d{1,2})日/);
  if (match) {
    return `${fallbackYear}-${match[1].padStart(2, "0")}-${match[2].padStart(2, "0")}`;
  }

  return null;
}

function findHeaderRow(rows) {
  for (let index = 0; index < Math.min(rows.length, 30); index += 1) {
    const normalized = rows[index].map(normalizeHeader);
    const indexes = {};
    let complete = true;

    for (const [key, header] of Object.entries(REQUIRED_HEADERS)) {
      const columnIndex = normalized.indexOf(header);
      if (columnIndex === -1) {
        complete = false;
        break;
      }
      indexes[key] = columnIndex;
    }

    if (!complete) continue;

    for (const [key, header] of Object.entries(OPTIONAL_HEADERS)) {
      indexes[key] = normalized.indexOf(header);
    }

    return { rowIndex: index, indexes };
  }

  return null;
}

function extractBatchDate(workbook, filename) {
  const summarySheet = workbook.Sheets["补货清单"];
  if (summarySheet) {
    const fromF5 = parseDateLike(summarySheet.F5?.v);
    if (fromF5) return fromF5;

    const fromTitle = parseDateLike(
      summarySheet.A1?.w ?? summarySheet.A1?.v,
      new Date().getFullYear(),
    );
    if (fromTitle) return fromTitle;
  }

  const fromFilename = filename.match(/20\d{2}[-_.年]\d{1,2}[-_.月]\d{1,2}/);
  if (fromFilename) {
    const parsed = parseDateLike(fromFilename[0]);
    if (parsed) return parsed;
  }

  return dateToLocalIso(new Date());
}

async function hashText(text) {
  const bytes = new TextEncoder().encode(text);
  const digest = await crypto.subtle.digest("SHA-256", bytes);
  return [...new Uint8Array(digest)]
    .map((byte) => byte.toString(16).padStart(2, "0"))
    .join("");
}

export async function parseReplenishmentWorkbook(file) {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array", cellDates: true });
  const sheet = workbook.Sheets["房间明细"];
  const errors = [];
  const warnings = [];

  if (!sheet) {
    return {
      ok: false,
      errors: ["工作簿中缺少“房间明细”工作表。"],
      warnings: [],
      fileName: file.name,
    };
  }

  const rows = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    raw: true,
    defval: null,
    blankrows: false,
  });
  const header = findHeaderRow(rows);

  if (!header) {
    return {
      ok: false,
      errors: ["“房间明细”中未找到房号、物品名称、单位、补货数量这四列表头。"],
      warnings: [],
      fileName: file.name,
    };
  }

  const tasks = [];
  const seen = new Map();
  let basisMissing = 0;

  for (let index = header.rowIndex + 1; index < rows.length; index += 1) {
    const row = rows[index];
    if (!row || row.every((value) => value === null || String(value).trim() === "")) {
      continue;
    }

    const excelRow = index + 1;
    const room = parseRoom(row[header.indexes.room]);
    const item = normalizeText(row[header.indexes.item]);
    const unit = normalizeText(row[header.indexes.unit]);
    const quantity = parseQuantity(row[header.indexes.quantity]);

    if (!room) errors.push(`第 ${excelRow} 行：房号格式不正确。`);
    if (!item) errors.push(`第 ${excelRow} 行：物品名称为空。`);
    if (!unit) errors.push(`第 ${excelRow} 行：单位为空。`);
    if (!Number.isFinite(quantity) || quantity <= 0) {
      errors.push(`第 ${excelRow} 行：补货数量必须是正数。`);
    }
    if (!room || !item || !unit || !Number.isFinite(quantity) || quantity <= 0) {
      continue;
    }

    const taskKey = `${room.text}\u0001${item}`;
    if (seen.has(taskKey)) {
      errors.push(`第 ${excelRow} 行：房号 ${room.text} 的“${item}”重复出现。`);
      continue;
    }
    seen.set(taskKey, excelRow);

    const basis = header.indexes.basis >= 0
      ? normalizeText(row[header.indexes.basis])
      : "";
    if (!basis) basisMissing += 1;

    tasks.push({
      key: taskKey,
      room: room.text,
      roomNumber: room.number,
      floor: room.floor,
      item,
      unit,
      quantity,
      basis,
      reportedAt: header.indexes.reportedAt >= 0
        ? normalizeText(row[header.indexes.reportedAt])
        : "",
      sourceRow: excelRow,
    });
  }

  if (!tasks.length) {
    errors.push("没有读取到有效的补货物料记录。");
  }

  if (basisMissing) {
    warnings.push(`${basisMissing} 条记录没有数量依据，将按表内数量使用。`);
  }

  tasks.sort((a, b) => a.roomNumber - b.roomNumber || a.item.localeCompare(b.item, "zh-CN"));
  const batchDate = extractBatchDate(workbook, file.name);
  const stats = {
    roomCount: new Set(tasks.map((task) => task.room)).size,
    itemCount: new Set(tasks.map((task) => task.item)).size,
    taskCount: tasks.length,
    totalQuantity: tasks.reduce((sum, task) => sum + task.quantity, 0),
  };
  const hashInput = JSON.stringify({
    batchDate,
    tasks: tasks.map((task) => [
      task.room,
      task.item,
      task.unit,
      task.quantity,
    ]),
  });
  const id = await hashText(hashInput);

  return {
    ok: errors.length === 0,
    errors: errors.slice(0, 80),
    errorCount: errors.length,
    warnings,
    fileName: file.name,
    draft: errors.length === 0
      ? {
          id,
          batchDate,
          sourceName: file.name,
          importedAt: new Date().toISOString(),
          tasks,
          states: {},
          lastAction: null,
          stats,
          cloudId: null,
        }
      : null,
  };
}
