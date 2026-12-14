import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';

export const ALLOWED_UNITS = [
  '元/(人*年）',
  '元/(人*月)',
  '台',
  '项',
  '月',
  '元/(台*月)',
  '元/月',
  '人',
  '套',
] as const;

export interface BoqRow {
  id: number;
  sourceRow: number;
  reviewCode: string;
  profCategory: string;
  specDetail: string;
  supplier: string;
  quantity: number;
  unit: string;
  unitNote?: string;
  unitInvalid?: boolean;
  unitPrice: number;
  rawUnitPrice: number;
  taxRate: number;
  remark: string;
}

export interface ParseResult {
  fileName: string;
  projectTitle: string;
  sheetName: string;
  rows: BoqRow[];
  rawTotal: number;
  roundedTotal: number;
  skippedCount: number;
  warnings: string[];
}

const UNIT_NORM_MAP = new Map<string, string>(
  ALLOWED_UNITS.map((u) => [u.replace(/（/g, '(').replace(/）/g, ')'), u])
);

function normalizeUnit(raw: unknown): { unit: string; note?: string; invalid?: boolean } {
  const s = String(raw ?? '').trim();
  if (!s) {
    return { unit: '', invalid: true, note: '原台帐单位为空' };
  }
  if ((ALLOWED_UNITS as readonly string[]).includes(s)) {
    return { unit: s };
  }
  const key = s.replace(/（/g, '(').replace(/）/g, ')');
  const mapped = UNIT_NORM_MAP.get(key);
  if (mapped) {
    return { unit: mapped, note: `已自动规范：${s} → ${mapped}` };
  }
  if (s === '人次') {
    return { unit: '人', note: '已自动映射：人次 → 人（不在系统下拉选项中）' };
  }
  return { unit: s, invalid: true, note: `单位「${s}」不在下拉选项中，请手动选择` };
}

function parseTaxRate(raw: unknown): number {
  if (raw === null || raw === undefined || raw === '') return 0;
  if (typeof raw === 'string') {
    const cleaned = raw.trim().replace('%', '');
    const num = Number(cleaned);
    if (Number.isNaN(num)) return 0;
    return num > 0 && num < 1 ? Math.round(num * 100) : Math.round(num);
  }
  const num = Number(raw);
  if (Number.isNaN(num)) return 0;
  return num > 0 && num < 1 ? Math.round(num * 100) : Math.round(num);
}

function toNumber(raw: unknown): number | null {
  if (raw === null || raw === undefined || raw === '') return null;
  const n = Number(raw);
  return Number.isFinite(n) ? n : null;
}

export async function parseLedgerFile(file: File, defaultReviewCode = ''): Promise<ParseResult> {
  const buf = await file.arrayBuffer();
  return parseLedgerBuffer(buf, file.name, defaultReviewCode);
}

export function parseLedgerBuffer(
  buf: ArrayBuffer,
  fileName: string,
  defaultReviewCode = ''
): ParseResult {
  const wb = XLSX.read(buf, { type: 'array' });
  const sheetName = wb.SheetNames.includes('工程量清单') ? '工程量清单' : wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: null });

  let headerRowIdx = -1;
  const cols = {
    prof: -1,
    spec: -1,
    supplier: -1,
    qty: -1,
    unit: -1,
    price: -1,
    tax: -1,
    remark: -1,
  };

  for (let r = 0; r < Math.min(matrix.length, 35); r++) {
    const row = matrix[r] || [];
    const texts = row.map((c) => String(c ?? '').replace(/\s+/g, ''));
    const profIdx = texts.findIndex((t) => t.includes('专业大类'));
    const qtyIdx = texts.findIndex((t) => t.startsWith('数量'));
    const priceIdx = texts.findIndex((t) => t.startsWith('单价') && !t.includes('目标'));
    if (profIdx !== -1 && qtyIdx !== -1 && priceIdx !== -1) {
      headerRowIdx = r;
      cols.prof = profIdx;
      cols.spec = texts.findIndex((t) => t.includes('规格型号') || t.includes('成本明细'));
      cols.supplier = texts.findIndex((t) => t.includes('供应商'));
      cols.qty = qtyIdx;
      cols.unit = texts.findIndex((t) => t.startsWith('单位'));
      cols.price = priceIdx;
      cols.tax = texts.findIndex((t) => t.includes('税票信息'));
      cols.remark = texts.findIndex((t) => t.startsWith('备注'));
      break;
    }
  }

  if (headerRowIdx === -1) {
    throw new Error('未能在「工程量清单」工作表中识别到表头（需包含“专业大类、数量、单价”列）。');
  }

  let projectTitle = fileName.replace(/\.(xlsm|xlsx|xls)$/i, '');
  for (let r = Math.max(0, headerRowIdx - 4); r < headerRowIdx; r++) {
    const row = matrix[r] || [];
    for (const cell of row) {
      const text = String(cell ?? '').trim();
      if (text.length > 6 && !text.startsWith('2.') && !text.includes('注意')) {
        projectTitle = text.replace(/（必改项）|\(必改项\)/g, '').trim();
        break;
      }
    }
  }

  const rows: BoqRow[] = [];
  const warnings: string[] = [];
  let rawTotal = 0;
  let roundedTotal = 0;
  let skippedCount = 0;

  for (let r = headerRowIdx + 1; r < matrix.length; r++) {
    const row = matrix[r] || [];
    const firstFew = row.slice(0, 6).map((c) => String(c ?? '').trim());
    if (firstFew.some((t) => t === '总计')) {
      break;
    }

    const profText = String(row[cols.prof] ?? '').trim();
    if (profText === '下拉菜单选择' || profText === '自动关联') {
      continue;
    }

    const qty = toNumber(row[cols.qty]);
    const rawPrice = toNumber(row[cols.price]);

    if (qty === null || qty === 0 || rawPrice === null || rawPrice === 0) {
      if (profText || String(row[cols.spec] ?? '').trim()) {
        skippedCount++;
      }
      continue;
    }

    const spec = cols.spec >= 0 ? String(row[cols.spec] ?? '').trim() : '';
    const supplier = cols.supplier >= 0 ? String(row[cols.supplier] ?? '').trim() : '';
    const unitInfo = normalizeUnit(cols.unit >= 0 ? row[cols.unit] : '');
    const roundedPrice = Math.round(rawPrice * 100) / 100;
    const taxRate = parseTaxRate(cols.tax >= 0 ? row[cols.tax] : 0);
    const remark = cols.remark >= 0 ? String(row[cols.remark] ?? '').trim() : '';

    if (unitInfo.note && (unitInfo.invalid || unitInfo.note.includes('映射'))) {
      warnings.push(`第 ${r + 1} 行（${spec || profText}）：${unitInfo.note}`);
    }

    rawTotal += qty * rawPrice;
    roundedTotal += qty * roundedPrice;

    rows.push({
      id: rows.length + 1,
      sourceRow: r + 1,
      reviewCode: defaultReviewCode.trim(),
      profCategory: profText,
      specDetail: spec,
      supplier,
      quantity: qty,
      unit: unitInfo.unit,
      unitNote: unitInfo.note,
      unitInvalid: unitInfo.invalid,
      unitPrice: roundedPrice,
      rawUnitPrice: rawPrice,
      taxRate,
      remark,
    });
  }

  if (rows.length === 0) {
    throw new Error('未解析到有效的工程量清单明细（数量和单价均需大于 0）。');
  }

  return {
    fileName,
    projectTitle,
    sheetName,
    rows,
    rawTotal: Math.round(rawTotal * 100) / 100,
    roundedTotal: Math.round(roundedTotal * 100) / 100,
    skippedCount,
    warnings,
  };
}

export async function exportReviewExcel(rows: BoqRow[], reviewCodeOverride?: string): Promise<Blob> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('1.工程量清单审核明细-工程量清单审核明细');

  const headers = [
    '审核编号',
    '专业大类',
    '规格型号/成本明细',
    '供应商',
    '数量',
    '单位',
    '单价（元）',
    '税票信息%',
    '备注',
  ];

  const headerRow = ws.addRow(headers);
  headerRow.height = 24;
  headerRow.eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC00000' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF999999' } },
      bottom: { style: 'thin', color: { argb: 'FF999999' } },
      left: { style: 'thin', color: { argb: 'FF999999' } },
      right: { style: 'thin', color: { argb: 'FF999999' } },
    };
  });

  const widths = [18, 22, 40, 26, 10, 16, 14, 12, 40];
  widths.forEach((w, i) => {
    ws.getColumn(i + 1).width = w;
  });

  rows.forEach((r) => {
    const code = reviewCodeOverride !== undefined ? reviewCodeOverride.trim() : r.reviewCode;
    const row = ws.addRow([
      code || null,
      r.profCategory,
      r.specDetail,
      r.supplier || null,
      r.quantity,
      r.unit,
      Math.round(r.unitPrice * 100) / 100,
      Math.round(r.taxRate),
      r.remark || null,
    ]);
    row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
      cell.alignment = { vertical: 'middle', wrapText: true };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF999999' } },
        bottom: { style: 'thin', color: { argb: 'FF999999' } },
        left: { style: 'thin', color: { argb: 'FF999999' } },
        right: { style: 'thin', color: { argb: 'FF999999' } },
      };
      if (colNumber === 7) {
        cell.numFmt = '0.00';
      } else if (colNumber === 8) {
        cell.numFmt = '0';
      }
    });
  });

  ws.views = [{ state: 'frozen', ySplit: 1 }];

  const unitSheet = wb.addWorksheet('hidden6-new_unit49ce24ea-8', { state: 'hidden' });
  ALLOWED_UNITS.forEach((u, idx) => {
    unitSheet.getCell(idx + 1, 1).value = u;
  });

  const logicalSheet = wb.addWorksheet('logicalname', { state: 'hidden' });
  logicalSheet.getCell(1, 1).value = '1.工程量清单审核明细-工程量清单审核明细';
  logicalSheet.getCell(1, 2).value = 'new_boq_review_list';
  logicalSheet.getCell(1, 3).value = 0;

  const maxValidationRow = Math.max(rows.length + 200, 215);
  for (let r = 2; r <= maxValidationRow; r++) {
    ws.getCell(r, 6).dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: [`'hidden6-new_unit49ce24ea-8'!$A$1:$A$${ALLOWED_UNITS.length}`],
      showErrorMessage: true,
      error: '单位只能选择下拉菜单中的选项',
    };
  }

  const outBuf = await wb.xlsx.writeBuffer();
  return new Blob([outBuf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}
