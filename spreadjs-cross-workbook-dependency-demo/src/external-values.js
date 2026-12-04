import * as GC from '@grapecity-software/spread-sheets';

export const MAX_REFERENCE_CELLS = 100000;

function valueKey(value) {
    if (value instanceof Date) return `date:${value.getTime()}`;
    if (value instanceof GC.Spread.CalcEngine.CalcError) return `error:${value.toString()}`;
    if (['string', 'number', 'boolean'].includes(typeof value)) return `${typeof value}:${String(value)}`;
    throw new Error('引用单元格包含暂不支持的对象值');
}

export function sameReferenceValues(previous, next) {
    return !!previous && previous.size === next.size && [...next].every(([key, value]) => previous.get(key) === value);
}

// Only export values from explicitly reported source ranges; never serialize a workbook.
export function collectReferenceValues(workbook, reference) {
    const data = Object.create(null), values = new Map(), visited = new Set(), sheets = new Map();
    const items = reference.items || [];
    if (!items.length) throw new Error('组件未报告明确引用区域');
    for (const item of items) {
        const ranges = Array.isArray(item.source) ? item.source : [item.source];
        if (!ranges.length) throw new Error('组件未报告明确引用区域');
        for (const range of ranges) {
            if (!range || typeof range.sheetName !== 'string' || !Number.isInteger(range.row) || !Number.isInteger(range.col)
                || range.row < -1 || range.col < -1) throw new Error('组件未报告明确引用区域');
            const { sheetName, row, col, rowCount = 1, colCount = 1 } = range;
            if ((row !== -1 && (!Number.isInteger(rowCount) || rowCount < 1))
                || (col !== -1 && (!Number.isInteger(colCount) || colCount < 1))) throw new Error('引用区域无效');
            if (!sheets.has(sheetName)) {
                const sheet = workbook.getSheetFromName(sheetName);
                if (!sheet) throw new Error(`来源缺少工作表 ${sheetName}`);
                sheets.set(sheetName, { sheet, used: sheet.getUsedRange(GC.Spread.Sheets.UsedRangeType.data | GC.Spread.Sheets.UsedRangeType.formula) });
                data[sheetName] = Object.create(null);
            }
            const { sheet, used } = sheets.get(sheetName);
            if (!used) continue;
            const firstRow = row === -1 ? used.row : Math.max(row, used.row);
            const firstCol = col === -1 ? used.col : Math.max(col, used.col);
            const endRow = row === -1 ? used.row + used.rowCount : Math.min(row + rowCount, used.row + used.rowCount);
            const endCol = col === -1 ? used.col + used.colCount : Math.min(col + colCount, used.col + used.colCount);
            if (Math.max(0, endRow - firstRow) * Math.max(0, endCol - firstCol) > MAX_REFERENCE_CELLS) throw new Error(`引用范围超过 ${MAX_REFERENCE_CELLS} 格，请缩小引用区域`);
            for (let r = firstRow; r < endRow; r++) for (let c = firstCol; c < endCol; c++) {
                const key = JSON.stringify([sheetName, r, c]);
                if (visited.has(key)) continue;
                if (visited.size >= MAX_REFERENCE_CELLS) throw new Error(`引用范围超过 ${MAX_REFERENCE_CELLS} 格，请缩小引用区域`);
                visited.add(key);
                const value = sheet.getValue(r, c);
                if (value == null) continue;
                values.set(key, valueKey(value));
                (data[sheetName][r] ??= Object.create(null))[c] = value instanceof Date ? new Date(value.getTime()) : value;
            }
        }
    }
    for (const sheet of Object.values(data)) if (!Object.keys(sheet).length) sheet[0] = {};
    return { data, values, readCount: visited.size };
}
