import * as GC from '@grapecity-software/spread-sheets';
import { OpType } from '@grapecity-software/spread-sheets-collaboration-client';

const formatFields = new Set(['style', 'styleProperty', 'styleName']);
const simpleFunctions = new Set(['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'COUNTBLANK', 'IF', 'IFS', 'IFERROR', 'IFNA', 'AND', 'OR', 'NOT', 'ABS', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'SUMIF', 'SUMIFS', 'COUNTIF', 'COUNTIFS']);

export function classifyChanges(workbook, ops) {
    if (!Array.isArray(ops) || !ops.length) return { kind: 'unknown', ranges: [] };
    const ranges = [];
    let onlyFormat = true;
    for (const op of ops) {
        if (op.type === OpType.setAxisSize) continue;
        if (op.type !== OpType.setRange || !op.payload?.rangeData
            || Object.keys(op.payload).some(key => key !== 'rangeData')) return { kind: 'unknown', ranges: [] };
        const fields = Object.keys(op.payload.rangeData);
        if (!fields.length || fields.some(field => field !== 'value' && !formatFields.has(field))) return { kind: 'unknown', ranges: [] };
        const sheetName = workbook.sheets.find(sheet => sheet.getId() === op.sheetId)?.name();
        if (!sheetName || !Number.isInteger(op.target?.row) || !Number.isInteger(op.target?.col)) return { kind: 'unknown', ranges: [] };
        if (fields.includes('value')) onlyFormat = false;
        ranges.push({ sheetName, ...op.target });
    }
    return { kind: onlyFormat ? 'format' : 'values', ranges };
}

function overlaps(a, b) {
    const interval = (start, count) => start === -1 ? [-Infinity, Infinity] : [start, start + (count ?? 1)];
    const [ar0, ar1] = interval(a.row, a.rowCount), [br0, br1] = interval(b.row, b.rowCount);
    const [ac0, ac1] = interval(a.col, a.colCount), [bc0, bc1] = interval(b.col, b.colCount);
    return a.sheetName === b.sheetName && ar0 < br1 && br0 < ar1 && ac0 < bc1 && bc0 < ac1;
}

// Backward footprint of exported values. Build on demand, not once per edited cell.
export function buildSourceFootprint(workbook, ranges) {
    const footprint = [...ranges], queue = [...ranges], visited = new Set();
    let conservative = false, checked = 0;
    for (let index = 0; index < queue.length; index++) {
        const range = queue[index];
        const sheet = workbook.getSheetFromName(range.sheetName);
        if (!sheet || !Number.isInteger(range.row) || !Number.isInteger(range.col)) { conservative = true; continue; }
        const used = sheet.getUsedRange(GC.Spread.Sheets.UsedRangeType.formula);
        if (!used) continue;
        const rowStart = range.row === -1 ? used.row : Math.max(range.row, used.row);
        const colStart = range.col === -1 ? used.col : Math.max(range.col, used.col);
        const rowEnd = range.row === -1 ? used.row + used.rowCount : Math.min(range.row + (range.rowCount ?? 1), used.row + used.rowCount);
        const colEnd = range.col === -1 ? used.col + used.colCount : Math.min(range.col + (range.colCount ?? 1), used.col + used.colCount);
        for (let row = rowStart; row < rowEnd; row++) for (let col = colStart; col < colEnd; col++) {
            const key = JSON.stringify([range.sheetName, row, col]);
            if (visited.has(key)) continue;
            if (++checked > 20000) return { ranges: footprint, conservative: true };
            visited.add(key);
            const formula = sheet.getFormula(row, col);
            if (!formula) continue;
            const functions = [...formula.matchAll(/\b([A-Z_][A-Z0-9_.]*)\s*\(/gi)].map(match => match[1].toUpperCase());
            if (functions.some(name => !simpleFunctions.has(name))) conservative = true;
            try {
                const precedents = sheet.getPrecedents(row, col) || [];
                for (const item of precedents) {
                    if (!workbook.getSheetFromName(item.sheetName)) { conservative = true; continue; }
                    footprint.push(item); queue.push(item);
                }
            } catch { conservative = true; }
        }
    }
    return { ranges: footprint, conservative };
}

export function mightAffectSource(footprint, change) {
    if (change.kind === 'unknown' || footprint.conservative) return true;
    if (change.kind === 'format') return false;
    return change.ranges.some(changed => footprint.ranges.some(range => overlaps(changed, range)));
}
