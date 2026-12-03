import * as GC from '@grapecity-software/spread-sheets';

export function parseCellAddress(text) {
    const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*)$/i.exec(text.trim());
    if (!match) throw new Error('请输入单个 A1 地址，例如 E6 或 $E$6。');
    const col = [...match[1].toUpperCase()].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0) - 1;
    const row = Number(match[2]) - 1;
    if (col >= 16384 || row >= 1048576) throw new Error('地址超出工作表支持的范围。');
    return { row, col };
}

export function formatCellAddress({ row, col }) {
    let name = '';
    for (let value = col + 1; value > 0; value = Math.floor((value - 1) / 26)) name = String.fromCharCode(65 + (value - 1) % 26) + name;
    return `${name}${row + 1}`;
}

const cellKey = cell => JSON.stringify([cell.bookId, cell.sheetName, cell.row, cell.col]);
const contains = (range, cell) => range.sheetName === cell.sheetName
    && (range.row === -1 || (cell.row >= range.row && cell.row < range.row + (range.rowCount ?? 1)))
    && (range.col === -1 || (cell.col >= range.col && cell.col < range.col + (range.colCount ?? 1)));

// Trace relationships only. A reachable formula need not produce a different value.
export function traceCellImpact(workbooks, references, resolveSource, source, targetBookId) {
    const sourceSheet = workbooks[source.bookId]?.getSheetFromName(source.sheetName);
    if (!sourceSheet || !workbooks[targetBookId]) throw new Error('请选择当前已加载的来源工作表和汇总工作簿。');
    if (source.row >= sourceSheet.getRowCount() || source.col >= sourceSheet.getColumnCount()) throw new Error('地址超出当前来源工作表的行列范围。');
    const warnings = new Set();
    const maxNodes = 10000, maxDepth = 200, maxFormulaChecks = 30000;
    const cells = new Map([[cellKey(source), source]]);
    const parents = new Map([[cellKey(source), null]]);
    const depths = new Map([[cellKey(source), 0]]);
    const edges = new Map([[cellKey(source), new Set()]]);
    const queue = [source], matches = [];
    let formulaChecks = 0;

    // Dynamic references can omit relationships from the component's dependency list.
    scan: for (const workbook of Object.values(workbooks)) for (const sheet of workbook.sheets) {
        const range = sheet.getUsedRange(GC.Spread.Sheets.UsedRangeType.formula);
        if (!range) continue;
        for (let row = range.row; row < range.row + range.rowCount; row++) for (let col = range.col; col < range.col + range.colCount; col++) {
            if (++formulaChecks > maxFormulaChecks) {
                warnings.add('公式检查达到上限，未能排除全部动态引用。');
                break scan;
            }
            if (/\b(?:INDIRECT|OFFSET)\s*\(/i.test(sheet.getFormula(row, col) || '')) {
                warnings.add('存在 INDIRECT / OFFSET 动态引用，结果可能不完整，不能据此跳过同步。');
            }
        }
    }
    if (references.some(reference => !resolveSource(reference))) warnings.add('存在未关联或不可见的外部来源，结果仅覆盖当前已加载的工作簿。');

    function add(next, from) {
        const key = cellKey(next), fromKey = cellKey(from);
        if (cells.has(key)) {
            edges.get(fromKey).add(key);
            return;
        }
        if (cells.size >= maxNodes || depths.get(fromKey) >= maxDepth) {
            warnings.add('依赖追踪达到数量或深度上限，结果可能不完整。');
            return;
        }
        const sheet = workbooks[next.bookId]?.getSheetFromName(next.sheetName);
        if (!sheet || next.row < 0 || next.col < 0 || next.row >= sheet.getRowCount() || next.col >= sheet.getColumnCount()) {
            warnings.add('部分依赖指向缺失工作表或无效地址。');
            return;
        }
        cells.set(key, next); parents.set(key, fromKey); depths.set(key, depths.get(fromKey) + 1); queue.push(next);
        edges.set(key, new Set()); edges.get(fromKey).add(key);
        if (next.bookId === targetBookId) {
            const path = [];
            for (let current = key; current !== null; current = parents.get(current)) path.push(cells.get(current));
            matches.push({ cell: next, path: path.reverse(), formula: sheet.getFormula(next.row, next.col) || '' });
        }
    }

    for (let index = 0; index < queue.length; index++) {
        const current = queue[index];
        const sheet = workbooks[current.bookId].getSheetFromName(current.sheetName);
        let dependents = [];
        try { dependents = sheet.getDependents(current.row, current.col) || []; }
        catch { warnings.add('组件未能返回部分单元格的从属关系。'); }
        for (const dependent of dependents) {
            const targetSheet = workbooks[current.bookId].getSheetFromName(dependent.sheetName);
            if (!targetSheet) { warnings.add('部分从属关系的工作表不可用。'); continue; }
            // Bound whole-row/column results by the cells that contain formulas.
            const used = dependent.row === -1 || dependent.col === -1 ? targetSheet.getUsedRange(GC.Spread.Sheets.UsedRangeType.formula) : null;
            const firstRow = dependent.row === -1 ? used?.row : dependent.row;
            const firstCol = dependent.col === -1 ? used?.col : dependent.col;
            const rowCount = dependent.row === -1 ? used?.rowCount : (dependent.rowCount ?? 1);
            const colCount = dependent.col === -1 ? used?.colCount : (dependent.colCount ?? 1);
            if (firstRow == null || firstCol == null || !rowCount || !colCount) continue;
            if (rowCount * colCount > maxNodes) { warnings.add('从属区域过大，结果可能不完整。'); continue; }
            for (let row = firstRow; row < firstRow + rowCount; row++) for (let col = firstCol; col < firstCol + colCount; col++) {
                add({ bookId: current.bookId, sheetName: dependent.sheetName, row, col }, current);
            }
        }
        for (const reference of references) {
            if (resolveSource(reference) !== current.bookId) continue;
            for (const item of reference.items || []) {
                const ranges = Array.isArray(item.source) ? item.source : [item.source];
                if (!ranges.some(range => range && contains(range, current))) continue;
                if (!item.target || !Number.isInteger(item.target.row) || !Number.isInteger(item.target.col)) {
                    warnings.add('部分外部引用未报告明确的目标地址。'); continue;
                }
                add({ bookId: reference.targetId, sheetName: item.target.sheetName, row: item.target.row, col: item.target.col }, current);
            }
        }
    }
    const incoming = new Map([...cells.keys()].map(key => [key, 0]));
    for (const targets of edges.values()) for (const key of targets) incoming.set(key, incoming.get(key) + 1);
    const acyclic = [...incoming].filter(([, count]) => count === 0).map(([key]) => key);
    for (let index = 0; index < acyclic.length; index++) for (const key of edges.get(acyclic[index])) {
        incoming.set(key, incoming.get(key) - 1);
        if (incoming.get(key) === 0) acyclic.push(key);
    }
    const cycleDetected = acyclic.length < cells.size;
    if (cycleDetected) warnings.add('检测到循环依赖；已去重终止循环，每个目标展示一条最短路径。');
    return { matches, warnings: [...warnings], cycleDetected, visitedCount: cells.size };
}
