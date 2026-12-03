import { traceCellImpact, parseCellAddress, formatCellAddress } from './reference-analysis.js';

const SVG_NS = 'http://www.w3.org/2000/svg';
const svg = (name, attributes = {}, text) => {
    const element = document.createElementNS(SVG_NS, name);
    for (const [key, value] of Object.entries(attributes)) element.setAttribute(key, value);
    if (text !== undefined) element.textContent = text;
    return element;
};
function columnName(index) {
    let name = '';
    for (let value = index + 1; value > 0; value = Math.floor((value - 1) / 26)) name = String.fromCharCode(65 + (value - 1) % 26) + name;
    return name;
}
function address(info) {
    if (!info) return '未知区域';
    const rows = Math.max(1, info.rowCount || 1), cols = Math.max(1, info.colCount || 1);
    if (info.row < 0) return `${columnName(info.col)}:${columnName(info.col + cols - 1)}`;
    if (info.col < 0) return `${info.row + 1}:${info.row + rows}`;
    const first = `${columnName(info.col)}${info.row + 1}`;
    return rows === 1 && cols === 1 ? first : `${first}:${columnName(info.col + cols - 1)}${info.row + rows}`;
}
const clip = (value, max = 36) => value.length > max ? `${value.slice(0, max - 1)}…` : value;

export function createReferenceGraph(workbooks, resolveSource, bookNames, expandBook) {
    const dialog = document.getElementById('reference-dialog');
    const canvas = document.getElementById('reference-canvas');
    const filter = document.getElementById('graph-filter');
    const modeButton = document.getElementById('graph-mode');
    const moreButton = document.getElementById('graph-more');
    let references = [], view = 'overview', page = 0, zoom = 1, selected = null;
    const keys = Object.keys(workbooks);
    const bookFromName = id => bookNames[id] || id;

    const sourceBookSelect = document.getElementById('impact-source-book');
    const sourceSheetSelect = document.getElementById('impact-source-sheet');
    const targetBookSelect = document.getElementById('impact-target-book');
    const impactSummary = document.getElementById('impact-summary');
    const impactResults = document.getElementById('impact-results');
    const impactWarnings = document.getElementById('impact-warnings');
    let hasQuery = false, hasDefaultTarget = false;
    sourceBookSelect.replaceChildren(...keys.map(key => new Option(bookFromName(key), key)));
    targetBookSelect.replaceChildren(...keys.map(key => new Option(bookFromName(key), key)));
    function updateSourceSheets() {
        const previous = sourceSheetSelect.value;
        sourceSheetSelect.replaceChildren(...workbooks[sourceBookSelect.value].sheets.map(sheet => new Option(sheet.name(), sheet.name())));
        if ([...sourceSheetSelect.options].some(option => option.value === previous)) sourceSheetSelect.value = previous;
    }
    updateSourceSheets();
    sourceBookSelect.addEventListener('change', updateSourceSheets);
    function clearImpact() {
        impactResults.replaceChildren(); impactResults.hidden = true;
        impactWarnings.replaceChildren(); impactWarnings.hidden = true;
    }
    document.getElementById('impact-form').addEventListener('submit', event => {
        event.preventDefault(); clearImpact(); hasQuery = true;
        try {
            const source = { bookId: sourceBookSelect.value, sheetName: sourceSheetSelect.value, ...parseCellAddress(document.getElementById('impact-address').value) };
            const result = traceCellImpact(workbooks, references, resolveSource, source, targetBookSelect.value);
            const describe = cell => `${bookFromName(cell.bookId)} / ${cell.sheetName}!${formatCellAddress(cell)}`;
            impactSummary.textContent = result.matches.length
                ? `发现 ${result.matches.length} 个可能受影响的汇总单元格；每个目标展示一条最短路径。`
                : `未发现 ${describe(source)} 通往 ${bookFromName(targetBookSelect.value)} 的依赖路径。`;
            for (const warning of result.warnings) { const item = document.createElement('li'); item.textContent = warning; impactWarnings.append(item); }
            impactWarnings.hidden = !result.warnings.length;
            for (const match of result.matches.slice(0, 100)) {
                const item = document.createElement('li');
                const title = document.createElement('strong'); title.textContent = describe(match.cell);
                const route = document.createElement('code'); route.textContent = match.path.map(describe).join(' → ');
                const formula = document.createElement('span'); formula.textContent = match.formula ? `公式：${match.formula}` : '';
                item.append(title, route, formula); impactResults.append(item);
            }
            if (result.matches.length > 100) { const item = document.createElement('li'); item.textContent = '仅展示前 100 个目标；上方数量为本次查询命中的总数。'; impactResults.append(item); }
            impactResults.hidden = !result.matches.length;
        } catch (error) { impactSummary.textContent = error.message; }
    });

    function detailsFor() {
        const host = document.getElementById('graph-details'); host.replaceChildren();
        if (!selected) { host.textContent = '点击依赖线或引用节点，查看公式与取数单元格。'; return; }
        const { bookId, info, targetId, target } = selected;
        const sourceBook = workbooks[bookId];
        const targetBook = workbooks[targetId];
        const sourceSheet = sourceBook?.getSheetFromName(info?.sheetName);
        const targetSheet = target && targetBook?.getSheetFromName(target.sheetName);
        const title = document.createElement('strong');
        title.textContent = `${bookFromName(bookId) || '来源未关联'} · ${info?.sheetName || ''}!${address(info)}`;
        const formula = document.createElement('code');
        formula.textContent = targetSheet ? targetSheet.getFormula(target.row, target.col) || '外部区域引用' : '公式引用目标';
        const value = document.createElement('span');
        if (targetSheet) value.textContent = `当前值：${String(targetSheet.getValue(target.row, target.col) ?? '')}`;
        const button = document.createElement('button');
        button.textContent = '定位到源工作表';
        button.disabled = !sourceSheet;
        button.onclick = () => {
            expandBook(bookId);
            sourceBook.setActiveSheet(info.sheetName);
            const sheet = sourceBook.getActiveSheet();
            sheet.setSelection(Math.max(0, info.row), Math.max(0, info.col), Math.max(1, info.rowCount || 1), Math.max(1, info.colCount || 1));
            sheet.showCell(Math.max(0, info.row), Math.max(0, info.col), 0, 0);
            dialog.close(); sourceBook.focus();
        };
        host.append(title, formula, value, button);
    }

    function drawOverview(refs) {
        const pairs = new Map();
        const dependencies = new Map(keys.map(key => [key, new Set()]));
        for (const ref of refs) {
            const sourceId = resolveSource(ref);
            const pairKey = `${sourceId || `missing:${ref.name}`}|${ref.targetId}`;
            const pair = pairs.get(pairKey) || { sourceId, sourceName: ref.name, targetId: ref.targetId, count: 0 };
            pair.count += (ref.items || []).length; pairs.set(pairKey, pair);
            if (sourceId && dependencies.has(ref.targetId)) dependencies.get(ref.targetId).add(sourceId);
        }
        const depth = new Map(keys.map(key => [key, 0]));
        // Assign layers in dependency order; cyclic nodes stay in the final layer.
        const pending = new Set(keys);
        for (let pass = 0; pass < keys.length && pending.size; pass++) {
            for (const target of pending) if ([...dependencies.get(target)].every(source => !pending.has(source))) {
                depth.set(target, Math.max(0, ...[...dependencies.get(target)].map(source => depth.get(source) + 1)));
                pending.delete(target);
            }
        }
        const cycleLayer = Math.max(0, ...depth.values()) + 1;
        for (const key of pending) depth.set(key, cycleLayer);
        const layers = new Map();
        for (const key of keys) { const layer = depth.get(key) || 0; if (!layers.has(layer)) layers.set(layer, []); layers.get(layer).push(key); }
        const maxLayer = Math.max(0, ...layers.keys());
        const width = Math.max(820, (maxLayer + 1) * 330 + 90);
        const height = Math.max(400, ...[...layers.values()].map(items => items.length * 120 + 90));
        const positions = new Map();
        for (const [layer, items] of layers) items.forEach((key, index) => positions.set(key, { x: 35 + layer * 330, y: 55 + index * 120 }));
        canvas.setAttribute('viewBox', `0 0 ${width} ${height}`);
        canvas.style.width = `${width * zoom}px`; canvas.style.height = `${height * zoom}px`; canvas.replaceChildren();
        const defs = svg('defs');
        const marker = svg('marker', { id: 'overview-arrow', viewBox: '0 0 10 10', refX: 9, refY: 5, markerWidth: 5, markerHeight: 5, orient: 'auto' });
        marker.append(svg('path', { d: 'M0 0 L10 5 L0 10 z', fill: '#9b8bef' })); defs.append(marker); canvas.append(defs);
        for (const pair of pairs.values()) {
            const from = positions.get(pair.sourceId), to = positions.get(pair.targetId);
            if (!to) continue;
            const start = from ? { x: from.x + 260, y: from.y + 40 } : { x: 15, y: to.y + 40 };
            const end = { x: to.x, y: to.y + 40 };
            const path = svg('path', { d: `M${start.x},${start.y} C${start.x + 45},${start.y} ${end.x - 45},${end.y} ${end.x - 4},${end.y}`, class: 'graph-edge external-edge', 'marker-end': 'url(#overview-arrow)' });
            path.addEventListener('click', () => { filter.value = pair.targetId; view = 'details'; page = 0; draw(); });
            canvas.append(path);
            canvas.append(svg('text', { x: (start.x + end.x) / 2 - 28, y: (start.y + end.y) / 2 - 8, class: 'graph-link-count' }, `${pair.count} 个引用`));
        }
        for (const key of keys) {
            const point = positions.get(key); if (!point) continue;
            const incoming = [...pairs.values()].filter(pair => pair.targetId === key).reduce((sum, pair) => sum + pair.count, 0);
            const group = svg('g', { transform: `translate(${point.x},${point.y})`, class: 'graph-node layer-2', role: 'button', tabindex: 0, 'aria-label': bookFromName(key) });
            group.append(svg('rect', { width: 260, height: 82, rx: 12 }), svg('circle', { cx: 18, cy: 20, r: 4, class: 'node-dot' }));
            group.append(svg('text', { x: 30, y: 24, class: 'node-book' }, clip(bookFromName(key), 30)));
            group.append(svg('title', {}, bookFromName(key)));
            group.append(svg('text', { x: 16, y: 51, class: 'node-address' }, incoming ? `${incoming} 个外部公式引用` : '基础工作簿'));
            group.addEventListener('click', () => { filter.value = key; view = 'details'; page = 0; draw(); });
            group.addEventListener('keydown', event => { if (event.key === 'Enter' || event.key === ' ') { event.preventDefault(); group.click(); } });
            canvas.append(group);
        }
        const total = [...pairs.values()].reduce((sum, pair) => sum + pair.count, 0);
        document.getElementById('graph-count').textContent = `${keys.length} 本工作簿 · ${pairs.size} 条工作簿依赖 · ${total} 个单元格引用`;
        document.getElementById('graph-empty').hidden = pairs.size > 0;
        moreButton.hidden = true;
        document.getElementById('graph-prev').hidden = true;
        document.getElementById('graph-zoom').textContent = `${Math.round(zoom * 100)}%`;
        detailsFor();
    }

    function drawDetails(refs) {
        const selectedTarget = filter.value;
        const detailRefs = refs.filter(ref => !selectedTarget || ref.targetId === selectedTarget);
        const rows = [];
        for (const ref of detailRefs) for (const item of ref.items || []) {
            const sources = Array.isArray(item.source) ? item.source : [item.source];
            rows.push({ ref, item, sources: sources.filter(Boolean) });
        }
        const pageSize = 12;
        page = Math.min(page, Math.max(0, Math.ceil(rows.length / pageSize) - 1));
        const startIndex = page * pageSize, pageRows = rows.slice(startIndex, startIndex + pageSize);
        const width = 1160, height = Math.max(360, pageRows.length * 106 + 90);
        canvas.setAttribute('viewBox', `0 0 ${width} ${height}`); canvas.style.width = `${width * zoom}px`; canvas.style.height = `${height * zoom}px`; canvas.replaceChildren();
        const defs = svg('defs');
        const marker = svg('marker', { id: 'detail-arrow', viewBox: '0 0 10 10', refX: 9, refY: 5, markerWidth: 5, markerHeight: 5, orient: 'auto' });
        marker.append(svg('path', { d: 'M0 0 L10 5 L0 10 z', fill: '#9b8bef' })); defs.append(marker); canvas.append(defs);
        ['来源工作簿 / 区域', '目标工作簿 / 单元格公式'].forEach((label, index) => canvas.append(svg('text', { x: 45 + index * 590, y: 27, class: 'graph-column-title' }, label)));
        pageRows.forEach(({ ref, item, sources }, index) => {
            const y = 48 + index * 106;
            const sourceId = resolveSource(ref);
            const sourceText = sources.map(info => `${info.sheetName}!${address(info)}`).join('；') || '来源区域不可用';
            const source = svg('g', { transform: `translate(35,${y})`, class: `graph-node layer-1 ${sourceId ? '' : 'missing'}`, role: 'button', tabindex: 0 });
            source.append(svg('rect', { width: 470, height: 76, rx: 10 }), svg('circle', { cx: 16, cy: 18, r: 4, class: 'node-dot' }));
            source.append(svg('text', { x: 29, y: 22, class: 'node-book' }, clip(bookFromName(sourceId || ref.name), 54)));
            source.append(svg('text', { x: 14, y: 48, class: 'node-address' }, clip(sourceText, 52)));
            const targetSheet = workbooks[ref.targetId]?.getSheetFromName(item.target?.sheetName);
            const targetFormula = item.target && targetSheet ? targetSheet.getFormula(item.target.row, item.target.col) : '';
            const targetValue = item.target && targetSheet ? targetSheet.getValue(item.target.row, item.target.col) : null;
            const destination = svg('g', { transform: `translate(655,${y})`, class: 'graph-node layer-2', role: 'button', tabindex: 0 });
            destination.append(svg('rect', { width: 470, height: 76, rx: 10 }), svg('circle', { cx: 16, cy: 18, r: 4, class: 'node-dot' }));
            destination.append(svg('text', { x: 29, y: 22, class: 'node-book' }, clip(bookFromName(ref.targetId), 54)));
            destination.append(svg('text', { x: 14, y: 46, class: 'node-address' }, `${item.target?.sheetName || ''}!${item.target ? address(item.target) : ''}`));
            destination.append(svg('text', { x: 14, y: 65, class: 'node-formula' }, clip(targetFormula || (targetValue == null ? '目标引用' : `当前值：${targetValue}`), 62)));
            const path = svg('path', { d: `M510,${y + 38} C555,${y + 38} 600,${y + 38} 650,${y + 38}`, class: 'graph-edge external-edge', 'marker-end': 'url(#detail-arrow)' }); canvas.append(path, source, destination);
            const selectNode = () => { selected = { bookId: sourceId, info: sources[0], targetId: ref.targetId, target: item.target }; detailsFor(); };
            source.addEventListener('click', selectNode); destination.addEventListener('click', selectNode);
            for (const node of [source, destination]) node.addEventListener('keydown', event => {
                if (event.key === 'Enter' || event.key === ' ') { event.preventDefault(); selectNode(); }
            });
        });
        const totalPages = Math.max(1, Math.ceil(rows.length / pageSize));
        document.getElementById('graph-count').textContent = `${rows.length} 个引用项 · 第 ${page + 1}/${totalPages} 页`;
        document.getElementById('graph-empty').hidden = rows.length > 0;
        document.getElementById('graph-prev').hidden = page === 0 || rows.length <= pageSize;
        moreButton.hidden = startIndex + pageSize >= rows.length;
        moreButton.textContent = `下一页 · ${Math.min(startIndex + pageSize + 1, rows.length)}–${Math.min(startIndex + pageSize * 2, rows.length)}`;
        document.getElementById('graph-zoom').textContent = `${Math.round(zoom * 100)}%`;
        detailsFor();
    }

    function draw() {
        modeButton.textContent = view === 'overview' ? '查看单元格明细' : '返回依赖总览';
        view === 'overview' ? drawOverview(references) : drawDetails(references);
    }
    function fitOverview() {
        const viewport = canvas.parentElement;
        const box = canvas.viewBox.baseVal;
        zoom = Math.min(1, (viewport.clientWidth - 30) / box.width, (viewport.clientHeight - 40) / box.height);
        draw();
    }
    document.getElementById('show-reference-graph').addEventListener('click', () => { dialog.showModal(); draw(); if (view === 'overview') fitOverview(); });
    document.getElementById('close-reference-graph').addEventListener('click', () => dialog.close());
    modeButton.addEventListener('click', () => { view = view === 'overview' ? 'details' : 'overview'; zoom = 1; page = 0; selected = null; draw(); if (view === 'overview') fitOverview(); });
    filter.addEventListener('change', () => { view = 'details'; zoom = 1; page = 0; selected = null; draw(); });
    document.getElementById('graph-prev').addEventListener('click', () => { page = Math.max(0, page - 1); selected = null; draw(); });
    moreButton.addEventListener('click', () => { page++; selected = null; draw(); });
    document.getElementById('zoom-in').addEventListener('click', () => { zoom = Math.min(1.5, zoom + .1); draw(); });
    document.getElementById('zoom-out').addEventListener('click', () => { zoom = Math.max(.5, zoom - .1); draw(); });
    document.getElementById('graph-reset').addEventListener('click', () => { zoom = 1; page = 0; selected = null; view = 'overview'; filter.value = ''; draw(); fitOverview(); });
    return {
        update(refs) {
            references = refs;
            updateSourceSheets();
            if (!hasDefaultTarget && refs.length) {
                targetBookSelect.value = keys.find(key => refs.some(ref => ref.targetId === key) && !refs.some(ref => resolveSource(ref) === key)) || refs[0].targetId;
                sourceBookSelect.value = keys.find(key => key !== targetBookSelect.value) || keys[0];
                updateSourceSheets(); hasDefaultTarget = true;
            }
            if (hasQuery) {
                clearImpact(); hasQuery = false;
                impactSummary.textContent = '工作簿内容或引用关系已更新，请重新查询。';
            }
            const selected = filter.value;
            filter.replaceChildren(new Option('全部可见工作簿', ''));
            for (const key of keys) if (refs.some(ref => ref.targetId === key)) filter.append(new Option(bookFromName(key), key));
            filter.value = [...filter.options].some(option => option.value === selected) ? selected : '';
            if (dialog.open) draw();
        }
    };
}
