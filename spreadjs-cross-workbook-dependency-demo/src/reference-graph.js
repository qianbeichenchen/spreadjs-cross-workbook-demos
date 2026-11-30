const SVG_NS = 'http://www.w3.org/2000/svg';
function svgElement(name, attributes = {}, text) {
    const element = document.createElementNS(SVG_NS, name);
    for (const [key, value] of Object.entries(attributes)) element.setAttribute(key, value);
    if (text !== undefined) element.textContent = text;
    return element;
}
function columnName(index) {
    let name = '';
    for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + (n - 1) % 26) + name;
    return name;
}
function address(info) {
    if (info.row === -1) return `${columnName(info.col)}:${columnName(info.col + (info.colCount || 1) - 1)}`;
    if (info.col === -1) return `${info.row + 1}:${info.row + (info.rowCount || 1)}`;
    const start = `${columnName(info.col)}${info.row + 1}`;
    return (info.rowCount || 1) === 1 && (info.colCount || 1) === 1 ? start
        : `${start}:${columnName(info.col + (info.colCount || 1) - 1)}${info.row + (info.rowCount || 1)}`;
}
const clip = (text, length) => text.length > length ? text.slice(0, length - 1) + '…' : text;

export function createReferenceGraph(workbooks, resolveSource, bookNames, expandBook) {
    const dialog = document.getElementById('reference-dialog');
    const canvas = document.getElementById('reference-canvas');
    const filter = document.getElementById('graph-filter');
    let references = [];
    let selectedId = null;
    let zoom = 1;

    function draw() {
        const nodes = new Map();
        const edges = [];
        const addNode = (key, info, layer, bookName, missing = false, filePath = '') => {
            const id = JSON.stringify([key || bookName, filePath, info.sheetName, info.row, info.col, info.rowCount || 1, info.colCount || 1, layer]);
            if (!nodes.has(id)) {
                const sheet = workbooks[key]?.getSheetFromName(info.sheetName);
                const isCell = info.row >= 0 && info.col >= 0 && (info.rowCount || 1) === 1 && (info.colCount || 1) === 1;
                const formula = isCell && sheet ? sheet.getFormula(info.row, info.col) : '';
                const value = isCell && sheet ? sheet.getValue(info.row, info.col) : null;
                nodes.set(id, { id, key, info, layer, bookName, filePath, missing: missing || !sheet, formula, value });
            }
            return nodes.get(id);
        };
        let totalEdges = 0;
        for (const ref of references) {
            const key = resolveSource(ref);
            if (filter.value && filter.value !== ref.name + '|' + (ref.filePath || '')) continue;
            for (const item of ref.items || []) {
                if (!item.target) continue;
                const destination = addNode(ref.targetId, item.target, 2, bookNames[ref.targetId]);
                const sources = Array.isArray(item.source) ? item.source : [item.source];
                for (const info of sources.filter(Boolean)) {
                    totalEdges++;
                    if (edges.length >= 120) continue;
                    const source = addNode(key, info, 1, ref.name, !key, ref.filePath || '');
                    edges.push({ from: source.id, to: destination.id, external: true });
                    // Expand one local precedent level. Ranges stay as ranges,
                    // including whole-row/column references; no cell explosion.
                    if (source.formula && !source.missing) {
                        const sheet = workbooks[key].getSheetFromName(info.sheetName);
                        for (const precedent of sheet.getPrecedents(info.row, info.col).slice(0, 8)) {
                            if (!workbooks[key].getSheetFromName(precedent.sheetName)) continue;
                            const input = addNode(key, precedent, 0, ref.name);
                            if (!edges.some(edge => edge.from === input.id && edge.to === source.id)) {
                                edges.push({ from: input.id, to: source.id, external: false });
                            }
                        }
                    }
                }
            }
        }
        const layers = [0, 1, 2].map(layer => [...nodes.values()].filter(node => node.layer === layer));
        if (selectedId && nodes.has(selectedId)) showDetails(nodes.get(selectedId));
        else if (selectedId) {
            selectedId = null;
            document.getElementById('graph-details').textContent = '引用已变化，请重新选择节点。';
        }
        const height = Math.max(440, ...layers.map(layer => layer.length * 112 + 110));
        canvas.setAttribute('viewBox', `0 0 1100 ${height}`);
        canvas.style.width = `${1100 * zoom}px`;
        canvas.style.height = `${height * zoom}px`;
        canvas.replaceChildren();
        const defs = svgElement('defs');
        const marker = svgElement('marker', { id: 'arrow', viewBox: '0 0 10 10', refX: 9, refY: 5, markerWidth: 5, markerHeight: 5, orient: 'auto-start-reverse' });
        marker.appendChild(svgElement('path', { d: 'M 0 0 L 10 5 L 0 10 z', fill: '#8d82ea' }));
        defs.appendChild(marker);
        canvas.appendChild(defs);
        ['01  源表输入', '02  外部源区域', '03  引用公式'].forEach((name, layer) => {
            canvas.appendChild(svgElement('text', { x: 35 + layer * 370, y: 34, class: 'graph-column-title' }, name));
        });
        for (const layer of layers) {
            layer.forEach((node, index) => {
                node.x = 25 + node.layer * 370;
                node.y = 70 + index * 112;
            });
        }
        const activeNodes = new Set(selectedId ? [selectedId] : []);
        if (selectedId) {
            // Highlight every connected segment of the selected reference chain.
            for (let pass = 0; pass < 3; pass++) {
                for (const edge of edges) if (activeNodes.has(edge.from) || activeNodes.has(edge.to)) {
                    activeNodes.add(edge.from); activeNodes.add(edge.to);
                }
            }
        }
        for (const edge of edges) {
            const from = nodes.get(edge.from), to = nodes.get(edge.to);
            const startX = from.x + 300, startY = from.y + 40, endX = to.x, endY = to.y + 40;
            const path = svgElement('path', {
                d: `M${startX},${startY} C${startX + 38},${startY} ${endX - 38},${endY} ${endX - 4},${endY}`,
                class: `graph-edge ${edge.external ? 'external-edge' : ''} ${selectedId && !activeNodes.has(edge.from) ? 'dimmed' : ''}`,
                'marker-end': 'url(#arrow)'
            });
            canvas.appendChild(path);
        }
        for (const node of nodes.values()) {
            const group = svgElement('g', {
                transform: `translate(${node.x},${node.y})`,
                class: `graph-node layer-${node.layer} ${node.missing ? 'missing' : ''} ${selectedId && !activeNodes.has(node.id) ? 'dimmed' : ''}`,
                role: 'button', tabindex: 0,
                'aria-label': `${node.bookName} ${node.info.sheetName}!${address(node.info)}`
            });
            group.appendChild(svgElement('rect', { width: 300, height: 82, rx: 12 }));
            group.appendChild(svgElement('circle', { cx: 18, cy: 20, r: 4, class: 'node-dot' }));
            group.appendChild(svgElement('text', { x: 30, y: 24, class: 'node-book' }, clip(node.bookName, 30)));
            group.appendChild(svgElement('text', { x: 16, y: 47, class: 'node-address' }, clip(`${node.info.sheetName}!${address(node.info)}`, 35)));
            const detail = node.missing ? '待关联 / 工作表不存在'
                : node.formula ? node.formula : node.value == null ? '数据区域' : `当前值  ${String(node.value)}`;
            group.appendChild(svgElement('text', { x: 16, y: 68, class: 'node-formula' }, clip(detail, 38)));
            group.appendChild(svgElement('title', {}, `${node.filePath || ''}${node.bookName}\n${node.info.sheetName}!${address(node.info)}\n${node.formula || ''}\n${node.value == null ? '' : '当前值：' + node.value}`));
            const select = () => { selectedId = node.id; showDetails(node); draw(); };
            group.addEventListener('click', select);
            group.addEventListener('keydown', event => { if (event.key === 'Enter' || event.key === ' ') { event.preventDefault(); select(); } });
            canvas.appendChild(group);
        }
        document.getElementById('graph-count').textContent = `${nodes.size} 个节点 · ${totalEdges} 条外部引用${edges.length >= 120 ? ' · 已限制展示数量' : ''}`;
        const empty = document.getElementById('graph-empty');
        empty.hidden = nodes.size > 0;
        document.getElementById('graph-zoom').textContent = `${Math.round(zoom * 100)}%`;
    }

    function showDetails(node) {
        const host = document.getElementById('graph-details');
        host.replaceChildren();
        const label = document.createElement('strong');
        label.textContent = `${node.filePath || ''}${node.bookName} · ${node.info.sheetName}!${address(node.info)}`;
        const formula = document.createElement('code');
        formula.textContent = node.formula || (node.missing ? '请在主页面关联源工作簿，并检查工作表名称。' : '源数据区域');
        const value = document.createElement('span');
        value.textContent = node.value == null ? '' : `当前值：${String(node.value)}`;
        host.append(label, formula, value);
        if (!node.missing) {
            const button = document.createElement('button');
            button.textContent = '定位到工作表 ↗';
            button.addEventListener('click', () => {
                expandBook(node.key);
                const workbook = workbooks[node.key];
                workbook.setActiveSheet(node.info.sheetName);
                const sheet = workbook.getActiveSheet();
                const row = Math.max(0, node.info.row), col = Math.max(0, node.info.col);
                sheet.setSelection(row, col, node.info.rowCount > 0 ? node.info.rowCount : 1, node.info.colCount > 0 ? node.info.colCount : 1);
                sheet.showCell(row, col, 0, 0);
                dialog.close();
                workbook.focus();
            });
            host.appendChild(button);
        }
    }

    document.getElementById('show-reference-graph').addEventListener('click', () => {
        dialog.showModal();
        draw();
    });
    document.getElementById('close-reference-graph').addEventListener('click', () => dialog.close());
    filter.addEventListener('change', () => { selectedId = null; draw(); });
    document.getElementById('zoom-in').addEventListener('click', () => { zoom = Math.min(1.5, zoom + .1); draw(); });
    document.getElementById('zoom-out').addEventListener('click', () => { zoom = Math.max(.5, zoom - .1); draw(); });
    document.getElementById('graph-reset').addEventListener('click', () => { zoom = 1; selectedId = null; draw(); });
    return {
        update(refs) {
            references = refs;
            const selected = filter.value;
            filter.replaceChildren(new Option('全部工作簿', ''));
            for (const ref of refs) filter.appendChild(new Option(ref.name, ref.name + '|' + (ref.filePath || '')));
            filter.value = [...filter.options].some(option => option.value === selected) ? selected : '';
            if (dialog.open) draw();
        }
    };
}
