const columnName = index => {
    let name = '';
    for (let value = index + 1; value > 0; value = Math.floor((value - 1) / 26)) name = String.fromCharCode(65 + (value - 1) % 26) + name;
    return name;
};

function address(target) {
    if (!target || !Number.isInteger(target.row) || !Number.isInteger(target.col)) return '';
    if (target.row < 0 && target.col < 0) return '整张表';
    if (target.row < 0) return `${columnName(target.col)}:${columnName(target.col + Math.max(1, target.colCount || 1) - 1)}`;
    if (target.col < 0) return `${target.row + 1}:${target.row + Math.max(1, target.rowCount || 1)}`;
    const first = `${columnName(target.col)}${target.row + 1}`;
    const rows = Math.max(1, target.rowCount || 1), cols = Math.max(1, target.colCount || 1);
    if (rows === 1 && cols === 1) return first;
    return `${first}:${columnName(target.col + cols - 1)}${target.row + rows}`;
}

function shortValue(value) {
    if (value == null || value === '') return '空白';
    if (typeof value === 'string') return value.length > 100 ? `${value.slice(0, 99)}…` : value;
    const text = JSON.stringify(value);
    return !text ? '空白' : text.length > 100 ? `${text.slice(0, 99)}…` : text;
}

function resolveSheet(workbook, id) {
    return workbook?.sheets?.find(sheet => sheet.getId() === id);
}

function formulaSummary(value) {
    if (typeof value === 'string') return value;
    const info = value?.formulaInfo;
    if (!Array.isArray(info?.parts)) return '公式已更新';
    const parts = info.parts.map(part => {
        if (typeof part.text === 'string') return part.text;
        const ref = info.refs?.[part.ref];
        // Plain references have absolute row/column coordinates in native Ops.
        if (ref?.type === 0 && ref.row >= 0 && ref.col >= 0 && !ref.sheetId && !ref.sheetName) return address(ref);
        return null;
    });
    return parts.every(part => part !== null) ? `=${parts.join('')}` : '公式已更新';
}

function operationSummary(operation, bookId, workbooks) {
    const workbook = workbooks[bookId];
    const sheet = resolveSheet(workbook, operation.sheetId || operation.target?.sheetId);
    const sheetName = sheet?.name() || '工作表';
    const range = address(operation.target);
    const location = range ? `${sheetName}!${range}` : sheetName;
    const data = operation.payload?.rangeData || {};
    const parts = [];
    if (Object.prototype.hasOwnProperty.call(data, 'formula')) parts.push(`新公式：${formulaSummary(data.formula)}`);
    else if (Object.prototype.hasOwnProperty.call(data, 'value')) parts.push(`新值：${shortValue(data.value)}`);
    if (Object.prototype.hasOwnProperty.call(data, 'style') || Object.prototype.hasOwnProperty.call(data, 'styleProperty')) parts.push('调整区域样式');
    if (operation.payload?.data) {
        const cells = [];
        for (const [row, columns] of Object.entries(operation.payload.data)) for (const [col, cell] of Object.entries(columns || {})) {
            const cellAddress = address({ row: Number(row), col: Number(col) });
            if (Object.prototype.hasOwnProperty.call(cell, 'formula')) cells.push(`${cellAddress} 公式已更新`);
            else if (Object.prototype.hasOwnProperty.call(cell, 'value')) {
                const refs = operation.payload.refs?.value;
                const value = refs && Object.prototype.hasOwnProperty.call(refs, cell.value) ? refs[cell.value] : cell.value;
                cells.push(`${cellAddress} = ${shortValue(value)}`);
            }
            if ('style' in cell || 'styleProperty' in cell) cells.push(`${cellAddress} 调整样式`);
        }
        if (cells.length) parts.push(cells.join('；'));
    }
    if (!parts.length) {
        const labels = { clearRange: '清空区域', addRows: '插入行', deleteRows: '删除行', addColumns: '插入列', deleteColumns: '删除列' };
        parts.push(labels[operation.operationName] || `操作：${operation.operationName || '工作簿修改'}`);
    }
    return `${location} · ${parts.join('；')}`;
}

export function enableAudit(suite, user, api, workbooks, connections) {
    let state = suite.audit, cursor = 0, loading = false;
    const records = new Map();
    const panel = document.getElementById('audit-panel');
    const button = document.getElementById('audit-toggle');
    const allowed = new Set(suite.books.map(book => book.id));

    function updateState(next) {
        state = next;
        button.textContent = state?.active ? '停止审计' : '开始审计';
        document.getElementById('audit-state').textContent = state?.active ? '正在记录协同操作' : '审计未启动 / 已停止';
    }

    function visible(entry) { return entry.kind === 'edit' && allowed.has(entry.bookId); }
    function render() {
        const host = document.getElementById('audit-list'); host.replaceChildren();
        const list = [...records.values()].filter(visible).sort((a, b) => b.seq - a.seq);
        document.getElementById('audit-count').textContent = `${list.length} 条协同操作`;
        for (const entry of list.slice(0, 200)) {
            const item = document.createElement('article'); item.className = 'audit-entry';
            const heading = document.createElement('strong'); heading.textContent = `${entry.userName || '用户'} · ${new Date(entry.time).toLocaleString('zh-CN', { hour12: false })}`;
            const label = document.createElement('p'); label.className = 'audit-book'; label.textContent = `${entry.bookName} · 版本 ${entry.previousVersion} → ${entry.version}`;
            item.append(heading, label);
            const summaries = [...new Set((entry.operations || []).map(operation => operationSummary(operation, entry.bookId, workbooks)))];
            for (const summary of summaries.slice(0, 8)) {
                const detail = document.createElement('p'); detail.className = 'audit-change'; detail.textContent = summary; item.append(detail);
            }
            if (summaries.length > 8) {
                const more = document.createElement('details');
                const title = document.createElement('summary'); title.textContent = `展开其余 ${summaries.length - 8} 项变更`;
                more.append(title);
                for (const text of summaries.slice(8)) { const line = document.createElement('p'); line.className = 'audit-change'; line.textContent = text; more.append(line); }
                item.append(more);
            }
            host.append(item);
        }
        if (list.length > 200) {
            const note = document.createElement('p'); note.textContent = '侧栏展示最近 200 条；下载可导出全部已加载记录。'; host.append(note);
        }
    }

    function receive(entry) {
        if (!visible(entry)) return;
        records.set(entry.seq, entry); render();
    }

    async function load() {
        if (loading) return;
        loading = true;
        try {
            let next;
            do {
                next = await api(`audit?after=${cursor}`);
                updateState(next.audit);
                for (const entry of next.records) { if (visible(entry)) records.set(entry.seq, entry); }
                cursor = Math.max(cursor, next.nextCursor || 0);
            } while (next.hasMore);
            render();
        } finally { loading = false; }
    }

    document.getElementById('show-audit').onclick = () => { panel.hidden = !panel.hidden; if (!panel.hidden) load().catch(console.error); };
    document.getElementById('close-audit').onclick = () => { panel.hidden = true; };
    button.onclick = async () => {
        button.disabled = true;
        try {
            await Promise.all(Object.values(connections).map(connection => connection.flush()));
            updateState(await api('audit', 'POST', { active: !state?.active }));
            panel.hidden = false; await load();
        } catch (error) { document.getElementById('audit-state').textContent = error.message; }
        finally { button.disabled = false; }
    };
    document.getElementById('download-audit').onclick = async () => {
        await load();
        const simplified = [...records.values()].filter(visible).sort((a, b) => a.seq - b.seq).map(entry => ({
            user: entry.userName, time: entry.time, workbook: entry.bookName, version: entry.version,
            changes: (entry.operations || []).map(operation => operationSummary(operation, entry.bookId, workbooks))
        }));
        const blob = new Blob([JSON.stringify(simplified, null, 2)], { type: 'application/json' });
        const link = document.createElement('a'); link.href = URL.createObjectURL(blob); link.download = `${suite.name}-审计记录.json`; link.click();
        setTimeout(() => URL.revokeObjectURL(link.href), 1000);
    };
    updateState(state); load().catch(console.error);
    return { updateState, receive, load, records };
}
