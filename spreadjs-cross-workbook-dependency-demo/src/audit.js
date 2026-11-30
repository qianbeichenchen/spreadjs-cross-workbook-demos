import * as GC from '@grapecity-software/spread-sheets';

const kindNames = { edit: '数据变更', browse: '浏览轨迹', binding: '引用关联', start: '开始审计', stop: '停止审计' };
const operationNames = { setValue: '修改数值', setFormula: '修改公式', setStyle: '修改样式', addRows: '插入行', deleteRows: '删除行', addColumns: '插入列', deleteColumns: '删除列', clear: '清空内容' };
export function enableAudit(suite, user, api, workbooks, connections, expandBook) {
    let state = suite.audit, cursor = 0, loading = false;
    const records = new Map();
    const panel = document.getElementById('audit-panel');
    const button = document.getElementById('audit-toggle');
    function updateState(next) { state = next; button.textContent = state?.active ? '停止审计' : '开始审计'; document.getElementById('audit-state').textContent = state?.active ? '正在记录整套预算的用户操作' : '审计未启动 / 已停止'; }
    function render() {
        const filter = document.getElementById('audit-filter').value;
        const host = document.getElementById('audit-list'); host.replaceChildren();
        const list = [...records.values()].filter(item => !filter || item.kind === filter).sort((a, b) => b.seq - a.seq);
        document.getElementById('audit-count').textContent = `${records.size} 条记录`;
        for (const entry of list.slice(0, 200)) {
            const item = document.createElement('article'); item.className = 'audit-entry';
            const heading = document.createElement('strong'); heading.textContent = `${entry.userName || '系统'} · ${kindNames[entry.kind] || entry.kind}`;
            const time = document.createElement('small'); time.textContent = new Date(entry.time).toLocaleString('zh-CN', { hour12: false });
            const description = document.createElement('p');
            description.textContent = [entry.bookName, entry.action, entry.operations?.map(op => operationNames[op.operationName] || op.operationName).filter((value, index, all) => all.indexOf(value) === index).join('、'), entry.version ? `版本 ${entry.previousVersion} → ${entry.version}` : ''].filter(Boolean).join(' · ');
            const details = document.createElement('details'); const summary = document.createElement('summary'); summary.textContent = '查看详情';
            const pre = document.createElement('pre'); pre.textContent = JSON.stringify(entry, null, 2); details.append(summary, pre);
            item.append(heading, time, description);
            for (const change of (entry.changes || []).slice(0, 4)) {
                const line = document.createElement('p'); line.className = 'audit-change';
                line.textContent = `${change.path.join('.')}：${JSON.stringify(change.before)} → ${JSON.stringify(change.after)}`; item.append(line);
            }
            if (entry.changeCount > entry.changes?.length) { const note = document.createElement('p'); note.textContent = `共 ${entry.changeCount} 处变化，详情展示前 1000 处；完整操作保存在历史记录中。`; item.append(note); }
            const target = entry.operations?.find(op => op.target?.row >= 0 && op.target?.col >= 0)?.target;
            if (entry.bookId && target) {
                const locate = document.createElement('button'); locate.textContent = '定位';
                locate.onclick = () => { expandBook(entry.bookId); const workbook = workbooks[entry.bookId]; const sheet = workbook.sheets.find(sheet => sheet.getId() === target.sheetId) || workbook.getActiveSheet(); workbook.setActiveSheet(sheet.name()); sheet.setSelection(target.row, target.col, 1, 1); sheet.showCell(target.row, target.col, 0, 0); workbook.focus(); };
                item.append(locate);
            }
            item.append(details); host.append(item);
        }
        if (list.length > 200) { const note = document.createElement('p'); note.textContent = '侧栏展示最近 200 条，下载记录包含全部已加载记录。'; host.append(note); }
    }
    function receive(entry) { records.set(entry.seq, entry); render(); }
    async function load() {
        if (loading) return; loading = true;
        try {
            let next;
            do { next = await api(`audit?after=${cursor}`); updateState(next.audit); for (const entry of next.records) { records.set(entry.seq, entry); cursor = Math.max(cursor, entry.seq); } } while (next.hasMore);
            render();
        } finally { loading = false; }
    }
    document.getElementById('show-audit').onclick = () => { panel.hidden = !panel.hidden; if (!panel.hidden) load().catch(console.error); };
    document.getElementById('close-audit').onclick = () => { panel.hidden = true; };
    document.getElementById('audit-filter').onchange = render;
    button.onclick = async () => {
        button.disabled = true;
        try { await Promise.all(Object.values(connections).map(connection => connection.flush())); updateState(await api('audit', 'POST', { active: !state?.active })); panel.hidden = false; await load(); }
        catch (error) { document.getElementById('audit-state').textContent = error.message; }
        finally { button.disabled = false; }
    };
    document.getElementById('download-audit').onclick = async () => {
        await load(); const blob = new Blob([JSON.stringify([...records.values()].sort((a, b) => a.seq - b.seq), null, 2)], { type: 'application/json' });
        const link = document.createElement('a'); link.href = URL.createObjectURL(blob); link.download = `${suite.name}-审计记录.json`; link.click(); setTimeout(() => URL.revokeObjectURL(link.href), 1000);
    };
    function browse(bookId, action, detail) {
        if (!state?.active) return;
        api('browse', 'POST', { sessionId: state.id, eventId: crypto.randomUUID(), bookId, action, detail }).catch(console.error);
    }
    for (const [key, workbook] of Object.entries(workbooks)) {
        const host = document.getElementById(`${key}-panel`);
        let interactedAt = 0, scrollTimer;
        host.addEventListener('pointerdown', () => { interactedAt = Date.now(); });
        host.addEventListener('keydown', () => { interactedAt = Date.now(); });
        workbook.bind(GC.Spread.Sheets.Events.SelectionChanged, (_event, info) => {
            if (Date.now() - interactedAt < 1500) browse(key, '选择单元格', { sheetName: info.sheetName, selections: info.newSelections });
        });
        workbook.bind(GC.Spread.Sheets.Events.SheetTabClick, (_event, info) => browse(key, '切换工作表', { sheetName: info.sheetName }));
        host.addEventListener('wheel', () => {
            clearTimeout(scrollTimer);
            scrollTimer = setTimeout(() => { const sheet = workbook.getActiveSheet(); browse(key, '滚动工作表', { sheetName: sheet.name(), topRow: sheet.getViewportTopRow(1), leftColumn: sheet.getViewportLeftColumn(1) }); }, 350);
        }, { passive: true });
    }
    updateState(state); load().catch(console.error);
    return { updateState, receive, load, browse, records };
}
