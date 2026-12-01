import * as GC from '@grapecity-software/spread-sheets';
import { createReferenceGraph } from './reference-graph.js';
import '../public/dependencies.css';

export function enableDependencies(workbooks, suite, user, api, expandBook) {
    let bindings = suite.bindings;
    const keys = Object.keys(workbooks);
    const names = Object.fromEntries(suite.books.map(book => [book.id, book.name]));
    const dirty = new Set(keys);
    let timer, refreshing = false, signatures = new Map(), lastRefs = [];
    const graph = createReferenceGraph(workbooks, resolveSource, names, expandBook);
    const bindingKey = ref => JSON.stringify([ref.targetId, ref.name, ref.filePath || '']);
    function resolveBook(ref) {
        const explicit = bindings[bindingKey(ref)];
        if (explicit !== undefined) return suite.books.some(book => book.id === explicit) ? explicit : null;
        const fileName = value => {
            const text = String(value || '').replaceAll('\\', '/');
            return (text.match(/\[([^\]]+\.xlsx)\]/i)?.[1] || text.split('/').at(-1) || '').replace(/^\[|\]$/g, '').toLowerCase();
        };
        const aliases = new Set([fileName(ref.name), fileName(ref.filePath)].filter(Boolean));
        const matches = suite.books.filter(book => book.id !== ref.targetId && aliases.has(fileName(book.name)));
        return matches.length === 1 ? matches[0].id : null;
    }
    function resolveSource(ref) { const id = resolveBook(ref); return keys.includes(id) ? id : null; }
    function discoverReferences() {
        return keys.flatMap(targetId => workbooks[targetId].getExternalReferences(true)
            .map(ref => ({ ...ref, targetId, items: (ref.items || []).filter(item => workbooks[targetId].getSheetFromName(item.target?.sheetName)) }))
            .filter(ref => ref.items.length));
    }
    function missingSheets(ref) {
        const workbook = workbooks[resolveSource(ref)];
        if (!workbook) return [];
        return [...new Set(ref.items.flatMap(item => (Array.isArray(item.source) ? item.source : [item.source]))
            .filter(Boolean).filter(source => !workbook.getSheetFromName(source.sheetName)).map(source => source.sheetName))];
    }
    let bindingSignature = '';
    function render(refs, blocked) {
        const signature = JSON.stringify([refs.map(ref => [bindingKey(ref), resolveSource(ref), missingSheets(ref), ref.items]), blocked]);
        if (signature !== bindingSignature) {
            bindingSignature = signature;
            const host = document.getElementById('reference-bindings'); host.replaceChildren();
            for (const ref of refs) {
                const label = document.createElement('label'); label.className = 'reference-binding';
                const text = document.createElement('span'); text.textContent = `${names[ref.targetId]} → ${ref.name}`;
                text.title = ref.filePath || '无路径';
                const select = document.createElement('select'); select.setAttribute('aria-label', `${names[ref.targetId]} 引用 ${ref.name} 的数据源`);
                select.append(new Option('待关联', ''));
                for (const book of suite.books) select.append(new Option(book.name, book.id));
                select.value = resolveBook(ref) || '';
                select.disabled = suite.books.find(book => book.id === ref.targetId).ownerId !== user.id;
                const missing = missingSheets(ref);
                label.classList.toggle('unresolved', !select.value || missing.length > 0);
                if (missing.length) text.textContent += `（缺少工作表：${missing.join('、')}）`;
                select.onchange = async () => {
                    select.disabled = true;
                    try {
                        const updated = await api('bindings', 'PUT', { bookId: ref.targetId, name: ref.name, filePath: ref.filePath || '', sourceId: select.value });
                        const access = updated.users.find(item => item.id === user.id)?.allowedBookIds || [];
                        if (access.slice().sort().join('|') !== user.allowedBookIds.slice().sort().join('|')) { location.reload(); return; }
                        updateBindings(updated.bindings);
                    }
                    catch (error) { console.error(error); document.getElementById('dependency-message').textContent = error.message; }
                    finally { bindingSignature = ''; schedule(); }
                };
                label.append(text, select); host.append(label);
            }
        }
        const unresolved = refs.filter(ref => !resolveSource(ref) || missingSheets(ref).length).length;
        document.getElementById('reference-summary').textContent = `${keys.length} 个工作簿 · ${refs.length} 个外部链接`;
        document.getElementById('dependency-message').textContent = blocked.length
            ? `检测到循环依赖，暂停刷新相关工作簿：${blocked.map(key => names[key]).join('、')}`
            : unresolved ? `${unresolved} 个链接未完整关联，相关公式可能显示缓存值或错误值` : '引用已关联 · 自动计算';
        graph.update(refs);
    }
    function refreshExternalReferences(changed = keys) {
        if (refreshing) { changed.forEach(key => dirty.add(key)); return; }
        refreshing = true;
        try {
            const refs = discoverReferences(); lastRefs = refs;
            const dependencies = new Map(keys.map(key => [key, new Set()]));
            const downstream = new Map(keys.map(key => [key, new Set()]));
            for (const ref of refs) {
                const source = resolveSource(ref);
                if (source) { dependencies.get(ref.targetId).add(source); downstream.get(source).add(ref.targetId); }
            }
            const remaining = new Map(keys.map(key => [key, dependencies.get(key).size]));
            const queue = keys.filter(key => !remaining.get(key)), order = [];
            for (let i = 0; i < queue.length; i++) {
                const key = queue[i]; order.push(key);
                for (const target of downstream.get(key)) { remaining.set(target, remaining.get(target) - 1); if (!remaining.get(target)) queue.push(target); }
            }
            const affected = new Set(changed);
            const nextSignatures = new Map();
            for (const key of keys) {
                const sig = JSON.stringify(refs.filter(ref => ref.targetId === key).map(ref => [bindingKey(ref), resolveSource(ref), ref.items]));
                nextSignatures.set(key, sig);
                if (signatures.get(key) !== sig) affected.add(key);
            }
            const spread = [...affected];
            for (let i = 0; i < spread.length; i++) for (const target of downstream.get(spread[i]) || []) if (!affected.has(target)) { affected.add(target); spread.push(target); }
            const jsonByKey = new Map();
            for (const key of order) {
                if (!affected.has(key)) continue;
                const target = workbooks[key];
                const updates = refs.filter(ref => ref.targetId === key && resolveSource(ref) && !missingSheets(ref).length);
                if (updates.length) {
                    target.suspendCalcService(false);
                    try {
                        for (const ref of updates) {
                            const sourceId = resolveSource(ref);
                            if (!jsonByKey.has(sourceId)) { workbooks[sourceId].calculate(GC.Spread.Sheets.CalculationType.regular); jsonByKey.set(sourceId, workbooks[sourceId].toJSON()); }
                            target.updateExternalReference(ref.name, jsonByKey.get(sourceId), ref.filePath, false);
                        }
                    } finally { target.resumeCalcService(true); }
                } else target.calculate(GC.Spread.Sheets.CalculationType.regular);
            }
            signatures = nextSignatures;
            render(refs, keys.filter(key => !order.includes(key)));
        } finally { refreshing = false; }
    }
    function schedule(key) {
        if (key) dirty.add(key);
        clearTimeout(timer);
        timer = setTimeout(() => { const changed = [...dirty]; dirty.clear(); refreshExternalReferences(changed); }, 40);
    }
    function updateBindings(next) { bindings = next; keys.forEach(key => dirty.add(key)); schedule(); }
    refreshExternalReferences();
    return { schedule, refreshExternalReferences, discoverReferences, resolveSource, updateBindings, get references() { return lastRefs; } };
}
