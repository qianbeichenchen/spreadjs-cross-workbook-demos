import * as GC from '@grapecity-software/spread-sheets';
import { OpType } from '@grapecity-software/spread-sheets-collaboration-client';
import { createReferenceGraph } from './reference-graph.js';
import '../public/dependencies.css';

// Keep the original path in each identity so equally named files can be bound
// to different collaborative workbook slots.
const referenceId = ref => JSON.stringify([ref.name, ref.filePath || '']);
const viewOps = new Set([
    OpType.setActiveSheetId, OpType.setStartSheetIndex, OpType.setTabSelected,
    OpType.setSheetTabSelected, OpType.updateZoom, OpType.updateTopLeftPosition
]);

export function enableDependencies(workbooks, connectionByKey, roomPrefix) {
    const sourceKeys = ['book2', 'book3'];
    const storageKey = `spread-reference-bindings:${location.origin}:${roomPrefix}`;
    let bindings;
    try { bindings = JSON.parse(localStorage.getItem(storageKey) || '{}'); }
    catch { bindings = {}; }
    let refreshing = false;
    let frame = null;
    let previousReferences = new Map();
    const pendingSources = new Set();
    const graph = createReferenceGraph(workbooks, resolveSource);
    const target = workbooks.book1;

    function resolveSource(ref) {
        const explicit = bindings[referenceId(ref)];
        if (explicit === '') return null;
        if (sourceKeys.includes(explicit)) return explicit;
        if (ref.filePath) return null;
        return sourceKeys.find(key => `${key.replace('book', 'Book')}.xlsx`.toLowerCase() === ref.name.toLowerCase()) || null;
    }

    function discoverReferences() {
        if (!target) return [];
        // After replacing sheets, 19.1.4 can retain reference records belonging
        // to removed sheet objects (their target.sheetName is empty).
        return target.getExternalReferences(true)
            .map(ref => ({ ...ref, items: (ref.items || []).filter(item => target.getSheetFromName(item.target?.sheetName)) }))
            .filter(ref => ref.items.length > 0);
    }

    function missingSheets(ref) {
        const source = workbooks[resolveSource(ref)];
        if (!source) return [];
        const names = new Set();
        for (const item of ref.items || []) {
            for (const info of (Array.isArray(item.source) ? item.source : [item.source])) {
                if (info && !source.getSheetFromName(info.sheetName)) names.add(info.sheetName);
            }
        }
        return [...names];
    }

    function renderBindings(refs) {
        const host = document.getElementById('reference-bindings');
        host.replaceChildren();
        document.getElementById('reference-summary').textContent = refs.length
            ? `发现 ${refs.length} 个外部工作簿引用`
            : '当前工作簿没有外部引用';
        for (const ref of refs) {
            const label = document.createElement('label');
            label.className = 'reference-binding';
            const text = document.createElement('span');
            text.textContent = ref.name;
            text.title = `${ref.filePath || '无路径'} · ${(ref.items || []).length} 个引用项`;
            const select = document.createElement('select');
            select.setAttribute('aria-label', `${ref.name} ${ref.filePath || ''} 的数据源`);
            for (const [value, name] of [['', '待关联'], ['book2', 'Book2 · 收入底稿'], ['book3', 'Book3 · 应收底稿']]) {
                const option = document.createElement('option');
                option.value = value;
                option.textContent = name;
                select.appendChild(option);
            }
            const sourceKey = resolveSource(ref);
            const missing = missingSheets(ref);
            select.value = sourceKey || '';
            label.classList.toggle('unresolved', !sourceKey || missing.length > 0);
            if (missing.length) {
                text.textContent += ` · 缺少 ${missing.join('、')}（缓存值）`;
            }
            select.addEventListener('change', () => {
                bindings[referenceId(ref)] = select.value;
                try { localStorage.setItem(storageKey, JSON.stringify(bindings)); }
                catch (error) { console.warn('引用关联仅在本次页面中生效', error); }
                scheduleRefresh();
            });
            label.append(text, select);
            host.appendChild(label);
        }
    }

    function refreshExternalReferences(sourceKeysToUpdate = sourceKeys) {
        if (!target || refreshing) return;
        refreshing = true;
        try {
            const refs = discoverReferences();
            const nextReferences = new Map();
            const updates = [];
            for (const ref of refs) {
                const id = referenceId(ref);
                const key = resolveSource(ref);
                const signature = JSON.stringify([key, ref.items]);
                nextReferences.set(id, signature);
                // A formula can move to a different range in the same external file.
                if (key && (sourceKeysToUpdate.includes(key) || previousReferences.get(id) !== signature)) {
                    updates.push({ ref, key });
                }
            }

            const jsonByKey = new Map();
            if (updates.length) {
                target.suspendCalcService(false);
                try {
                    for (const { ref, key } of updates) {
                        if (!jsonByKey.has(key)) {
                            const source = workbooks[key];
                            source.calculate(GC.Spread.Sheets.CalculationType.regular);
                            jsonByKey.set(key, source.toJSON());
                        }
                        target.updateExternalReference(ref.name, jsonByKey.get(key), ref.filePath);
                    }
                } finally {
                    target.resumeCalcService(true);
                }
                console.log('整本外部源刷新完成', { sources: [...jsonByKey.keys()] });
            }
            previousReferences = nextReferences;
            const signature = JSON.stringify(refs.map(ref => [referenceId(ref), resolveSource(ref), missingSheets(ref), (ref.items || []).length]));
            if (document.getElementById('reference-bindings').dataset.signature !== signature) {
                renderBindings(refs);
                document.getElementById('reference-bindings').dataset.signature = signature;
            }
            graph.update(refs);
        } finally {
            refreshing = false;
        }
    }

    function scheduleRefresh(...sourceKeysToUpdate) {
        for (const key of sourceKeysToUpdate) pendingSources.add(key);
        if (!target || frame !== null) return;
        frame = requestAnimationFrame(() => {
            frame = null;
            const changedSources = [...pendingSources];
            pendingSources.clear();
            refreshExternalReferences(changedSources);
        });
    }

    document.getElementById('dependencies-toolbar').hidden = !target;
    document.getElementById('show-reference-graph').hidden = !target;
    if (target) {
        for (const [key, { sharedDoc }] of Object.entries(connectionByKey)) {
            const isTarget = key === 'book1';
            const changedSources = isTarget ? [] : [key];
            sharedDoc.on('op', ({ ops }) => {
                // Book1's external-cache updates are already applied by the collaboration binding.
                if (ops.some(({ type }) => !viewOps.has(type) && (!isTarget || type !== OpType.updateExternalReference))) {
                    scheduleRefresh(...changedSources);
                }
            });
            sharedDoc.on('restore', () => scheduleRefresh(...(isTarget ? sourceKeys : changedSources)));
        }
        window.addEventListener('storage', event => {
            if (event.key === storageKey) {
                try { bindings = JSON.parse(event.newValue || '{}'); }
                catch { bindings = {}; }
                scheduleRefresh();
            }
        });
        refreshExternalReferences();
    }
    return { discoverReferences, refreshExternalReferences, resolveSource };
}
