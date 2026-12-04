import * as GC from '@grapecity-software/spread-sheets';
import { createReferenceGraph } from './reference-graph.js';
import { collectReferenceValues, sameReferenceValues } from './external-values.js';
import { buildSourceFootprint, classifyChanges, mightAffectSource } from './source-impact.js';
import { formatCellAddress } from './reference-analysis.js';


export function enableDependencies(workbooks, suite, user, api, expandBook) {
    let bindings = { ...suite.bindings };
    const keys = Object.keys(workbooks);
    const names = Object.fromEntries(suite.books.map(book => [book.id, book.name]));
    const dirty = new Set();
    const restored = new Set();
    const pendingOps = new Map(), footprintCache = new Map();
    let timer, refreshing = false, signatures = new Map(), lastRefs = [];
    const logPrefix = `[外链 ${user.id}]`;
    let refreshSequence = 0;
    const valueCache = new Map(), valueIssues = new Map();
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
        if (valueIssues.size) document.getElementById('dependency-message').textContent += ` · 外链暂未刷新：${[...valueIssues.values()].join('；')}`;
        graph.update(refs);
    }
    function refreshExternalReferences(changed = keys, restoredTargets = [], reason = '手动刷新', operations = new Map()) {
        if (refreshing) {
            changed.forEach(key => dirty.add(key));
            restoredTargets.forEach(key => restored.add(key));
            console.debug(`${logPrefix} 刷新中，合并待处理工作簿`, { changed: changed.map(key => names[key]) });
            return;
        }
        refreshing = true;
        const batchId = ++refreshSequence;
        const batchStarted = performance.now();
        let stage = '读取引用关系';
        let failedStage;
        console.groupCollapsed(`${logPrefix} 刷新 #${batchId} [${reason}] · ${changed.map(key => names[key]).join(', ')}`);
        try {
            const refs = discoverReferences(); lastRefs = refs;
            const referenceKeys = new Set(refs.map(bindingKey));
            for (const key of valueCache.keys()) if (!referenceKeys.has(key)) valueCache.delete(key);
            for (const key of valueIssues.keys()) if (!referenceKeys.has(key)) valueIssues.delete(key);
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
            const affected = new Set([...changed, ...restoredTargets]);
            const forceTargets = new Set(restoredTargets);
            const nextSignatures = new Map();
            const referenceChangedTargets = new Set();
            for (const ref of refs) {
                const key = bindingKey(ref);
                const signature = JSON.stringify([resolveSource(ref), ref.items, missingSheets(ref)]);
                nextSignatures.set(key, signature);
                if (signatures.get(key) !== signature) { affected.add(ref.targetId); referenceChangedTargets.add(ref.targetId); }
            }
            for (const key of changed) {
                const change = classifyChanges(workbooks[key], operations.get(key));
                if (change.kind === 'unknown') footprintCache.delete(key);
                const outgoing = refs.filter(ref => resolveSource(ref) === key);
                const ranges = outgoing.flatMap(ref => ref.items.flatMap(item => Array.isArray(item.source) ? item.source : [item.source])).filter(Boolean);
                const signature = JSON.stringify(ranges);
                let footprint = footprintCache.get(key);
                if (!footprint || footprint.signature !== signature) {
                    footprint = { ...buildSourceFootprint(workbooks[key], ranges), signature };
                    footprintCache.set(key, footprint);
                }
                if (!forceTargets.has(key) && !referenceChangedTargets.has(key) && !mightAffectSource(footprint, change)) {
                    affected.delete(key);
                    console.log(`${logPrefix} 修改未命中外链依赖，跳过取值`, { batchId, source: names[key], kind: change.kind });
                }
            }
            const completedSignatures = new Map([...signatures].filter(([key]) => nextSignatures.has(key)));
            const valueDirty = new Set(affected);
            const spread = [...affected];
            for (let i = 0; i < spread.length; i++) for (const target of downstream.get(spread[i]) || []) if (!affected.has(target)) { affected.add(target); spread.push(target); }
            console.log(`${logPrefix} 刷新计划`, {
                batchId, reason, changed: changed.map(key => names[key]), affected: [...affected].map(key => names[key]),
                order: order.map(key => names[key]), blocked: keys.filter(key => !order.includes(key)).map(key => names[key]), references: refs.length
            });
            const calculated = new Set();
            for (const key of order) {
                if (!affected.has(key)) continue;
                const target = workbooks[key];
                const candidates = refs.filter(ref => ref.targetId === key && resolveSource(ref) && !missingSheets(ref).length);
                const candidatesToRead = candidates.filter(ref => valueDirty.has(resolveSource(ref))
                    || forceTargets.has(key)
                    || signatures.get(bindingKey(ref)) !== nextSignatures.get(bindingKey(ref)));
                const skipped = candidates.filter(ref => !candidatesToRead.includes(ref));
                if (skipped.length) console.log(`${logPrefix} 跳过未变化来源`, { batchId, target: names[key], references: skipped.map(ref => ref.name) });
                const updates = [];
                for (const ref of candidatesToRead) {
                    const sourceId = resolveSource(ref), refKey = bindingKey(ref);
                    stage = `${names[sourceId]} 读取引用值`;
                    try {
                        if (!calculated.has(sourceId)) {
                            const started = performance.now();
                            workbooks[sourceId].calculate(GC.Spread.Sheets.CalculationType.minimal);
                            calculated.add(sourceId);
                            console.log(`${logPrefix} 源 calculate(minimal) 完成`, { batchId, source: names[sourceId], ms: +(performance.now() - started).toFixed(2) });
                        }
                        const started = performance.now();
                        const collected = collectReferenceValues(workbooks[sourceId], ref);
                        valueIssues.delete(refKey);
                        const mustInitialize = forceTargets.has(key) || signatures.get(refKey) !== nextSignatures.get(refKey);
                        const valuesChanged = !sameReferenceValues(valueCache.get(refKey), collected.values);
                        console.log(`${logPrefix} 引用值比较`, { batchId, source: names[sourceId], target: names[key], reference: ref.name, readCells: collected.readCount, valuesChanged, mustInitialize, ms: +(performance.now() - started).toFixed(2) });
                        if (mustInitialize || valuesChanged) updates.push({ ref, ...collected });
                    } catch (error) {
                        valueIssues.set(refKey, `${names[key]} → ${ref.name}：${error.message}`);
                        console.warn(`${logPrefix} 不支持自动取值，未调用 toJSON`, { batchId, reference: ref.name, error: error.message });
                    }
                }
                if (updates.length) {
                    const dirtyAddresses = new Set();
                    target.suspendCalcService(false);
                    try {
                        for (const { ref, data, values } of updates) {
                            const sourceId = resolveSource(ref);
                            stage = `${names[key]} updateExternalReference(${ref.name})`;
                            const started = performance.now();
                            target.updateExternalReference(ref.name, data, ref.filePath, false);
                            for (const item of ref.items) {
                                const address = `'${item.target.sheetName.replaceAll("'", "''")}'!${formatCellAddress(item.target)}`;
                                dirtyAddresses.add(address);
                            }
                            const updateReason = forceTargets.has(key) ? '目标快照恢复' : signatures.get(bindingKey(ref)) !== nextSignatures.get(bindingKey(ref)) ? '引用区域/关联初始化或变化' : '来源工作簿变化';
                            console.log(`${logPrefix} updateExternalReference 完成`, { batchId, source: names[sourceId], target: names[key], reference: ref.name, updateReason, items: ref.items.length, ms: +(performance.now() - started).toFixed(2) });
                        }
                        for (const address of dirtyAddresses) target.calculate(GC.Spread.Sheets.CalculationType.all, address);
                        console.log(`${logPrefix} 标记受影响的外链公式`, { batchId, target: names[key], cells: dirtyAddresses.size });
                    } catch (error) {
                        failedStage = stage;
                        throw error;
                    } finally {
                        stage = `${names[key]} resumeCalcService(false)`;
                        let started = performance.now();
                        target.resumeCalcService(false);
                        if (target.options.calculationMode === GC.Spread.Sheets.CalculationMode.manual) target.calculate(GC.Spread.Sheets.CalculationType.minimal);
                        calculated.add(key); valueDirty.add(key);
                        console.log(`${logPrefix} resumeCalcService(false) 完成`, { batchId, target: names[key], ms: +(performance.now() - started).toFixed(2) });
                        stage = `${names[key]} repaint`;
                        started = performance.now();
                        target.repaint();
                        console.log(`${logPrefix} repaint 完成`, { batchId, target: names[key], ms: +(performance.now() - started).toFixed(2) });
                    }
                    for (const { ref, values } of updates) {
                        valueCache.set(bindingKey(ref), values);
                        completedSignatures.set(bindingKey(ref), nextSignatures.get(bindingKey(ref)));
                    }
                }
            }
            signatures = completedSignatures;
            render(refs, keys.filter(key => !order.includes(key)));
        } catch (error) {
            changed.forEach(key => dirty.add(key));
            restoredTargets.forEach(key => restored.add(key));
            console.error(`${logPrefix} 刷新失败`, { batchId, stage: failedStage || stage, error });
            throw error;
        } finally {
            refreshing = false;
            console.log(`${logPrefix} 刷新结束`, { batchId, ms: +(performance.now() - batchStarted).toFixed(2) });
            console.groupEnd();
        }
    }
    function schedule(key, { restore = false, ops } = {}) {
        if (key) dirty.add(key);
        if (key) {
            if (!Array.isArray(ops)) pendingOps.set(key, null);
            else if (!pendingOps.has(key)) pendingOps.set(key, [...ops]);
            else if (pendingOps.get(key)) pendingOps.get(key).push(...ops);
        }
        if (restore && key) restored.add(key);
        console.log(`${logPrefix} schedule`, { source: key ? names[key] : '引用关联/待处理变更', restore, delayMs: 40, pending: [...dirty].map(id => names[id]) });
        clearTimeout(timer);
        timer = setTimeout(() => {
            const changed = [...dirty], restoredTargets = [...restored];
            const operations = new Map(pendingOps); pendingOps.clear();
            dirty.clear(); restored.clear();
            refreshExternalReferences(changed, restoredTargets, restoredTargets.length ? '快照恢复' : changed.length ? '工作簿变更' : '引用关联变更', operations);
        }, 40);
    }
    function updateBindings(next) {
        const bindingNames = Object.keys(next);
        if (bindingNames.length === Object.keys(bindings).length && bindingNames.every(name => next[name] === bindings[name])) return;
        bindings = { ...next };
        footprintCache.clear();
        schedule();
    }
    refreshExternalReferences(keys, [], '初始化');
    return { schedule, refreshExternalReferences, discoverReferences, resolveSource, updateBindings, get references() { return lastRefs; } };
}
