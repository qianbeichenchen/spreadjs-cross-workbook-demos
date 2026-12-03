import { Client } from '@grapecity-software/js-collaboration-client';
import * as OT from '@grapecity-software/js-collaboration-ot-client';
import { type, OpType } from '@grapecity-software/spread-sheets-collaboration-client';
import { connectPresence } from './presence.js';

OT.TypesManager.register(type);
export const viewOps = new Set([OpType.setActiveSheetId, OpType.setStartSheetIndex, OpType.setTabSelected, OpType.setSheetTabSelected, OpType.updateZoom, OpType.updateTopLeftPosition, OpType.setSelectionPolicyAndUnit]);

// Explicit binding follows the documented onChangeSet / submitOp integration.
// External caches are derived locally; they must not echo back as user edits.
export async function connectWorkbook(workbook, book, user, onChange, onError) {
    const url = `${location.protocol === 'https:' ? 'wss:' : 'ws:'}//${location.host}`;
    const connection = new Client(url).connect(book.docId, { auth: { token: user.token } });
    const sharedDoc = new OT.SharedDoc(connection);
    const prefix = `[协同 ${user.id} ${book.name}]`;
    let sendSequence = 0;
    const logOps = (stage, ops, details = {}) => {
        console.groupCollapsed(`${prefix} ${stage} · ${ops.length} 个操作`);
        console.log({ version: sharedDoc.version, ...details });
        console.table(ops.map(op => ({
            type: OpType[op.type] || op.type,
            sheet: workbook.sheets.find(sheet => sheet.getId() === op.sheetId)?.name() || op.sheetId,
            row: op.target?.row, col: op.target?.col, rows: op.target?.rowCount, cols: op.target?.colCount
        })));
        console.log('ops', ops);
        console.groupEnd();
    };
    sharedDoc.on('error', error => { console.error(`${prefix} SharedDoc 错误`, error); onError(error); });
    connection.on('disconnect', () => console.warn(`${prefix} 连接断开`, { version: sharedDoc.version }));
    connection.on('reconnect', () => console.log(`${prefix} 连接恢复`, { version: sharedDoc.version }));
    console.log(`${prefix} subscribe 开始`, { docId: book.docId });
    await sharedDoc.subscribe();
    console.log(`${prefix} subscribe 完成`, { version: sharedDoc.version });
    if (!sharedDoc.type) throw new Error(`${book.name} 的共享数据尚未创建`);
    workbook.collaboration.registerCollaborationType(type);
    const loadStarted = performance.now();
    workbook.collaboration.fromSnapshot(sharedDoc.data);
    console.log(`${prefix} fromSnapshot 完成`, { version: sharedDoc.version, ms: +(performance.now() - loadStarted).toFixed(2) });
    let lastApprovedSnapshot = workbook.collaboration.toSnapshot();
    let applying = false;
    const pending = new Set();
    workbook.collaboration.onChangeSet(changeSet => {
        if (applying) return;
        const ops = changeSet.ops.filter(op => !viewOps.has(op.type) && op.type !== OpType.updateExternalReference);
        if (!ops.length) {
            console.debug(`${prefix} 忽略浏览状态/外链缓存操作`, { count: changeSet.ops.length });
            return;
        }
        if (book.ownerId !== user.id) {
            console.warn(`${prefix} 只读工作簿修改已拦截`, { count: ops.length });
            applying = true;
            queueMicrotask(() => {
                try { workbook.collaboration.fromSnapshot(lastApprovedSnapshot); }
                finally { applying = false; }
                onError(new Error('此工作簿分配给其他用户，修改已撤销'));
            });
            return;
        }
        const sendId = ++sendSequence;
        logOps('发送 op', ops, { sendId });
        const started = performance.now();
        const task = sharedDoc.submitOp({ ...changeSet, ops }, { source: connection.id });
        pending.add(task);
        task.then(() => {
            lastApprovedSnapshot = workbook.collaboration.toSnapshot();
            console.log(`${prefix} op 提交成功`, { sendId, version: sharedDoc.version, ms: +(performance.now() - started).toFixed(2) });
        })
            .catch(error => {
                console.error(`${prefix} op 提交失败`, { sendId, version: sharedDoc.version, error });
                onError(error);
                return sharedDoc.hardRollback().catch(onError);
            }).finally(() => pending.delete(task));
        onChange(book.id);
    });
    sharedDoc.on('op', (changeSet, source) => {
        logOps('收到 op 事件', changeSet.ops, { source });
        if (source === connection.id) {
            console.debug(`${prefix} 跳过本连接回声`);
            return;
        }
        applying = true;
        try {
            const ops = changeSet.ops.filter(op => !viewOps.has(op.type));
            if (ops.length) {
                const started = performance.now();
                workbook.collaboration.applyChangeSet({ ...changeSet, ops });
                console.log(`${prefix} applyChangeSet 完成`, { count: ops.length, version: sharedDoc.version, ms: +(performance.now() - started).toFixed(2) });
                lastApprovedSnapshot = workbook.collaboration.toSnapshot();
            }
        } catch (error) { console.error(`${prefix} applyChangeSet 失败`, error); onError(error); sharedDoc.hardRollback().catch(onError); }
        finally { applying = false; }
        console.log(`${prefix} 通知外链刷新`, { bookId: book.id });
        onChange(book.id);
    });
    for (const event of ['restore', 'hardRollback']) sharedDoc.on(event, () => {
        console.warn(`${prefix} ${event}：恢复快照并通知外链刷新`, { version: sharedDoc.version });
        applying = true;
        try { workbook.collaboration.fromSnapshot(sharedDoc.data); lastApprovedSnapshot = workbook.collaboration.toSnapshot(); } finally { applying = false; }
        onChange(book.id, { restore: true });
    });
    const permission = { mode: book.ownerId === user.id ? 0 : 1, viewModePermissions: 1 };
    workbook.collaboration.setPermission(permission);
    const presence = await connectPresence(workbook, connection, book.id, user, permission);
    return { sharedDoc, connection, presence, flush: () => Promise.all([...pending]) };
}
