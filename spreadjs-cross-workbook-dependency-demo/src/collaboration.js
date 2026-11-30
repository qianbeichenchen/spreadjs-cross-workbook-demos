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
    sharedDoc.on('error', onError);
    await sharedDoc.subscribe();
    if (!sharedDoc.type) throw new Error(`${book.name} 的共享数据尚未创建`);
    workbook.collaboration.registerCollaborationType(type);
    workbook.collaboration.fromSnapshot(sharedDoc.data);
    let lastApprovedSnapshot = workbook.collaboration.toSnapshot();
    let applying = false;
    const pending = new Set();
    workbook.collaboration.onChangeSet(changeSet => {
        if (applying) return;
        const ops = changeSet.ops.filter(op => !viewOps.has(op.type) && op.type !== OpType.updateExternalReference);
        if (!ops.length) return;
        if (book.ownerId !== user.id) {
            applying = true;
            queueMicrotask(() => {
                try { workbook.collaboration.fromSnapshot(lastApprovedSnapshot); }
                finally { applying = false; }
                onError(new Error('此工作簿分配给其他用户，修改已撤销'));
            });
            return;
        }
        const task = sharedDoc.submitOp({ ...changeSet, ops }, { source: connection.id });
        pending.add(task);
        task.then(() => { lastApprovedSnapshot = workbook.collaboration.toSnapshot(); })
            .catch(error => {
                onError(error);
                return sharedDoc.hardRollback().catch(onError);
            }).finally(() => pending.delete(task));
        onChange(book.id);
    });
    sharedDoc.on('op', (changeSet, source) => {
        if (source === connection.id) return;
        applying = true;
        try {
            const ops = changeSet.ops.filter(op => !viewOps.has(op.type));
            if (ops.length) {
                workbook.collaboration.applyChangeSet({ ...changeSet, ops });
                lastApprovedSnapshot = workbook.collaboration.toSnapshot();
            }
        } catch (error) { onError(error); sharedDoc.hardRollback().catch(onError); }
        finally { applying = false; }
        onChange(book.id);
    });
    for (const event of ['restore', 'hardRollback']) sharedDoc.on(event, () => {
        applying = true;
        try { workbook.collaboration.fromSnapshot(sharedDoc.data); lastApprovedSnapshot = workbook.collaboration.toSnapshot(); } finally { applying = false; }
        onChange(book.id);
    });
    const permission = { mode: book.ownerId === user.id ? 0 : 1, viewModePermissions: 1 };
    workbook.collaboration.setPermission(permission);
    const presence = await connectPresence(workbook, connection, book.id, user, permission);
    return { sharedDoc, connection, presence, flush: () => Promise.all([...pending]) };
}
