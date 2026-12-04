import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';
import sqlite3 from 'sqlite3';
import { DatabaseSync } from 'node:sqlite';
import { Server } from '@grapecity-software/js-collaboration';
import * as OT from '@grapecity-software/js-collaboration-ot';
import { SqliteDb } from '@grapecity-software/js-collaboration-ot-sqlite';
import { type, OpType } from '@grapecity-software/spread-sheets-collaboration';
import { presenceFeature } from '@grapecity-software/js-collaboration-presence';

OT.TypesManager.register(type);
const root = path.dirname(fileURLToPath(import.meta.url));
const publicDir = path.join(root, 'public');
const dataDir = path.resolve(process.env.DATA_DIR || path.join(root, 'data'));
fs.mkdirSync(dataDir, { recursive: true });
const db = new sqlite3.Database(path.join(dataDir, 'budget.sqlite'));
db.configure('busyTimeout', 10000);
const run = (sql, args = []) => new Promise((resolve, reject) => db.run(sql, args, function (error) { error ? reject(error) : resolve(this); }));
const all = (sql, args = []) => new Promise((resolve, reject) => db.all(sql, args, (error, rows) => error ? reject(error) : resolve(rows)));
await run('PRAGMA journal_mode=WAL');
for (const sql of [
    'CREATE TABLE IF NOT EXISTS documents (id TEXT PRIMARY KEY, type TEXT NOT NULL, version INTEGER NOT NULL, snapshot_version INTEGER NOT NULL)',
    'CREATE TABLE IF NOT EXISTS operations (doc_id TEXT NOT NULL, version INTEGER NOT NULL, operation TEXT NOT NULL, PRIMARY KEY(doc_id,version))',
    'CREATE TABLE IF NOT EXISTS snapshot_fragments (doc_id TEXT NOT NULL, fragment_id TEXT NOT NULL, data TEXT NOT NULL, PRIMARY KEY(doc_id,fragment_id))',
    'CREATE TABLE IF NOT EXISTS suites (id TEXT PRIMARY KEY, data TEXT NOT NULL)',
    'CREATE TABLE IF NOT EXISTS audit (seq INTEGER PRIMARY KEY AUTOINCREMENT, suite_id TEXT NOT NULL, event_key TEXT UNIQUE NOT NULL, data TEXT NOT NULL)',
    'CREATE INDEX IF NOT EXISTS audit_suite_seq ON audit(suite_id,seq)'
]) await run(sql);

// The SQLite adapter shares one connection; serialize its transactions across documents.
class BudgetDb extends SqliteDb {
    queue = Promise.resolve();
    enqueue(action) {
        const result = this.queue.then(action);
        this.queue = result.catch(() => {});
        return result;
    }
    commitOp(...args) { return this.enqueue(() => super.commitOp(...args)); }
    commitSnapshot(...args) { return this.enqueue(() => super.commitSnapshot(...args)); }
}
const storage = new BudgetDb(db);
const documents = new OT.DocumentServices({ db: storage });
const suites = new Map((await all('SELECT id,data FROM suites')).map(row => [row.id, JSON.parse(row.data)]));
const streams = new Map();
const resettingSuites = new Set();
const activeEdits = new Map();
const viewOps = new Set([OpType.setActiveSheetId, OpType.setStartSheetIndex, OpType.setTabSelected, OpType.setSheetTabSelected, OpType.updateZoom, OpType.updateTopLeftPosition, OpType.setSelectionPolicyAndUnit]);
const now = () => new Date().toISOString();
const saveSuite = suite => run('INSERT INTO suites(id,data) VALUES(?,?) ON CONFLICT(id) DO UPDATE SET data=excluded.data', [suite.id, JSON.stringify(suite)]);
const publish = (suiteId, event, data) => {
    for (const res of streams.get(suiteId) || []) res.write(`event: ${event}\ndata: ${JSON.stringify(data)}\n\n`);
};
const normalizedFileName = value => {
    const text = String(value || '').split(String.fromCharCode(92)).join('/');
    const bracket = text.match(/\[([^\]]+\.xlsx)\]/i)?.[1];
    return (bracket || text.split('/').at(-1) || '').replace(/^\[|\]$/g, '').toLowerCase();
};
function resolveReferenceBook(suite, targetBook, reference) {
    const bindingKey = JSON.stringify([targetBook.id, reference.name, reference.filePath || '']);
    const explicit = suite.bindings?.[bindingKey];
    if (explicit === '') return null;
    if (explicit && suite.books.some(book => book.id === explicit)) return explicit;
    const aliases = new Set([normalizedFileName(reference.name), normalizedFileName(reference.filePath)].filter(Boolean));
    const matches = suite.books.filter(book => book.id !== targetBook.id && aliases.has(normalizedFileName(book.name)));
    return matches.length === 1 ? matches[0].id : null;
}
function allowedBooks(suite, user) {
    const available = new Set(), queue = [user.bookId];
    while (queue.length) {
        const id = queue.shift();
        if (!id || available.has(id)) continue;
        const book = suite.books.find(item => item.id === id);
        if (!book) continue;
        available.add(id);
        for (const reference of book.references || []) {
            const source = resolveReferenceBook(suite, book, reference);
            if (source && !available.has(source)) queue.push(source);
        }
    }
    return [...available];
}
function publicSuite(suite) {
    return { ...suite, users: suite.users.map(({ token, ...user }) => ({ ...user, allowedBookIds: allowedBooks(suite, user) })) };
}
function findDocument(id) {
    for (const suite of suites.values()) {
        const book = suite.books.find(book => book.docId === id);
        if (book) return { suite, book };
    }
    return null;
}
function actor(suite, token) { return suite.users.find(user => user.token === token); }

function snapshotReferences(snapshot) {
    return Object.values(snapshot.externalReference || {}).filter(reference => reference.option?.name).map(reference => ({
        name: reference.option.name,
        filePath: reference.option.path || ''
    }));
}

async function ensureReferenceMetadata(suite) {
    const missing = suite.books.filter(book => !Array.isArray(book.references));
    if (!missing.length) return;
    for (const book of missing) {
        const snapshot = await documents.fetch(book.docId);
        book.references = snapshotReferences(snapshot.data);
    }
    await saveSuite(suite);
}

// Use a separate SQLite transaction so concurrent requests cannot join the reset.
function resetTransaction(action) {
    const connection = new DatabaseSync(path.join(dataDir, 'budget.sqlite'));
    connection.exec('PRAGMA busy_timeout=10000');
    try {
        connection.exec('BEGIN IMMEDIATE');
        action(connection);
        connection.exec('COMMIT');
    } catch (error) {
        if (connection.isTransaction) connection.exec('ROLLBACK');
        throw error;
    } finally { connection.close(); }
}

function deleteDocuments(connection, ids) {
    for (const id of ids) {
        connection.prepare('DELETE FROM operations WHERE doc_id=?').run(id);
        connection.prepare('DELETE FROM snapshot_fragments WHERE doc_id=?').run(id);
        connection.prepare('DELETE FROM documents WHERE id=?').run(id);
    }
}

async function resetSuite(suite) {
    if (suites.get(suite.id) !== suite) throw new Error('套表已更新，请刷新后重试');
    if (resettingSuites.has(suite.id)) throw new Error('当前套表正在重置，请稍后再试');
    resettingSuites.add(suite.id);
    const newIds = [];
    let committed = false;
    try {
        await Promise.all([...(activeEdits.get(suite.id) || [])]);
        const initial = [];
        for (const book of suite.books) {
            // Version zero is the original import, retained by the native operation log.
            const operations = await documents.getOps(book.docId, 0, 1);
            const snapshot = operations.find(operation => operation.v === 0)?.create?.data;
            if (!snapshot) throw new Error(`${book.name} 缺少初始导入记录，未重置任何数据`);
            initial.push(snapshot);
        }
        const generation = crypto.randomUUID();
        const next = { ...suite, audit: null, bindings: {}, resetAt: now(), books: suite.books.map((book, index) => ({
            ...book, docId: `${suite.id}:${generation}:${book.id}`, references: snapshotReferences(initial[index])
        })) };
        for (let index = 0; index < next.books.length; index++) {
            newIds.push(next.books[index].docId);
            await documents.submit(next.books[index].docId, { v: 0, create: { type: type.uri, data: initial[index] } });
        }
        await storage.enqueue(() => resetTransaction(connection => {
            connection.prepare('UPDATE suites SET data=? WHERE id=?').run(JSON.stringify(next), suite.id);
            connection.prepare('DELETE FROM audit WHERE suite_id=?').run(suite.id);
            deleteDocuments(connection, suite.books.map(book => book.docId));
        }));
        committed = true;
        suites.set(suite.id, next);
        publish(suite.id, 'suite', publicSuite(next));
        return publicSuite(next);
    } finally {
        try {
            if (!committed && newIds.length) await storage.enqueue(() => resetTransaction(connection => deleteDocuments(connection, newIds)));
        } finally { resettingSuites.delete(suite.id); }
    }
}
async function appendAudit(suite, entry, key = crypto.randomUUID()) {
    const result = await run('INSERT OR IGNORE INTO audit(suite_id,event_key,data) VALUES(?,?,?)', [suite.id, key, JSON.stringify(entry)]);
    if (result.changes) publish(suite.id, 'audit', { seq: result.lastID });
}
documents.use('submit', async (context, next) => {
    if (!context.connection) return next(); // Server creates imported documents.
    const found = findDocument(context.request.id);
    const user = context.connection.tags.get('user');
    if (!found || !user || found.book.ownerId !== user.id) return next('只能修改分配给当前用户的工作簿');
    if (resettingSuites.has(found.suite.id)) return next('当前套表正在重置，请等待重新加载');
    if (!context.request.op.op || context.request.op.create || context.request.op.del || context.request.op.restore) return next('不允许替换或删除共享工作簿');
    const ops = context.request.op.op.ops;
    if (!Array.isArray(ops) || ops.some(op => viewOps.has(op.type) || op.type === OpType.updateExternalReference)) return next('浏览状态和外链缓存不提交到共享数据');
    let finish;
    const done = new Promise(resolve => { finish = resolve; });
    if (!activeEdits.has(found.suite.id)) activeEdits.set(found.suite.id, new Set());
    const edits = activeEdits.get(found.suite.id);
    edits.add(done);
    try { await next(); }
    finally { edits.delete(done); finish(); if (!edits.size) activeEdits.delete(found.suite.id); }
});
documents.use('commit', async (context, next) => {
    const found = findDocument(context.request.id);
    if (context.connection && found?.suite.audit?.active) {
        context.request.auditRun = found.suite.audit.id;
        context.request.auditTime = now();
    }
    await next();
});
documents.use('afterWrite', async (context, next) => {
    const { request, connection } = context;
    const found = findDocument(request.id);
    if (found && request.auditRun && request.op.op) {
        const user = connection?.tags.get('user');
        const nativeTimestamp = Number(request.op.m?.ts);
        await appendAudit(found.suite, {
            kind: 'edit', sessionId: request.auditRun,
            time: new Date(nativeTimestamp || Date.parse(request.auditTime) || Date.now()).toISOString(),
            userId: user?.id, userName: user?.name, bookId: found.book.id, bookName: found.book.name,
            docId: request.id, version: request.op.v + 1, previousVersion: request.op.v
        }, `${request.id}:${request.op.v}`);
    }
    await next();
});

const mime = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.json': 'application/json', '.ssjson': 'application/json' };
function json(res, code, data) { res.writeHead(code, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' }); res.end(JSON.stringify(data)); }
async function body(req) {
    let size = 0; const chunks = [];
    for await (const chunk of req) { size += chunk.length; if (size > 100 * 1024 * 1024) throw new Error('整套导入数据超过 100 MB'); chunks.push(chunk); }
    return JSON.parse(Buffer.concat(chunks).toString('utf8'));
}
const httpServer = http.createServer(async (req, res) => {
    try {
        const url = new URL(req.url, 'http://localhost');
        const parts = url.pathname.split('/').filter(Boolean);
        if (url.pathname === '/api/suites' && req.method === 'GET') return json(res, 200, [...suites.values()].map(publicSuite));
        if (url.pathname === '/api/suites' && req.method === 'POST') {
            const input = await body(req);
            if (!Array.isArray(input.books) || !input.books.length) throw new Error('请至少选择一个工作簿');
            const suite = { id: crypto.randomUUID(), name: String(input.name || '财务预算套表').slice(0, 120), createdAt: now(), books: [], users: [], bindings: {}, audit: null };
            input.books.forEach((item, index) => {
                if (typeof item.name !== 'string' || !item.snapshot) throw new Error('工作簿导入数据不完整');
                const id = `book${index + 1}`, ownerId = `user${index + 1}`;
                suite.books.push({ id, name: item.name, ownerId, docId: `${suite.id}:${id}`, references: Array.isArray(item.references) ? item.references : [] });
                suite.users.push({ id: ownerId, name: `用户 ${index + 1}`, bookId: id, token: crypto.randomBytes(24).toString('hex'), color: `hsl(${(index * 137.508) % 360} 58% 44%)` });
            });
            // Publish the suite only after every imported document has been stored.
            for (let i = 0; i < suite.books.length; i++) await documents.submit(suite.books[i].docId, { v: 0, create: { type: type.uri, data: input.books[i].snapshot } });
            await saveSuite(suite);
            suites.set(suite.id, suite);
            return json(res, 201, publicSuite(suite));
        }
        if (parts[0] === 'api' && parts[1] === 'suites' && parts[2]) {
            const suite = suites.get(parts[2]);
            if (!suite) return json(res, 404, { error: '套表不存在' });
            if (resettingSuites.has(suite.id)) return json(res, 409, { error: '当前套表正在重置，请稍后再试' });
            await ensureReferenceMetadata(suite);
            const action = parts[3];
            if (!action && req.method === 'GET') return json(res, 200, publicSuite(suite));
            if (action === 'session' && req.method === 'POST') {
                const input = await body(req);
                const user = suite.users.find(user => user.id === input.userId);
                if (!user) throw new Error('用户不存在');
                return json(res, 200, { ...user, allowedBookIds: allowedBooks(suite, user) }); // Explicitly a local role-switching demonstration, not a login system.
            }
            if (action === 'events' && req.method === 'GET') {
                const streamUser = actor(suite, url.searchParams.get('token'));
                if (!streamUser) return json(res, 403, { error: '用户会话无效' });
                res.writeHead(200, { 'Content-Type': 'text/event-stream', 'Cache-Control': 'no-cache', Connection: 'keep-alive' });
                res.write(': connected\n\n');
                if (!streams.has(suite.id)) streams.set(suite.id, new Set());
                streams.get(suite.id).add(res);
                const timer = setInterval(() => res.write(': keepalive\n\n'), 20000);
                req.on('close', () => { clearInterval(timer); streams.get(suite.id)?.delete(res); });
                return;
            }
            if (action === 'audit' && req.method === 'GET') {
                const auditUser = actor(suite, req.headers['x-demo-token']);
                if (!auditUser) return json(res, 403, { error: '用户会话无效' });
                const accessible = new Set(allowedBooks(suite, auditUser));
                const cursor = Math.max(0, Number(url.searchParams.get('after')) || 0);
                const rows = await all('SELECT seq,data FROM audit WHERE suite_id=? AND seq>? ORDER BY seq LIMIT 200', [suite.id, cursor]);
                const records = [];
                for (const row of rows) {
                    const entry = JSON.parse(row.data);
                    if (entry.kind !== 'edit' || !accessible.has(entry.bookId)) continue;
                    const docId = suite.books.find(book => book.id === entry.bookId)?.docId;
                    const nativeOps = await documents.getOps(docId, entry.previousVersion, entry.version);
                    const nativeOp = nativeOps.find(op => op.v === entry.previousVersion);
                    entry.operations = (nativeOp?.op?.ops || []).map(op => ({ ...op, operationName: OpType[op.type] || `操作 ${op.type}` }));
                    entry.seq = row.seq;
                    records.push(entry);
                }
                return json(res, 200, { audit: suite.audit, records, nextCursor: rows.at(-1)?.seq || cursor, hasMore: rows.length === 200 });
            }
            const user = actor(suite, req.headers['x-demo-token']);
            if (!user) return json(res, 403, { error: '用户会话无效，请刷新页面' });
            const input = await body(req);
            if (resettingSuites.has(suite.id) || suites.get(suite.id) !== suite) return json(res, 409, { error: '套表正在重置或已更新，请刷新后重试' });
            if (action === 'reset' && req.method === 'POST') return json(res, 200, await resetSuite(suite));
            if (action === 'bindings' && req.method === 'PUT') {
                const book = suite.books.find(book => book.id === input.bookId);
                if (!book || book.ownerId !== user.id) return json(res, 403, { error: '只能设置本人工作簿的外部引用关联' });
                if (input.sourceId && !suite.books.some(book => book.id === input.sourceId)) throw new Error('引用源不存在');
                const key = JSON.stringify([book.id, String(input.name), String(input.filePath || '')]);
                suite.bindings[key] = input.sourceId || '';
                await saveSuite(suite); publish(suite.id, 'suite', publicSuite(suite));
                return json(res, 200, publicSuite(suite));
            }
            if (action === 'audit' && req.method === 'POST') {
                if (input.active === true && !suite.audit?.active) {
                    const versions = {};
                    for (const book of suite.books) versions[book.id] = (await documents.fetch(book.docId)).v;
                    suite.audit = { id: crypto.randomUUID(), active: true, startedAt: now(), startedBy: user.id, versions };
                } else if (input.active === false && suite.audit?.active) {
                    suite.audit.active = false; suite.audit.stoppedAt = now();
                }
                await saveSuite(suite); publish(suite.id, 'suite', publicSuite(suite));
                return json(res, 200, suite.audit);
            }
            return json(res, 404, { error: '接口不存在' });
        }
        if (url.pathname.startsWith('/api/')) return json(res, 404, { error: '接口不存在' });
        const requested = decodeURIComponent(url.pathname === '/' ? '/index.html' : url.pathname);
        const file = path.resolve(publicDir, `.${requested}`);
        if (!file.startsWith(publicDir + path.sep)) { res.writeHead(403).end(); return; }
        fs.readFile(file, (error, data) => { if (error) res.writeHead(404).end('Not found'); else { res.writeHead(200, { 'Content-Type': mime[path.extname(file)] || 'application/octet-stream' }); res.end(data); } });
    } catch (error) { console.error(error); if (!res.headersSent) json(res, 400, { error: error.message }); else res.end(); }
});
const server = new Server({ httpServer });
server.use('connect', async (context, next) => {
    const found = findDocument(context.roomId);
    const user = found && actor(found.suite, context.connection.auth?.token);
    if (!user) return next('套表或用户会话无效');
    if (!allowedBooks(found.suite, user).includes(found.book.id)) return next('当前用户无权查看该工作簿');
    context.connection.tags.set('user', user);
    await next();
});
server.useFeature(OT.documentFeature(documents));
server.useFeature(presenceFeature());
const port = Number(process.env.PORT || 8096);
httpServer.listen(port, '0.0.0.0', () => console.log(`财务预算协同审计：http://127.0.0.1:${port}`));
