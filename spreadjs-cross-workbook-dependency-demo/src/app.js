import * as GC from '@grapecity-software/spread-sheets';
import '@grapecity-software/spread-sheets-collaboration-addon';
import '@grapecity-software/spread-sheets-io';
import '@grapecity-software/spread-sheets/styles/gc.spread.sheets.excel2013white.css';
import '../public/styles.css';
import { connectWorkbook } from './collaboration.js';
import { enableDependencies } from './dependencies.js';
import { enableAudit } from './audit.js';

const params = new URLSearchParams(location.search);
const status = document.getElementById('connection-status');
const role = document.getElementById('role');
const selector = document.getElementById('suite-select');
const workbooks = {}, connectionByKey = {};
let suite, user, dependencies, audit;
async function request(url, method = 'GET', data) {
    const response = await fetch(url, { method, headers: { 'Content-Type': 'application/json', ...(user ? { 'X-Demo-Token': user.token } : {}) }, ...(data === undefined ? {} : { body: JSON.stringify(data) }) });
    const result = await response.json(); if (!response.ok) throw new Error(result.error || `HTTP ${response.status}`); return result;
}
const api = (action, method, data) => request(`/api/suites/${suite.id}/${action}`, method, data);
function navigate(suiteId, userId = 'user1') { const url = new URL(location.href); url.search = ''; url.searchParams.set('suite', suiteId); url.searchParams.set('user', userId); location.href = url; }
function expandBook(key) {
    const panel = document.getElementById(`${key}-panel`); panel.open = true;
    requestAnimationFrame(() => { workbooks[key].refresh(); panel.scrollIntoView({ block: 'nearest', behavior: 'smooth' }); });
}
async function publish(books, name) {
    const created = await request('/api/suites', 'POST', { name, books }); navigate(created.id);
}
async function importFiles(files) {
    if (!files.length) return;
    if (files.some(file => !/\.xlsx$/i.test(file.name))) throw new Error('请选择 .xlsx 工作簿文件');
    const books = [];
    for (const file of files) {
        status.textContent = `正在导入 ${books.length + 1}/${files.length}：${file.name}`;
        const workbook = new GC.Spread.Sheets.Workbook();
        try {
            await new Promise((resolve, reject) => workbook.import(file, resolve, reject, { fileType: GC.Spread.Sheets.FileType.excel, includeFormulas: true, includeStyles: true, fullRecalc: false }));
            books.push({
                name: file.name,
                snapshot: workbook.collaboration.toSnapshot(),
                references: workbook.getExternalReferences(true).map(ref => ({ name: ref.name, filePath: ref.filePath || '' }))
            });
        } finally { workbook.destroy(); }
    }
    await publish(books, document.getElementById('suite-name').value.trim() || `财务预算 ${new Date().toLocaleDateString('zh-CN')}`);
}
document.getElementById('upload').onclick = () => document.getElementById('files').click();
document.getElementById('files').onchange = async event => {
    document.getElementById('upload').disabled = true;
    try { await importFiles([...event.target.files]); }
    catch (error) { console.error(error); status.textContent = `导入失败：${error.message || error}`; }
    finally { document.getElementById('upload').disabled = false; event.target.value = ''; }
};
document.getElementById('load-sample').onclick = async () => {
    document.getElementById('load-sample').disabled = true;
    try {
        const sampleNames = ['Book1.xlsx', 'Book2.xlsx', 'Book3.xlsx'];
        const existing = await request('/api/suites');
        const sample = existing
            .filter(item => item.name === '财务预算示例' && JSON.stringify(item.books.map(book => book.name).sort()) === JSON.stringify(sampleNames.slice().sort()))
            .sort((a, b) => Date.parse(b.createdAt) - Date.parse(a.createdAt))[0];
        if (sample) { navigate(sample.id); return; }
        const books = [];
        for (const name of ['Book1', 'Book2', 'Book3']) {
            const response = await fetch(`./samples/${name}.ssjson`); if (!response.ok) throw new Error('示例文件读取失败');
            const workbook = new GC.Spread.Sheets.Workbook();
            try {
                workbook.fromJSON(await response.json());
                books.push({ name: `${name}.xlsx`, snapshot: workbook.collaboration.toSnapshot(), references: workbook.getExternalReferences(true).map(ref => ({ name: ref.name, filePath: ref.filePath || '' })) });
            }
            finally { workbook.destroy(); }
        }
        await publish(books, '财务预算示例');
    } catch (error) { console.error(error); status.textContent = error.message; document.getElementById('load-sample').disabled = false; }
};
selector.onchange = () => navigate(selector.value);
role.onchange = () => navigate(suite.id, role.value);

async function start() {
    const suites = await request('/api/suites');
    selector.replaceChildren(new Option('选择已保存的套表', ''));
    const uniqueSuites = new Map();
    for (const item of suites.slice().sort((a, b) => Date.parse(b.createdAt) - Date.parse(a.createdAt))) {
        const signature = JSON.stringify([item.name, item.books.map(book => book.name.toLowerCase()).sort()]);
        if (!uniqueSuites.has(signature)) uniqueSuites.set(signature, item);
    }
    for (const item of uniqueSuites.values()) selector.append(new Option(`${item.name}（${item.books.length} 本）`, item.id));
    const selected = params.get('suite') || suites.at(-1)?.id;
    if (!selected) { status.textContent = '请上传一套工作簿，或加载示例'; return; }
    suite = await request(`/api/suites/${selected}`); selector.value = suite.id;
    user = await api('session', 'POST', { userId: params.get('user') || suite.users[0].id });
    const legacySession = !Array.isArray(user.allowedBookIds);
    // Older servers omit the dependency-based visibility list. Keep the demo usable until restarted.
    if (legacySession) user.allowedBookIds = suite.books.map(book => book.id);
    role.replaceChildren(...suite.users.map(item => new Option(`${item.name} · ${suite.books.find(book => book.id === item.bookId).name}`, item.id)));
    role.value = user.id; role.disabled = false;
    document.getElementById('audit-toggle').disabled = false;
    document.getElementById('show-audit').disabled = false;
    document.getElementById('show-reference-graph').disabled = false;
    document.getElementById('empty-state').hidden = true;
    const link = document.getElementById('open-user'); link.href = `?suite=${suite.id}&user=${user.id}`; link.hidden = false;
    const visibleBooks = suite.books.filter(book => user.allowedBookIds.includes(book.id));
    const visibleSuite = { ...suite, books: visibleBooks };
    const main = document.getElementById('workbooks');
    for (const book of visibleBooks) {
        const panel = document.createElement('details'); panel.id = `${book.id}-panel`; panel.className = 'workbook-panel'; panel.open = book.ownerId === user.id;
        const summary = document.createElement('summary');
        const title = document.createElement('strong'); title.textContent = book.name;
        const caption = document.createElement('span'); caption.className = 'book-caption'; caption.textContent = book.ownerId === user.id ? '我的工作簿 · 可编辑' : `${suite.users.find(item => item.id === book.ownerId).name} · 只读引用`;
        const presence = document.createElement('span'); presence.className = 'presence'; presence.id = `${book.id}-presence`;
        const host = document.createElement('div'); host.id = book.id; host.className = 'spread-host';
        summary.append(title, caption, presence); panel.append(summary, host); main.append(panel);
        workbooks[book.id] = new GC.Spread.Sheets.Workbook(host);
        panel.addEventListener('toggle', () => { if (panel.open) workbooks[book.id].refresh(); });
    }
    for (const book of visibleBooks) {
        connectionByKey[book.id] = await connectWorkbook(workbooks[book.id], book, user, key => dependencies?.schedule(key), error => { console.error(error); status.textContent = `同步异常：${error.message || error}`; });
    }
    dependencies = enableDependencies(workbooks, suite, user, api, expandBook);
    audit = enableAudit(visibleSuite, user, api, workbooks, connectionByKey);
    const events = new EventSource(`/api/suites/${suite.id}/events?token=${encodeURIComponent(user.token)}`);
    events.addEventListener('suite', event => {
        const updated = JSON.parse(event.data);
        const access = updated.users.find(item => item.id === user.id)?.allowedBookIds || [];
        if (!legacySession && access.slice().sort().join('|') !== user.allowedBookIds.slice().sort().join('|')) { location.reload(); return; }
        suite = updated; visibleSuite.bindings = updated.bindings; dependencies.updateBindings(updated.bindings); audit.updateState(updated.audit);
    });
    events.addEventListener('audit', () => audit.load().catch(console.error));
    events.onopen = () => { status.textContent = legacySession ? `旧版服务兼容模式 · 当前显示整套 ${suite.books.length} 本工作簿，请重启服务启用引用范围` : `已连接 · 可访问 ${visibleBooks.length}/${suite.books.length} 本 · ${user.name}`; audit.load().catch(console.error); };
    events.onerror = () => { status.textContent = '连接中断，正在重连'; };
    window.addEventListener('resize', () => visibleBooks.forEach(book => { if (document.getElementById(`${book.id}-panel`).open) workbooks[book.id].refresh(); }));
    if (!legacySession) status.textContent = `已连接 · 可访问 ${visibleBooks.length}/${suite.books.length} 本 · ${user.name}`;
    window.crossWorkbookDemo = { workbooks, connectionByKey, dependencies, audit, suite, user, visibleBooks, importFiles, api, expandBook };
}
start().catch(error => { console.error(error); status.textContent = error.message; });
