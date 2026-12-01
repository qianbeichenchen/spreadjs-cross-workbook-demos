const assert = require('node:assert/strict');
const path = require('node:path');
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');

async function main() {
const browser = await chromium.launch({ channel: 'msedge', headless: true });
const errors = [];
try {
    const page = await browser.newPage({ viewport: { width: 1500, height: 1000 } });
    page.on('pageerror', error => errors.push(error.message));
    await page.goto('http://127.0.0.1:8096/');
    await page.waitForFunction(() => window.crossWorkbookDemo || document.querySelector('#connection-status')?.textContent === '请上传一套工作簿，或点击“示例文件”');
    await page.route('**/api/suites/*/session', async route => {
        const response = await route.fetch();
        const body = await response.json();
        delete body.allowedBookIds;
        await route.fulfill({ response, json: body });
    });
    await page.getByRole('button', { name: '示例文件' }).click();
    await page.waitForFunction(() => new URL(location.href).searchParams.has('suite'));
    await page.waitForFunction(() => window.crossWorkbookDemo?.visibleBooks?.length === 3);
    assert.equal(await page.locator('#workbooks > details').count(), 3);
    assert.match(await page.locator('#connection-status').innerText(), /旧版服务兼容模式/);
    console.log('PASS: sample button renders three workbooks with an older session response');
    const savedSuiteCount = await page.evaluate(async () => (await (await fetch('/api/suites')).json()).length);
    assert.equal(await page.locator('#suite-name, #suite-select').count(), 0);
    assert.equal(await page.locator('.topbar #upload, .topbar #load-sample').count(), 2);
    assert.equal(await page.locator('.workspace-toolbar #show-reference-graph, .workspace-toolbar #show-audit, .workspace-toolbar #audit-toggle').count(), 3);
    await page.getByRole('button', { name: '示例文件' }).click();
    await page.waitForFunction(() => window.crossWorkbookDemo?.visibleBooks?.length === 3);
    assert.equal(await page.evaluate(async () => (await (await fetch('/api/suites')).json()).length), savedSuiteCount, 'loading the built-in sample should reuse its existing suite');
    console.log('PASS: sample reuse and separated import/workbook toolbars');
    await page.unrouteAll();
    await page.goto('http://127.0.0.1:8096/');
    await page.waitForFunction(() => window.crossWorkbookDemo || document.querySelector('#connection-status')?.textContent === '请上传一套工作簿，或点击“示例文件”');
    await page.locator('#files').setInputFiles(['Book1.xlsx', 'Book2.xlsx', 'Book3.xlsx'].map(name => path.join(__dirname, 'public', 'samples', name)));
    await page.getByRole('button', { name: '上传一套 Excel' }).click();
    await page.waitForFunction(() => new URL(location.href).searchParams.has('suite'));
    const suiteId = new URL(page.url()).searchParams.get('suite');
    await page.waitForFunction(() => window.crossWorkbookDemo?.workbooks.book1);
    assert.equal(await page.locator('#workbooks > details').count(), 3);
    assert.deepEqual(await page.evaluate(() => window.crossWorkbookDemo.visibleBooks.map(book => book.id).sort()), ['book1', 'book2', 'book3']);
    assert.equal(await page.locator('#workbooks > details[open]').count(), 1);
    assert.equal(await page.evaluate(() => window.crossWorkbookDemo.dependencies.discoverReferences().length), 2);
    console.log('PASS: upload three XLSX files and collapse references');

    const peer = await browser.newPage({ viewport: { width: 1200, height: 900 } });
    peer.on('pageerror', error => errors.push(error.message));
    await peer.goto(`http://127.0.0.1:8096/?suite=${suiteId}&user=user2`);
    await peer.waitForFunction(() => window.crossWorkbookDemo?.workbooks.book2);
    assert.deepEqual(await peer.evaluate(() => window.crossWorkbookDemo.visibleBooks.map(book => book.id)), ['book2']);
    assert.equal(await peer.locator('#workbooks > details').count(), 1);
    await page.getByRole('button', { name: '开始审计' }).click();
    await page.waitForFunction(() => window.crossWorkbookDemo.audit && document.querySelector('#audit-state').textContent.includes('正在记录'));
    await peer.evaluate(() => window.crossWorkbookDemo.workbooks.book2.getActiveSheet().setValue(5, 4, 236));
    await page.waitForFunction(async () => {
        await window.crossWorkbookDemo.audit.load();
        return [...window.crossWorkbookDemo.audit.records.values()].some(item => item.kind === 'edit' && item.bookName === 'Book2.xlsx');
    }, null, { timeout: 20000 });
    await page.waitForFunction(() => window.crossWorkbookDemo.workbooks.book1.getActiveSheet().getValue(4, 1) === 826, null, { timeout: 15000 });
    const auditText = await page.locator('#audit-list').innerText();
    assert.match(auditText, /E6/);
    assert.match(auditText, /236/);
    console.log('PASS: server audit write and external-reference refresh');

    const allowedAuditCount = await page.evaluate(() => [...window.crossWorkbookDemo.audit.records.values()].filter(item => item.kind === 'edit').length);
    await page.evaluate(() => window.crossWorkbookDemo.workbooks.book2.getActiveSheet().setValue(5, 4, 999));
    await page.waitForTimeout(1500);
    const unauthorizedState = await page.evaluate(() => ({ value: window.crossWorkbookDemo.workbooks.book2.getActiveSheet().getValue(5, 4), status: document.querySelector('#connection-status').textContent, version: window.crossWorkbookDemo.connectionByKey.book2.sharedDoc.version }));
    assert.equal(unauthorizedState.value, 236);
    assert.equal(await page.evaluate(() => [...window.crossWorkbookDemo.audit.records.values()].filter(item => item.kind === 'edit').length), allowedAuditCount);
    console.log('PASS: a user cannot persist edits to another user\'s workbook');

    await page.evaluate(async () => { await fetch('/api/suites/' + window.crossWorkbookDemo.suite.id + '/audit', { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-Demo-Token': window.crossWorkbookDemo.user.token }, body: JSON.stringify({ active: false }) }); });
    const audit = await page.evaluate(async () => (await (await fetch('/api/suites/' + window.crossWorkbookDemo.suite.id + '/audit?after=0', { headers: { 'X-Demo-Token': window.crossWorkbookDemo.user.token } })).json()).records);
    assert.equal(audit.filter(item => item.kind === 'edit' && item.bookName === 'Book2.xlsx').length, 1);
    assert.ok(audit.find(item => item.kind === 'edit')?.operations?.length);
    assert.equal(audit.find(item => item.kind === 'edit')?.operations?.[0]?.operationName, 'setRange');
    console.log('PASS: unique audit operation includes raw OT payload');

    const suite = await page.evaluate(() => window.crossWorkbookDemo.suite.id);
    await peer.close(); await page.close();
    const reopened = await browser.newPage();
    await reopened.goto(`http://127.0.0.1:8096/?suite=${suite}&user=user1`);
    await reopened.waitForFunction(() => window.crossWorkbookDemo?.workbooks.book1);
    await reopened.waitForFunction(() => window.crossWorkbookDemo.workbooks.book1.getActiveSheet().getValue(4, 1) === 826, null, { timeout: 15000 });
    console.log('PASS: saved collaboration document is restored from SQLite');
    for (const expectedCount of [1, 2, 5, 8]) {
        const previous = new URL(reopened.url()).searchParams.get('suite');
        const file = path.join(__dirname, 'public', 'samples', 'Book2.xlsx');
        await reopened.locator('#files').setInputFiles(Array.from({ length: expectedCount }, () => file));
        await reopened.getByRole('button', { name: '上传一套 Excel' }).click();
        await reopened.waitForFunction(old => new URL(location.href).searchParams.get('suite') !== old, previous);
        await reopened.waitForFunction(() => window.crossWorkbookDemo?.suite);
        const actualCount = await reopened.evaluate(() => window.crossWorkbookDemo.suite.books.length);
        assert.equal(actualCount, expectedCount);
        assert.equal(await reopened.locator('#workbooks > details').count(), 1);
        assert.equal(await reopened.locator('#role option').count(), expectedCount);
        console.log(`PASS: ${actualCount} workbooks create ${actualCount} workbooks and users`);
    }
    await reopened.close();
    if (errors.length) throw new Error(errors.join('\n'));
} finally { await browser.close(); }
}

main().catch(error => { console.error(error); process.exitCode = 1; });
