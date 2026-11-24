// Run with PLAYWRIGHT_MODULE pointing to a Playwright installation.
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const checks = [];
const errors = [];
const port = Number(process.env.PORT || 8096);

(async () => {
    const browser = await chromium.launch({ channel: 'msedge', headless: true });
    const room = `browser-check-${Date.now()}`;
    async function open(role) {
        const page = await browser.newPage({ viewport: { width: 1500, height: 1100 } });
        page.on('pageerror', error => errors.push(error.message));
        page.on('dialog', async dialog => { errors.push(dialog.message()); await dialog.dismiss(); });
        page.on('console', msg => { if (msg.type() === 'error' && !msg.text().includes('404')) errors.push(msg.text()); });
        await page.goto(`http://127.0.0.1:${port}/?room=${room}&user=${role}`);
        await page.waitForFunction(() => window.crossWorkbookDemo, null, { timeout: 20000 });
        return page;
    }
    async function value(page, key, sheet, row, col, expected) {
        await page.waitForFunction(({key,sheet,row,col,expected}) => {
            const s = window.crossWorkbookDemo.workbooks[key]?.getSheetFromName(sheet);
            return s && s.getValue(row,col) === expected;
        }, {key,sheet,row,col,expected}, { timeout: 10000 });
    }
    async function sourceSerializations(page) {
        return page.evaluate(async () => {
            await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
            return window.serializedSources.splice(0);
        });
    }
    try {
        const target = await open('user1');
        const peer = await open('user1');
        const source = await open('user2');
        const source3 = await open('user3');
        await target.waitForFunction(() => document.querySelector('#book2-presence').textContent.includes('2 人在线'));
        checks.push('Presence: source owner joins, duplicate roles deduplicated');
        assert.equal(await target.locator('main > section').count(), 3);
        assert.equal(await target.locator('#role option').count(), 3);
        assert.equal(await target.locator('input[type="file"]').count(), 0);
        assert.equal(await target.evaluate(() => window.crossWorkbookDemo.discoverReferences().length), 2);
        for (const [row, expected] of [[4,825],[5,535],[8,825],[9,535],[10,417]]) await value(target,'book1','Sheet1',row,1,expected);
        checks.push('Three workbooks; default single/range/multi-sheet/multi-source references');

        for (const sample of await target.locator('.sample-link').evaluateAll(links => links.map(link => link.href))) {
            assert.equal((await target.request.get(sample)).ok(), true);
        }
        checks.push('Sample workbook downloads are available');

        await target.evaluate(() => {
            const { workbooks } = window.crossWorkbookDemo;
            window.serializedSources = [];
            for (const key of ['book2', 'book3']) {
                const workbook = workbooks[key];
                const toJSON = workbook.toJSON;
                workbook.toJSON = function (...args) {
                    window.serializedSources.push(key);
                    return toJSON.apply(this, args);
                };
            }
            workbooks.book1.getSheetFromName('Sheet1').setValue(39,7,222);
        });
        await value(peer,'book1','Sheet1',39,7,222);
        assert.deepEqual(await sourceSerializations(target), []);
        checks.push('Book1 value edits leave existing source JSON untouched');

        // H12 was not in the original demo; it exercises both dependency
        // rediscovery and updates outside the former hardcoded F3/E6:E10 cells.
        await source.evaluate(() => window.crossWorkbookDemo.workbooks.book2.getSheetFromName('分析').setValue(11,7,321));
        await target.evaluate(() => window.crossWorkbookDemo.workbooks.book1.getActiveSheet().setFormula(12,1,"='[Book2.xlsx]分析'!H12"));
        await value(target,'book1','Sheet1',12,1,321);
        await value(peer,'book1','Sheet1',12,1,321);
        await source.evaluate(() => window.crossWorkbookDemo.workbooks.book2.getSheetFromName('分析').setValue(11,7,654));
        await value(target,'book1','Sheet1',12,1,654);
        await value(peer,'book1','Sheet1',12,1,654);
        await source.evaluate(() => window.crossWorkbookDemo.workbooks.book2.getSheetFromName('分析').setValue(11,7,null));
        await value(target,'book1','Sheet1',12,1,0);
        checks.push('Arbitrary source cell H12, new formula, remote edit and clearing propagate');

        await source.evaluate(() => window.crossWorkbookDemo.workbooks.book2.getSheetFromName('分析').setValue(12,7,432));
        await value(target,'book2','分析',12,7,432);
        await sourceSerializations(target);
        await target.evaluate(() => window.crossWorkbookDemo.workbooks.book1.getActiveSheet().setFormula(12,1,"='[Book2.xlsx]分析'!H13"));
        await value(target,'book1','Sheet1',12,1,432);
        assert.deepEqual(await sourceSerializations(target), ['book2']);
        checks.push('Changing a reference to a new cell in the same source reloads only that source');

        await source.evaluate(() => window.crossWorkbookDemo.workbooks.book2.getSheetFromName('Sheet1').setValue(5,4,300));
        await value(target,'book1','Sheet1',4,1,890);
        await value(target,'book1','Sheet1',8,1,890);
        await value(target,'book1','Sheet1',10,1,482);
        await value(peer,'book1','Sheet1',10,1,482);
        assert.deepEqual(await sourceSerializations(target), ['book2']);
        checks.push('Source calculated value, range SUM and combined formula refresh together');
        checks.push('Book2 changes serialize Book2 once without reloading Book3 or echoing external cache updates');

        await source3.evaluate(() => window.crossWorkbookDemo.workbooks.book3.getSheetFromName('Sheet1').setValue(5,4,200));
        await value(target,'book1','Sheet1',9,1,553);
        assert.deepEqual(await sourceSerializations(target), ['book3']);
        checks.push('Book3 edits recalculate a cell on a second source sheet');

        await source.evaluate(() => window.crossWorkbookDemo.workbooks.book2.getSheetFromName('分析').setValue(11,7,777));
        await target.evaluate(() => {
            const sheet = window.crossWorkbookDemo.workbooks.book1.getSheetFromName('Sheet1');
            sheet.setFormula(12,1,"='D:\\finance\\[Book2.xlsx]分析'!H12");
            sheet.setFormula(13,1,"='[收入文件.xlsx]Sheet1'!F3");
        });
        const selectors = target.locator('.reference-binding.unresolved select');
        for (const oldCount of [2, 1]) {
            await target.waitForFunction(count => document.querySelectorAll('.reference-binding.unresolved select').length === count, oldCount);
            await selectors.first().selectOption('book2');
        }
        await value(target,'book1','Sheet1',12,1,777);
        await value(target,'book1','Sheet1',13,1,890);
        await value(peer,'book1','Sheet1',13,1,890);
        await peer.close();
        await target.reload();
        await target.waitForFunction(() => {
            const demo = window.crossWorkbookDemo;
            const refs = demo?.discoverReferences() || [];
            return refs.length === 4 && refs.every(ref => demo.resolveSource(ref));
        });
        await value(target,'book1','Sheet1',13,1,890);
        checks.push('Edited formulas discover sources, accept manual name and path mappings, and reuse them after reload');

        await target.click('#show-reference-graph');
        assert.ok(await target.locator('.graph-node').count() > 5);
        await target.getByRole('button', { name: 'Book1.xlsx Sheet1!B5', exact: true }).click();
        assert.match(await target.locator('#graph-details').textContent(), /当前值/);
        await source.evaluate(() => window.crossWorkbookDemo.workbooks.book2.getSheetFromName('Sheet1').setValue(5,4,400));
        await target.waitForFunction(() => document.querySelector('#graph-details').textContent.includes('当前值：990'));
        await target.click('#zoom-in');
        assert.equal(await target.locator('#graph-zoom').textContent(),'110%');
        await target.click('#graph-reset');
        await target.locator('#graph-details button').click();
        assert.equal(await target.locator('#reference-dialog').evaluate(dialog=>dialog.open),false);
        checks.push('Reference graph: generated nodes, actual values, zoom, selection and locate');

        await source.close();
        await target.waitForFunction(() => document.querySelector('#book2-presence').textContent.includes('1 人在线'));
        checks.push('Presence removes disconnected source owner');
        await source3.evaluate(() => window.crossWorkbookDemo.workbooks.book3.getSheetFromName('Sheet1').name('已归档'));
        await target.waitForFunction(() => document.querySelector('#reference-bindings').textContent.includes('缓存值'));
        await target.evaluate(() => {
            const { workbooks, discoverReferences } = window.crossWorkbookDemo;
            for (const { items } of discoverReferences()) {
                for (const { target } of items) {
                    workbooks.book1.getSheetFromName(target.sheetName).setFormula(target.row,target.col,null);
                }
            }
        });
        await target.waitForFunction(() => window.crossWorkbookDemo.discoverReferences().length === 0);
        await target.click('#show-reference-graph');
        assert.equal(await target.locator('#graph-empty').isVisible(),true);
        checks.push('Missing source sheet is labelled as cached; workbook without references shows empty graph');
        assert.deepEqual(errors, []);
        fs.writeFileSync(path.join(__dirname,'verification.json'),JSON.stringify({date:new Date().toISOString(),checks,errors},null,2));
        console.log(JSON.stringify({checks,errors},null,2));
    } finally { await browser.close(); }
})().catch(error => { console.error(error); console.error('COMPLETED', checks, 'ERRORS',errors); process.exitCode=1; });
