import * as GC from '@grapecity-software/spread-sheets';
import '@grapecity-software/spread-sheets-collaboration-addon';
import { Client } from '@grapecity-software/js-collaboration-client';
import * as OT from '@grapecity-software/js-collaboration-ot-client';
import { type, bind } from '@grapecity-software/spread-sheets-collaboration-client';
import '@grapecity-software/spread-sheets/styles/gc.spread.sheets.excel2013white.css';
import '../public/styles.css';

OT.TypesManager.register(type);

const params = new URLSearchParams(window.location.search);
const serverUrl = params.get('server') || `${window.location.protocol === 'https:' ? 'wss:' : 'ws:'}//${window.location.host}`;
const roomPrefix = params.get('room') || 'cross-workbook-finance-demo-v2';
const roleSelect = document.getElementById('role');
const connectionStatus = document.getElementById('connection-status');
const sourceKeys = ['book2', 'book3'];
const allKeys = ['book1', ...sourceKeys];
const allowedRoles = ['user1', ...sourceKeys.map((key) => key.replace('book', 'user'))];

const financialBooks = {
    book2: {
        title: '收入确认底稿', subject: '营业收入', metricLabel: '本期确认收入', prior: 920,
        rows: [
            ['REV-001', '华东制造客户', '2026-01-08', '产品销售', 235, '已核对'],
            ['REV-002', '华南设备客户', '2026-01-12', '产品销售', 188, '已核对'],
            ['REV-003', '北方服务客户', '2026-01-18', '技术服务', 96, '待复核'],
            ['REV-004', '海外贸易客户', '2026-01-22', '产品销售', 164, '已核对'],
            ['REV-005', '战略客户项目', '2026-01-28', '项目收入', 142, '已核对']
        ]
    },
    book3: {
        title: '应收账款底稿', subject: '应收账款余额', metricLabel: '期末应收余额', prior: 610,
        rows: [
            ['AR-001', '华东制造客户', '2026-01-31', '货款', 182, '账龄 0-30天'],
            ['AR-002', '华南设备客户', '2026-01-31', '货款', 126, '账龄 31-60天'],
            ['AR-003', '北方服务客户', '2026-01-31', '服务款', 74, '账龄 0-30天'],
            ['AR-004', '海外贸易客户', '2026-01-31', '货款', 98, '账龄 61-90天'],
            ['AR-005', '其他客户', '2026-01-31', '货款', 55, '待函证']
        ]
    },
};
roleSelect.value = allowedRoles.includes(params.get('user')) ? params.get('user') : 'user1';
const role = roleSelect.value;
const activeKeys = role === 'user1' ? allKeys : [role.replace('user', 'book')];

roleSelect.addEventListener('change', () => {
    const nextUrl = new URL(window.location.href);
    nextUrl.searchParams.set('user', roleSelect.value);
    window.location.href = nextUrl;
});

const workbookStatus = Object.fromEntries(allKeys.map((key) => [
    key,
    document.getElementById(`${key}-status`)
]));

for (const key of allKeys) {
    const host = document.getElementById(key);
    const panel = host.closest('.workbook-tile') || host.closest('section');
    panel.hidden = !activeKeys.includes(key);
}
document.querySelector('main').classList.toggle('source-editor', role !== 'user1');

const workbooks = Object.fromEntries(activeKeys.map((key) => [
    key,
    new GC.Spread.Sheets.Workbook(document.getElementById(key))
]));

function initializeSheet(key) {
    const sheet = workbooks[key].getActiveSheet();
    sheet.name('Sheet1');
    sheet.setColumnWidth(0, 105);
    sheet.setColumnWidth(1, 170);
    sheet.setColumnWidth(2, 105);
    sheet.setColumnWidth(3, 125);
    sheet.setColumnWidth(4, 90);
    sheet.setColumnWidth(5, 120);
    if (key === 'book1') {
        initializeBook1(sheet);
    } else {
        initializeFinancialSheet(key, sheet);
    }
}

function initializeBook1(sheet) {
    sheet.setColumnWidth(0, 155);
    sheet.setColumnWidth(1, 115);
    sheet.setColumnWidth(2, 115);
    sheet.setColumnWidth(3, 115);
    sheet.setColumnWidth(4, 95);
    sheet.setColumnWidth(5, 120);
    sheet.setValue(0, 0, '财务底稿汇总表');
    sheet.setValue(1, 0, '2026年1月管理层报表 | 单位：万元');
    sheet.setValue(3, 0, '底稿模块');
    sheet.setValue(3, 1, '本期金额');
    sheet.setValue(3, 2, '上期金额');
    sheet.setValue(3, 3, '变动额');
    sheet.setValue(3, 4, '变动率');
    sheet.setValue(3, 5, '取数状态');
    sourceKeys.forEach((sourceKey, index) => {
        const bookName = `${sourceKey.replace('book', 'Book')}.xlsx`;
        const book = financialBooks[sourceKey];
        const row = index + 4;
        const formula = `='[${bookName}]Sheet1'!F3`;
        if (sheet.getValue(row, 0) !== book.subject) sheet.setValue(row, 0, book.subject);
        if (sheet.getFormula(row, 1) !== formula) sheet.setFormula(row, 1, formula);
        sheet.setValue(row, 2, book.prior);
        sheet.setFormula(row, 3, `=B${row + 1}-C${row + 1}`);
        sheet.setFormula(row, 4, `=IF(C${row + 1}=0,0,D${row + 1}/C${row + 1})`);
        sheet.setValue(row, 5, '实时协同');
    });
    const totalRow = sourceKeys.length + 4;
    sheet.setValue(totalRow, 0, '合计 / 组合指标');
    sheet.setFormula(totalRow, 1, `=SUM(B5:B${totalRow})`);
    sheet.setFormula(totalRow, 2, `=SUM(C5:C${totalRow})`);
    sheet.setFormula(totalRow, 3, `=B${totalRow + 1}-C${totalRow + 1}`);
    sheet.setFormula(totalRow, 4, `=IF(C${totalRow + 1}=0,0,D${totalRow + 1}/C${totalRow + 1})`);
    sheet.setValue(totalRow, 5, '自动计算');
    sheet.getRange(0, 0, 1, 6).backColor('#1f4e78');
    sheet.getRange(0, 0, 1, 6).foreColor('#ffffff');
    sheet.getRange(3, 0, 1, 6).backColor('#d9eaf7');
    sheet.getRange(totalRow, 0, 1, 6).backColor('#e2f0d9');
    sheet.getRange(4, 1, sourceKeys.length + 1, 4).formatter('#,##0.0;[Red]-#,##0.0');
    sheet.getRange(4, 4, sourceKeys.length + 1, 1).formatter('0.0%;[Red]-0.0%');
}

function initializeFinancialSheet(key, sheet) {
    const book = financialBooks[key];
    sheet.setValue(0, 0, book.title);
    sheet.setValue(1, 0, `2026年1月 | ${book.subject} | 单位：万元`);
    sheet.setValue(2, 0, book.metricLabel);
    sheet.setValue(2, 4, '本期合计');
    sheet.setFormula(2, 5, '=SUM(E6:E10)');
    ['凭证号', '客户 / 供应商', '业务日期', '科目 / 项目', '金额', '审核状态']
        .forEach((header, col) => sheet.setValue(4, col, header));
    book.rows.forEach((row, index) => {
        row.forEach((value, col) => sheet.setValue(index + 5, col, value));
    });
    sheet.getRange(0, 0, 1, 6).backColor('#1f4e78');
    sheet.getRange(0, 0, 1, 6).foreColor('#ffffff');
    sheet.getRange(2, 0, 1, 6).backColor('#fff2cc');
    sheet.getRange(4, 0, 1, 6).backColor('#d9eaf7');
    sheet.getRange(5, 4, book.rows.length, 1).formatter('#,##0.0;[Red]-#,##0.0');
    sheet.getRange(2, 5, 1, 1).formatter('#,##0.0;[Red]-#,##0.0');
}

function ensureFinancialSheet(key) {
    const sheet = workbooks[key].getActiveSheet();
    const book = financialBooks[key];
    if (sheet.getValue(0, 0) !== book.title) initializeFinancialSheet(key, sheet);
}

function setWorkbookPermission(workbook, canEdit) {
    const collaboration = GC.Spread.Sheets.Collaboration;
    const permission = canEdit
        ? { mode: collaboration.BrowsingMode.edit }
        : {
            mode: collaboration.BrowsingMode.view,
            viewModePermissions:
                collaboration.PermissionTypes.allowNonDataModifyingOperations
                | collaboration.PermissionTypes.allowResizeRowsOrColumns
                | collaboration.PermissionTypes.allowFilter
                | collaboration.PermissionTypes.allowSort
        };
    workbook.collaboration.setPermission(permission);
}

async function connectWorkbook(key, role) {
    const workbook = workbooks[key];
    const owner = key === 'book1' ? 'user1' : key.replace('book', 'user');
    const canEdit = role === owner;
    const roomId = `${roomPrefix}-${key}`;
    const connection = new Client(serverUrl).connect(roomId, {
        auth: { userId: role, userName: role, workbookAccess: canEdit ? 'edit' : 'view' }
    });
    const sharedDoc = new OT.SharedDoc(connection);
    sharedDoc.on('error', (error) => {
        console.error(`${roomId} 协同提交失败:`, error);
        connectionStatus.textContent = `${roomId} 保存失败，请查看控制台`;
        connectionStatus.dataset.state = 'error';
    });

    await sharedDoc.fetch();
    if (!sharedDoc.type) {
        initializeSheet(key);
        try {
            await sharedDoc.create(workbook.collaboration.toSnapshot(), type.uri, {});
        } catch (error) {
            await sharedDoc.fetch();
            if (!sharedDoc.type) throw error;
        }
    }
    setWorkbookPermission(workbook, canEdit);
    await bind(workbook, sharedDoc);
    if (canEdit && key !== 'book1') ensureFinancialSheet(key);
    workbookStatus[key].textContent = `${roomId} · ${canEdit ? '可编辑' : '只读订阅'}`;
    return { connection, sharedDoc };
}

function resolveSourceKey(reference) {
    const referenceName = String(reference.name || '').toLowerCase();
    return sourceKeys.find((key) => {
        const sourceName = key.replace('book', 'Book').toLowerCase();
        return referenceName === sourceName || referenceName === `${sourceName}.xlsx`;
    }) || null;
}

function collectReferencedValues(targetWorkbook, sourceWorkbook, reference) {
    const data = Object.create(null);
    const sheets = new Map();
    const usedRangeType = GC.Spread.Sheets.UsedRangeType;

    for (const item of reference.items || []) {
        if (!targetWorkbook.getSheetFromName(item.target?.sheetName)) continue;
        const ranges = Array.isArray(item.source) ? item.source : [item.source];
        for (const range of ranges) {
            if (!range) continue;
            const { sheetName, row, col, rowCount = 1, colCount = 1 } = range;
            if (!sheets.has(sheetName)) {
                const sheet = sourceWorkbook.getSheetFromName(sheetName);
                const used = sheet?.getUsedRange(usedRangeType.data | usedRangeType.formula);
                sheets.set(sheetName, { sheet, used });
                if (sheet) data[sheetName] = {};
            }

            const { sheet, used } = sheets.get(sheetName);
            if (!used) continue;
            // SpreadJS reports -1 on the unrestricted axis of whole-row/column references.
            const firstRow = row === -1 ? used.row : Math.max(row, used.row);
            const firstCol = col === -1 ? used.col : Math.max(col, used.col);
            const endRow = row === -1 ? used.row + used.rowCount : Math.min(row + rowCount, used.row + used.rowCount);
            const endCol = col === -1 ? used.col + used.colCount : Math.min(col + colCount, used.col + used.colCount);
            for (let r = firstRow; r < endRow; r++) {
                for (let c = firstCol; c < endCol; c++) {
                    const rowData = data[sheetName][r];
                    if (rowData && Object.hasOwn(rowData, c)) continue;
                    const value = sheet.getValue(r, c);
                    if (value != null) (data[sheetName][r] ??= {})[c] = value;
                }
            }
        }
    }

    // A row key keeps an all-blank source sheet present in the external cache.
    for (const sheetData of Object.values(data)) {
        if (!Object.keys(sheetData).length) sheetData[0] = {};
    }

    return data;
}

let refreshingExternalReferences = false;
let lastReferenceSignature;
function refreshExternalReferences(sourceKeysToUpdate = sourceKeys, checkTargetChanges = false) {
    const targetWorkbook = workbooks.book1;
    if (!targetWorkbook || refreshingExternalReferences) return;

    refreshingExternalReferences = true;
    try {
        const references = targetWorkbook.getExternalReferences(true) || [];
        const signature = JSON.stringify(references);
        const requestedSources = new Set(
            checkTargetChanges && signature !== lastReferenceSignature ? sourceKeys : sourceKeysToUpdate
        );
        const calculatedSources = new Set();
        const updates = [];

        for (const reference of references) {
            const sourceKey = resolveSourceKey(reference);
            if (!requestedSources.has(sourceKey)) continue;
            const sourceWorkbook = workbooks[sourceKey];
            if (!calculatedSources.has(sourceKey)) {
                sourceWorkbook.calculate(GC.Spread.Sheets.CalculationType.regular);
                calculatedSources.add(sourceKey);
            }
            const data = collectReferencedValues(targetWorkbook, sourceWorkbook, reference);
            if (Object.keys(data).length) updates.push({ reference, data });
        }
        if (!updates.length) {
            lastReferenceSignature = signature;
            return;
        }

        targetWorkbook.suspendCalcService(false);
        try {
            for (const { reference, data } of updates) {
                // Replace the submitted sheets' cache so cleared source cells disappear.
                targetWorkbook.updateExternalReference(reference.name, data, reference.filePath, false);
            }
        } finally {
            targetWorkbook.resumeCalcService(true);
        }

        // External-reference updates do not reliably invalidate cached formula
        // results in every collaboration update path; explicitly recalculate so
        // the displayed result changes without requiring an edit/Enter keypress.
        targetWorkbook.calculate(GC.Spread.Sheets.CalculationType.all);
        lastReferenceSignature = signature;
        console.log('Book1 外部引用按单元格刷新完成', {
            sources: [...calculatedSources],
            references
        });
    } finally {
        refreshingExternalReferences = false;
    }
}

function refreshExternalReference(sourceKey) {
    refreshExternalReferences([sourceKey]);
}

const pendingRefreshes = new Set();
let refreshFrame = null;
let targetChanged = false;
function scheduleExternalRefresh(sourceKey) {
    if (refreshingExternalReferences) return;
    if (sourceKey) pendingRefreshes.add(sourceKey);
    else targetChanged = true;
    if (refreshFrame !== null) return;
    refreshFrame = window.requestAnimationFrame(() => {
        const sources = [...pendingRefreshes];
        const checkTargetChanges = targetChanged;
        pendingRefreshes.clear();
        targetChanged = false;
        refreshFrame = null;
        refreshExternalReferences(sources, checkTargetChanges);
    });
}

async function start() {
    try {
        const connections = await Promise.all(activeKeys.map((key) => connectWorkbook(key, role)));
        const connectionByKey = Object.fromEntries(activeKeys.map((key, index) => [key, connections[index]]));

        if (role === 'user1') {
            // 页面首次加载或刷新时，按恢复后的源文档快照初始化外部引用。
            refreshExternalReferences(sourceKeys);

            const { Events, RangeChangedAction } = GC.Spread.Sheets;
            const target = workbooks.book1;
            const onTargetChange = () => scheduleExternalRefresh();
            target.bind(Events.CellChanged, onTargetChange);
            target.bind(Events.RangeChanged, (_, args) => {
                if (args.action !== RangeChangedAction.evaluateFormula) onTargetChange();
            });
            target.bind(Events.SheetChanged, onTargetChange);
            connectionByKey.book1.sharedDoc.on('op', onTargetChange);
            connectionByKey.book1.sharedDoc.on('restore', () => sourceKeys.forEach(scheduleExternalRefresh));

            sourceKeys.forEach((key) => {
                const onSourceChange = () => scheduleExternalRefresh(key);
                for (const eventName of ['CellChanged', 'ValueChanged', 'RangeChanged', 'SheetChanged']) {
                    workbooks[key].bind(Events[eventName], onSourceChange);
                }
                // 每个协同文档的远程操作只触发对应外部引用的刷新。
                connectionByKey[key].sharedDoc.on('op', () => scheduleExternalRefresh(key));
                connectionByKey[key].sharedDoc.on('restore', onSourceChange);
            });
            connectionStatus.textContent = `已连接 · ${role} · ${sourceKeys.length} 个外部源`;
            console.log('Book1 外部引用:', workbooks.book1.getExternalReferences());
        } else {
            connectionStatus.textContent = `已连接 · ${role} · 仅同步 ${activeKeys[0].replace('book', 'Book')}`;
        }
        connectionStatus.dataset.state = 'online';
        window.crossWorkbookDemo = { workbooks, connectionByKey, refreshExternalReference, scheduleExternalRefresh };
        console.log('多工作簿协同就绪', { role, rooms: activeKeys.map((key) => `${roomPrefix}-${key}`) });
    } catch (error) {
        console.error('跨工作簿协同初始化失败:', error);
        connectionStatus.textContent = error.message;
        connectionStatus.dataset.state = 'error';
    }
}

start();
