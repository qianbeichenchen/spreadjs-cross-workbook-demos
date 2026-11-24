import { enableDependencies } from './dependencies.js';
import * as GC from '@grapecity-software/spread-sheets';
import '@grapecity-software/spread-sheets-collaboration-addon';
import { Client } from '@grapecity-software/js-collaboration-client';
import * as OT from '@grapecity-software/js-collaboration-ot-client';
import { connectPresence } from './presence.js';
import { type, bind } from '@grapecity-software/spread-sheets-collaboration-client';
import '@grapecity-software/spread-sheets/styles/gc.spread.sheets.excel2013white.css';
import '../public/styles.css';

OT.TypesManager.register(type);

const params = new URLSearchParams(window.location.search);
const serverUrl = params.get('server') || `${window.location.protocol === 'https:' ? 'wss:' : 'ws:'}//${window.location.host}`;
const roomPrefix = params.get('room') || 'cross-workbook-full-reference-v1';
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

const workbookStatus = Object.fromEntries(allKeys.map(key => [key, document.getElementById(key + '-status')]));
for (const key of allKeys) document.getElementById(key + '-panel').hidden = !activeKeys.includes(key);
document.querySelector('main').classList.toggle('source-editor', role !== 'user1');

const workbooks = Object.fromEntries(activeKeys.map((key) => [
    key,
    new GC.Spread.Sheets.Workbook(document.getElementById(key))
]));

function initializeSheet(key) {
    const sheet = workbooks[key].getActiveSheet();
    sheet.name('Sheet1');
    sheet.setColumnWidth(0, 85);
    sheet.setColumnWidth(1, 135);
    sheet.setColumnWidth(2, 95);
    sheet.setColumnWidth(3, 100);
    sheet.setColumnWidth(4, 80);
    sheet.setColumnWidth(5, 120);
    if (key === 'book1') {
        ensureBook1Formulas(sheet);
    } else {
        initializeFinancialSheet(key, sheet);
        const analysis = new GC.Spread.Sheets.Worksheet('分析');
        workbooks[key].addSheet(1, analysis);
        analysis.setValue(0, 0, '分析汇总');
        analysis.setValue(7, 2, '明细金额合计');
        analysis.setFormula(7, 3, '=SUM(Sheet1!E6:E10)');
        analysis.setColumnWidth(2, 140);
        analysis.getCell(7, 3).backColor('#e7dcff');
    }
}

function ensureBook1Formulas(sheet = workbooks.book1.getActiveSheet()) {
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
        const label = `${bookName} · Sheet1!F3`;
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
    sheet.setValue(8, 0, '收入明细范围求和');
    sheet.setFormula(8, 1, "=SUM('[Book2.xlsx]Sheet1'!E6:E10)");
    sheet.setValue(9, 0, '应收分析表取数');
    sheet.setFormula(9, 1, "='[Book3.xlsx]分析'!D8");
    sheet.setValue(10, 0, '两个底稿首笔合计');
    sheet.setFormula(10, 1, "='[Book2.xlsx]Sheet1'!E6+'[Book3.xlsx]Sheet1'!E6");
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
    return permission;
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
    const permission = setWorkbookPermission(workbook, canEdit);
    await bind(workbook, sharedDoc);
    workbookStatus[key].textContent = `${roomId} · ${canEdit ? '可编辑' : '只读订阅'}`;
    const presence = await connectPresence(workbook, connection, key, role, permission);
    return { connection, sharedDoc, presence };
}

async function start() {
    try {
        const connections = await Promise.all(activeKeys.map(key => connectWorkbook(key, role)));
        const connectionByKey = Object.fromEntries(activeKeys.map((key, index) => [key, connections[index]]));
        const dependencies = enableDependencies(workbooks, connectionByKey, roomPrefix);
        connectionStatus.textContent = '已连接 · ' + role;
        connectionStatus.dataset.state = 'online';
        for (const item of connections) {
            item.connection.on('disconnect', () => {
                connectionStatus.textContent = '连接断开 · 等待重连';
                connectionStatus.dataset.state = 'pending';
            });
            item.connection.on('reconnect', () => {
                connectionStatus.textContent = '已重连 · ' + role;
                connectionStatus.dataset.state = 'online';
            });
        }
        window.crossWorkbookDemo = { workbooks, connectionByKey, ...dependencies };
        console.log('整本刷新协同 Demo 就绪', { role, roomPrefix });
    } catch (error) {
        console.error('初始化失败', error);
        connectionStatus.textContent = error.message;
        connectionStatus.dataset.state = 'error';
    }
}
start();
