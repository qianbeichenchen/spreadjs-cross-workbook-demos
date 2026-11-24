import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { Server } from '@grapecity-software/js-collaboration';
import * as OT from '@grapecity-software/js-collaboration-ot';
import { type } from '@grapecity-software/spread-sheets-collaboration';
import { presenceFeature } from '@grapecity-software/js-collaboration-presence';

OT.TypesManager.register(type);

const root = path.dirname(fileURLToPath(import.meta.url));
const publicDir = path.join(root, 'public');
const port = Number(process.env.PORT || 8095);
const mimeTypes = {
    '.css': 'text/css; charset=utf-8',
    '.html': 'text/html; charset=utf-8',
    '.js': 'text/javascript; charset=utf-8',
    '.map': 'application/json; charset=utf-8'
};

const httpServer = http.createServer((req, res) => {
    const pathname = decodeURIComponent(new URL(req.url, `http://${req.headers.host || 'localhost'}`).pathname);
    const requestedPath = pathname === '/' ? '/index.html' : pathname;
    const filePath = path.resolve(publicDir, `.${requestedPath}`);
    if (!filePath.startsWith(`${publicDir}${path.sep}`) && filePath !== path.join(publicDir, 'index.html')) {
        res.writeHead(403).end('Forbidden');
        return;
    }
    fs.readFile(filePath, (error, body) => {
        if (error) {
            res.writeHead(404).end('Not found');
            return;
        }
        res.writeHead(200, { 'Content-Type': mimeTypes[path.extname(filePath)] || 'application/octet-stream' });
        res.end(body);
    });
});

const collabServer = new Server({ httpServer });
const documents = new OT.DocumentServices({ db: new OT.MemoryDb() });
collabServer.useFeature(OT.documentFeature(documents));
collabServer.useFeature(presenceFeature());

httpServer.listen(port, '0.0.0.0', () => {
    console.log(`跨工作簿协同 Demo: http://127.0.0.1:${port}`);
    console.log(`协同 WebSocket: ws://127.0.0.1:${port}`);
    console.log('文档使用内存存储，服务重启后会重置。');
});
