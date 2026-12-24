/*
 * Проверка запуска API из состава образа stat-api без Docker:
 * COPY-строки server/Dockerfile воспроизводятся во временном каталоге,
 * затем сервер стартует из этой копии и пускает администратора.
 *
 *   node tests/image.test.js
 */
'use strict';

const { spawn } = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const assert = require('assert');

const ROOT = path.join(__dirname, '..');
const PORT = 3457;
const BASE = 'http://127.0.0.1:' + PORT;
const stage = fs.mkdtempSync(path.join(os.tmpdir(), 'stat-image-test-'));
const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'stat-image-data-'));

function stageImage() {
    let workdir = '';
    let cmd = [];
    const lines = fs.readFileSync(path.join(ROOT, 'server', 'Dockerfile'), 'utf8').split(/\r?\n/);

    for (const raw of lines) {
        const line = raw.trim();
        const copy = /^COPY\s+(.+)$/.exec(line);
        if (copy) {
            const parts = copy[1].split(/\s+/);
            const dest = parts.pop().replace(/^\/+/, '');
            const destAbs = path.join(stage, dest);
            for (const src of parts) {
                const srcAbs = path.join(ROOT, src);
                if (fs.statSync(srcAbs).isDirectory()) {
                    fs.cpSync(srcAbs, destAbs, { recursive: true });
                } else if (dest.endsWith('/')) {
                    fs.mkdirSync(destAbs, { recursive: true });
                    fs.copyFileSync(srcAbs, path.join(destAbs, path.basename(src)));
                } else {
                    fs.mkdirSync(path.dirname(destAbs), { recursive: true });
                    fs.copyFileSync(srcAbs, destAbs);
                }
            }
            continue;
        }
        const wd = /^WORKDIR\s+(\S+)$/.exec(line);
        if (wd) workdir = wd[1];
        const c = /^CMD\s+(\[.*\])$/.exec(line);
        if (c) cmd = JSON.parse(c[1]);
    }

    return {
        cwd: path.join(stage, workdir.replace(/^\/+/, '')),
        args: cmd.slice(1)
    };
}

const sleep = ms => new Promise(r => setTimeout(r, ms));

async function main() {
    const image = stageImage();
    const server = spawn(process.execPath, image.args, {
        cwd: image.cwd,
        env: Object.assign({}, process.env, {
            PORT: String(PORT),
            DATA_DIR: dataDir,
            STAT_ADMIN_USER: 'stat',
            STAT_ADMIN_PASSWORD: 'fcpsr',
            STAT_ADMIN_PASSWORD_HASH: ''
        }),
        stdio: ['ignore', 'pipe', 'pipe']
    });
    let output = '';
    server.stdout.on('data', d => { output += d; });
    server.stderr.on('data', d => { output += d; });

    try {
        let up = false;
        for (let i = 0; i < 40; i++) {
            if (server.exitCode !== null) break;
            try {
                const res = await fetch(BASE + '/api/me');
                if (res.ok) { up = true; break; }
            } catch (e) { /* сервер ещё поднимается */ }
            await sleep(250);
        }
        assert.ok(up, 'API из состава образа не запустился:\n' + output.trim());

        const login = await fetch(BASE + '/api/login', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ user: 'stat', password: 'fcpsr' })
        });
        assert.strictEqual(login.status, 200, 'вход администратора из образа должен вернуть 200');
        const cookie = (login.headers.get('set-cookie') || '').split(';')[0];
        assert.ok(cookie.startsWith('stat_sid='), 'после входа должна выставиться сессионная cookie');

        const me = await (await fetch(BASE + '/api/me', { headers: { cookie } })).json();
        assert.strictEqual(me.user, 'stat');

        const texts = await fetch(BASE + '/api/app-texts');
        assert.strictEqual(texts.status, 200, 'миграция текстов должна примениться при старте');

        console.log('ok - API из состава образа запускается, применяет миграции и пускает администратора');
    } catch (e) {
        console.error(output.trim());
        throw e;
    } finally {
        server.kill();
        fs.rmSync(stage, { recursive: true, force: true });
        fs.rmSync(dataDir, { recursive: true, force: true });
    }
}

main().catch(e => {
    console.error('ОШИБКА: ' + e.message);
    process.exit(1);
});
