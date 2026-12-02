/*
 * Тест API управления правилами.
 *
 * Запускает server/server.js на свободном порту с временным каталогом данных,
 * поэтому ни рабочий data/ruleset.json, ни запущенный контейнер не затрагиваются.
 *
 *   node tests/api.test.js
 */
'use strict';

const { spawn } = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const assert = require('assert');

const ROOT = path.join(__dirname, '..');
const PORT = 3456;
const BASE = 'http://127.0.0.1:' + PORT;

const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'stat-api-test-'));

let passed = 0;
const failures = [];

function check(name, fn) {
    try {
        fn();
        passed++;
        console.log('  ok - ' + name);
    } catch (e) {
        failures.push(name + ': ' + e.message);
        console.log('  FAIL - ' + name + ': ' + e.message);
    }
}

const sleep = ms => new Promise(r => setTimeout(r, ms));

async function waitForApi() {
    for (let i = 0; i < 60; i++) {
        try {
            const res = await fetch(BASE + '/api/me');
            if (res.ok) return;
        } catch (e) { /* сервер ещё поднимается */ }
        await sleep(250);
    }
    throw new Error('API не поднялся на порту ' + PORT);
}

async function login(user, password) {
    const res = await fetch(BASE + '/api/login', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ user, password })
    });
    const cookie = (res.headers.get('set-cookie') || '').split(';')[0];
    return { status: res.status, cookie };
}

async function main() {
    const server = spawn(process.execPath, [path.join(ROOT, 'server', 'server.js')], {
        env: Object.assign({}, process.env, {
            PORT: String(PORT),
            DATA_DIR: dataDir,
            STAT_ADMIN_USER: 'stat',
            STAT_ADMIN_PASSWORD: 'fcpsr',
            STAT_ADMIN_PASSWORD_HASH: ''
        }),
        stdio: 'ignore'
    });

    try {
        await waitForApi();

        console.log('Доступ без входа');
        let res = await fetch(BASE + '/api/me');
        let body = await res.json();
        check('GET /api/me без cookie отдаёт пустого пользователя', () => assert.strictEqual(body.user, null));

        res = await fetch(BASE + '/api/ruleset');
        const anonRules = await res.json();
        check('GET /api/ruleset отдаёт массив правил', () => {
            assert.ok(Array.isArray(anonRules));
            assert.ok(anonRules.length > 100, 'правил: ' + anonRules.length);
        });
        check('анониму заметки не отдаются', () => {
            assert.ok(anonRules.every(rule => rule.note === undefined));
        });

        res = await fetch(BASE + '/api/ruleset', { method: 'PUT', body: '[]' });
        check('сохранение без входа запрещено', () => assert.strictEqual(res.status, 401));

        console.log('Вход');
        let auth = await login('stat', 'wrong');
        check('неверный пароль отвергается', () => assert.strictEqual(auth.status, 401));

        auth = await login('stat', 'fcpsr');
        check('верный пароль даёт cookie сессии', () => {
            assert.strictEqual(auth.status, 200);
            assert.ok(auth.cookie.startsWith('stat_sid='));
        });

        res = await fetch(BASE + '/api/me', { headers: { cookie: auth.cookie } });
        body = await res.json();
        check('GET /api/me с cookie отдаёт пользователя', () => assert.strictEqual(body.user, 'stat'));

        console.log('Сохранение');
        res = await fetch(BASE + '/api/ruleset', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json', cookie: auth.cookie },
            body: JSON.stringify([{ id: 1, formula: '=СУММ(', error: 'x' }])
        });
        body = await res.json();
        check('правило с неразбираемой формулой не сохраняется', () => {
            assert.strictEqual(res.status, 400);
            assert.ok(Array.isArray(body.problems) && body.problems.length === 1);
        });

        const withNote = JSON.parse(JSON.stringify(anonRules));
        withNote[0].note = 'проверить вручную';
        withNote[0].disabled = true;

        res = await fetch(BASE + '/api/ruleset', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json', cookie: auth.cookie },
            body: JSON.stringify([{ id: 1, formula: '=1>0', disabled: 'yes' }])
        });
        check('небулево disabled не сохраняется', () => assert.strictEqual(res.status, 400));

        res = await fetch(BASE + '/api/ruleset', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json', cookie: auth.cookie },
            body: JSON.stringify(withNote)
        });
        body = await res.json();
        check('валидный набор сохраняется', () => {
            assert.strictEqual(res.status, 200);
            assert.strictEqual(body.count, withNote.length);
        });

        const saved = JSON.parse(fs.readFileSync(path.join(dataDir, 'ruleset.json'), 'utf8'));
        check('файл на диске содержит сохранённые правила', () => {
            assert.strictEqual(saved.length, withNote.length);
            assert.strictEqual(saved[0].note, 'проверить вручную');
            assert.strictEqual(saved[0].disabled, true);
        });

        const anonAfter = await (await fetch(BASE + '/api/ruleset')).json();
        check('после сохранения заметка анониму не видна', () => {
            assert.strictEqual(anonAfter.length, withNote.length);
            assert.strictEqual(anonAfter[0].note, undefined);
        });

        const adminAfter = await (await fetch(BASE + '/api/ruleset', {
            headers: { cookie: auth.cookie }
        })).json();
        check('вошедшему заметка видна', () => assert.strictEqual(adminAfter[0].note, 'проверить вручную'));

        console.log('Выход');
        res = await fetch(BASE + '/api/logout', { method: 'POST', headers: { cookie: auth.cookie } });
        check('logout отвечает 200', () => assert.strictEqual(res.status, 200));

        res = await fetch(BASE + '/api/me', { headers: { cookie: auth.cookie } });
        body = await res.json();
        check('после logout сессия недействительна', () => assert.strictEqual(body.user, null));
    } finally {
        server.kill();
        fs.rmSync(dataDir, { recursive: true, force: true });
    }
}

main().then(() => {
    console.log('\nПройдено: ' + passed + ', провалено: ' + failures.length);
    if (failures.length) {
        failures.forEach(f => console.log('  - ' + f));
        process.exit(1);
    }
}).catch(e => {
    console.error('ОШИБКА: ' + e.message);
    process.exit(1);
});
