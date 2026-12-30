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

const XLSX = require('../js/xlsx.full.min.js');
const { runMigrations } = require('../server/migrations.js');
const appTextsMigration = require('../server/migrations/001-app-texts.js');

const ROOT = path.join(__dirname, '..');
const DEFAULT_TEXT = 'Внимание! Все выявленные «Ошибки» подлежат обязательному исправлению. Если по контрольным вопросам данные заполнены верно, но требуют пояснений, зафиксируйте их в строке «Примечание». После проверки и внесения всех правок выгрузите файл с примечаниями и направьте вместе с корректной итоговой версией отчёта. Строка «Примечание» обязательна к заполнению: пока не заполнены все поля, файл не сформируется.';
const PORT = 3456;
const BASE = 'http://127.0.0.1:' + PORT;

const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'stat-api-test-'));

// Книга минимальная: на пустом «Разделе 0» срабатывают правила шапки.
function testWorkbook() {
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['ООО Тест']]), 'Раздел 0');
    return XLSX.write(book, { type: 'buffer', bookType: 'xlsx' });
}

function multipartBody(fileBuffer, filename) {
    const boundary = '----stattest' + Date.now();
    const head = Buffer.from(
        '--' + boundary + '\r\n' +
        'Content-Disposition: form-data; name="file"; filename="' + filename + '"\r\n' +
        'Content-Type: application/octet-stream\r\n\r\n');
    const tail = Buffer.from('\r\n--' + boundary + '--\r\n');

    return {
        body: Buffer.concat([head, fileBuffer, tail]),
        contentType: 'multipart/form-data; boundary=' + boundary
    };
}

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
            STAT_ADMIN_PASSWORD_HASH: '',
            STAT_TIMEZONE: 'UTC'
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

        console.log('API-ключ');
        res = await fetch(BASE + '/api/api-key');
        check('ключ без входа не отдаётся', () => assert.strictEqual(res.status, 401));

        res = await fetch(BASE + '/api/api-key', { headers: { cookie: auth.cookie } });
        body = await res.json();
        check('до сохранения ключа нет', () => assert.strictEqual(body.exists, false));

        res = await fetch(BASE + '/api/api-key', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json', cookie: auth.cookie },
            body: JSON.stringify({ key: 'short' })
        });
        check('короткий ключ не сохраняется', () => assert.strictEqual(res.status, 400));

        const key1 = 'test-key-0123456789abcdef';
        res = await fetch(BASE + '/api/api-key', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json', cookie: auth.cookie },
            body: JSON.stringify({ key: key1 })
        });
        body = await res.json();
        check('новый ключ сохраняется', () => {
            assert.strictEqual(res.status, 201);
            assert.strictEqual(body.key, key1);
        });

        const keyFile = path.join(dataDir, 'api-key.json');
        check('ключ лёг в файл', () => {
            assert.ok(fs.existsSync(keyFile));
            assert.strictEqual(JSON.parse(fs.readFileSync(keyFile, 'utf8')).key, key1);
        });

        res = await fetch(BASE + '/api/api-key', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json', cookie: auth.cookie },
            body: JSON.stringify({ key: 'another-key-0123456789' })
        });
        check('повторное создание поверх ключа запрещено', () => assert.strictEqual(res.status, 409));

        const key2 = 'test-key-fedcba9876543210';
        res = await fetch(BASE + '/api/api-key', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json', cookie: auth.cookie },
            body: JSON.stringify({ key: key2 })
        });
        body = await res.json();
        check('ключ обновляется', () => {
            assert.strictEqual(res.status, 200);
            assert.strictEqual(body.key, key2);
        });

        console.log('Тексты предупреждений');
        res = await fetch(BASE + '/api/app-texts');
        body = await res.json();
        check('миграция заносит текущий текст предупреждения', () => {
            assert.strictEqual(res.status, 200);
            assert.strictEqual(appTextsMigration.DEFAULT_TEXT, DEFAULT_TEXT);
            assert.deepStrictEqual(body.texts, [DEFAULT_TEXT]);
        });

        const textsFile = path.join(dataDir, 'app-texts.json');
        const migrationsState = JSON.parse(fs.readFileSync(path.join(dataDir, 'migrations.json'), 'utf8'));
        check('дефолтный текст и отметка о миграции записаны на диск', () => {
            assert.deepStrictEqual(JSON.parse(fs.readFileSync(textsFile, 'utf8')).texts, [DEFAULT_TEXT]);
            assert.deepStrictEqual(migrationsState.applied, ['001-app-texts']);
        });

        res = await fetch(BASE + '/api/app-texts', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ texts: ['чужой текст'] })
        });
        check('сохранение текстов без входа запрещено', () => assert.strictEqual(res.status, 401));

        res = await fetch(BASE + '/api/app-texts', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json', cookie: auth.cookie },
            body: JSON.stringify({ texts: 'не массив' })
        });
        check('тексты не-массивом не сохраняются', () => assert.strictEqual(res.status, 400));

        res = await fetch(BASE + '/api/app-texts', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json', cookie: auth.cookie },
            body: JSON.stringify({ texts: ['первый', '   '] })
        });
        body = await res.json();
        check('пустое поле не сохраняется, ошибка указывает его номер', () => {
            assert.strictEqual(res.status, 400);
            assert.ok(Array.isArray(body.problems) && body.problems.some(line => line.includes('№ 2')));
        });

        res = await fetch(BASE + '/api/app-texts', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json', cookie: auth.cookie },
            body: JSON.stringify({ texts: ['первый', 42] })
        });
        check('нестроковое поле не сохраняется', () => assert.strictEqual(res.status, 400));

        res = await fetch(BASE + '/api/app-texts', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json', cookie: auth.cookie },
            body: '{ битый json'
        });
        check('битый JSON не сохраняется', () => assert.strictEqual(res.status, 400));

        const customTexts = ['  Первый важный блок  ', 'Второй блок\nв две строки', 'Третий блок'];
        res = await fetch(BASE + '/api/app-texts', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json', cookie: auth.cookie },
            body: JSON.stringify({ texts: customTexts })
        });
        body = await res.json();
        check('несколько текстовых полей сохраняются по порядку', () => {
            assert.strictEqual(res.status, 200);
            assert.deepStrictEqual(body.texts, ['Первый важный блок', 'Второй блок\nв две строки', 'Третий блок']);
        });

        res = await fetch(BASE + '/api/app-texts');
        body = await res.json();
        check('анонимный клиент получает сохранённые тексты по порядку', () => {
            assert.strictEqual(res.status, 200);
            assert.deepStrictEqual(body.texts, ['Первый важный блок', 'Второй блок\nв две строки', 'Третий блок']);
        });

        check('тексты легли в файл на диске', () => {
            assert.deepStrictEqual(JSON.parse(fs.readFileSync(textsFile, 'utf8')).texts,
                ['Первый важный блок', 'Второй блок\nв две строки', 'Третий блок']);
        });

        check('повторный запуск миграций не сбрасывает сохранённые тексты', () => {
            assert.deepStrictEqual(runMigrations(dataDir), []);
            appTextsMigration.up(dataDir);
            assert.deepStrictEqual(JSON.parse(fs.readFileSync(textsFile, 'utf8')).texts,
                ['Первый важный блок', 'Второй блок\nв две строки', 'Третий блок']);
        });

        res = await fetch(BASE + '/api/app-texts', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json', cookie: auth.cookie },
            body: JSON.stringify({ texts: [] })
        });
        body = await res.json();
        check('пустой список текстов сохраняется', () => {
            assert.strictEqual(res.status, 200);
            assert.deepStrictEqual(body.texts, []);
        });

        console.log('Проверка файла по ключу');
        const xlsx = testWorkbook();

        res = await fetch(BASE + '/api/check', { method: 'POST', body: xlsx });
        check('без ключа проверка запрещена', () => assert.strictEqual(res.status, 401));

        res = await fetch(BASE + '/api/check', {
            method: 'POST',
            headers: { 'X-API-Key': 'wrong-key-0123456789' },
            body: xlsx
        });
        check('с неверным ключом проверка запрещена', () => assert.strictEqual(res.status, 401));

        const wrong = multipartBody(Buffer.from('просто текст, не excel'), 'note.txt');
        res = await fetch(BASE + '/api/check', {
            method: 'POST',
            headers: { 'X-API-Key': key2, 'Content-Type': wrong.contentType },
            body: wrong.body
        });
        check('не Excel отвергается', () => assert.strictEqual(res.status, 415));

        const upload = multipartBody(xlsx, '5ФК.xlsx');
        res = await fetch(BASE + '/api/check', {
            method: 'POST',
            headers: { 'X-API-Key': key2, 'Content-Type': upload.contentType },
            body: upload.body
        });
        body = await res.json();
        check('multipart с xlsx проверяется', () => {
            assert.strictEqual(res.status, 200);
            assert.strictEqual(body.file.name, '5ФК.xlsx');
            assert.ok(body.rules > 100, 'правил: ' + body.rules);
            assert.ok(body.errorsCount > 0, 'ошибок: ' + body.errorsCount);
            assert.ok(body.errors.every(e => typeof e.description === 'string' && Array.isArray(e.cells)));
            assert.ok(body.errors.some(e => e.id !== null), 'в ответе есть id правил');
        });

        res = await fetch(BASE + '/api/check', {
            method: 'POST',
            headers: { 'X-API-Key': key2, 'X-Filename': 'raw.xlsx' },
            body: xlsx
        });
        body = await res.json();
        check('сырое тело запроса тоже принимается', () => {
            assert.strictEqual(res.status, 200);
            assert.ok(body.errorsCount > 0);
        });

        console.log('Статистика для дашборда');
        res = await fetch(BASE + '/api/stats');
        check('GET /api/stats без входа запрещён', () => assert.strictEqual(res.status, 401));

        res = await fetch(BASE + '/api/stats', { headers: { cookie: auth.cookie } });
        const statsBefore = await res.json();
        check('дашборд отдаёт 30 дней и учитывает проверки внешнего API', () => {
            assert.strictEqual(res.status, 200);
            assert.strictEqual(statsBefore.period.days, 30);
            assert.strictEqual(statsBefore.days.length, 30);
            assert.strictEqual(statsBefore.timezone, 'UTC');
            assert.strictEqual(statsBefore.days[29].date, new Date().toISOString().slice(0, 10));
            assert.strictEqual(statsBefore.today.date, statsBefore.days[29].date);
            assert.strictEqual(statsBefore.today.visits, 0);
            assert.strictEqual(statsBefore.today.checks, 2);
            assert.strictEqual(statsBefore.totals.visits, 0);
            assert.strictEqual(statsBefore.totals.checks, 2);
            assert.ok(statsBefore.days.every(day => day.date && typeof day.visits === 'number' && typeof day.checks === 'number'));
        });

        res = await fetch(BASE + '/api/visits', { method: 'POST' });
        check('посещение отмечается без входа', () => assert.strictEqual(res.status, 200));

        res = await fetch(BASE + '/api/checks', { method: 'POST' });
        check('выполненная в браузере проверка отмечается без входа', () => assert.strictEqual(res.status, 200));

        res = await fetch(BASE + '/api/visits', { method: 'POST' });
        check('повторное посещение увеличивает счётчик', () => assert.strictEqual(res.status, 200));

        res = await fetch(BASE + '/api/check', {
            method: 'POST',
            headers: { 'X-API-Key': 'wrong-key-0123456789' },
            body: xlsx
        });
        check('отклонённая внешняя проверка не учитывается', () => assert.strictEqual(res.status, 401));

        res = await fetch(BASE + '/api/stats', { headers: { cookie: auth.cookie } });
        const statsAfter = await res.json();
        check('счётчики растут по дням и не учитывают неудачные проверки', () => {
            assert.strictEqual(res.status, 200);
            assert.strictEqual(statsAfter.today.visits, 2);
            assert.strictEqual(statsAfter.today.checks, 3);
            assert.strictEqual(statsAfter.period.visits, 2);
            assert.strictEqual(statsAfter.period.checks, 3);
            assert.strictEqual(statsAfter.totals.visits, 2);
            assert.strictEqual(statsAfter.totals.checks, 3);
            assert.deepStrictEqual(statsAfter.today, statsAfter.days[29]);
        });

        const statsOnDisk = JSON.parse(fs.readFileSync(path.join(dataDir, 'stats.json'), 'utf8'));
        check('статистика сохраняется в stats.json по дням', () => {
            const saved = statsOnDisk.days[statsAfter.today.date];
            assert.deepStrictEqual(saved, { visits: 2, checks: 3 });
        });

        const future = new Date(Date.UTC(2030, 0, 5, 12));
        const futureKey = future.toISOString().slice(0, 10);
        statsOnDisk.days[futureKey] = { visits: 4, checks: 1 };
        fs.writeFileSync(path.join(dataDir, 'stats.json'), JSON.stringify(statsOnDisk), 'utf8');
        res = await fetch(BASE + '/api/stats', { headers: { cookie: auth.cookie } });
        body = await res.json();
        check('всего за всё время включает дни вне окна дашборда', () => {
            assert.strictEqual(res.status, 200);
            assert.strictEqual(body.today.visits, 2);
            assert.strictEqual(body.totals.visits, 6);
            assert.strictEqual(body.totals.checks, 4);
        });

        fs.writeFileSync(path.join(dataDir, 'stats.json'), '{ битый json', 'utf8');
        res = await fetch(BASE + '/api/stats', { headers: { cookie: auth.cookie } });
        check('повреждённый stats.json даёт 500, а не падение сервера', () => assert.strictEqual(res.status, 500));

        res = await fetch(BASE + '/api/visits', { method: 'POST' });
        check('при повреждённом stats.json сервер продолжает работать', () => assert.strictEqual(res.status, 500));

        fs.rmSync(path.join(dataDir, 'stats.json'));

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
