/*
 * Модульные проверки счётчиков дашборда: границы суток по часовому поясу,
 * заполнение периода нулями, итоги за всё время и устойчивость к битому файлу.
 *
 *   node tests/stats.test.js
 */
'use strict';

const fs = require('fs');
const os = require('os');
const path = require('path');
const assert = require('assert');

const STATS = require('../server/stats.js');

const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'stat-stats-test-'));
const file = path.join(dir, 'stats.json');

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

function fresh() {
    fs.rmSync(file, { force: true });
}

function write(data) {
    fs.writeFileSync(file, JSON.stringify(data), 'utf8');
}

try {
    console.log('Границы суток');
    check('вечер по UTC — уже следующие сутки по Москве', () => {
        const instant = new Date('2026-12-30T22:30:00Z');
        assert.strictEqual(STATS.dayKey(instant, 'UTC'), '2026-12-30');
        assert.strictEqual(STATS.dayKey(instant, 'Europe/Moscow'), '2026-12-31');
    });

    check('летом Москва тоже UTC+3', () => {
        const instant = new Date('2026-07-01T21:00:00Z');
        assert.strictEqual(STATS.dayKey(instant, 'Europe/Moscow'), '2026-07-02');
    });

    check('сдвиг дня проходит через конец месяца, года и високосный февраль', () => {
        assert.strictEqual(STATS.shiftDay('2026-12-31', 1), '2027-01-01');
        assert.strictEqual(STATS.shiftDay('2027-01-01', -1), '2026-12-31');
        assert.strictEqual(STATS.shiftDay('2026-03-01', -1), '2026-02-28');
        assert.strictEqual(STATS.shiftDay('2024-03-01', -1), '2024-02-29');
        assert.strictEqual(STATS.shiftDay('2026-01-01', -29), '2025-12-03');
    });

    console.log('Запись и сводка');
    check('без файла дашборд показывает 30 пустых дней', () => {
        fresh();
        const now = new Date('2026-12-30T10:00:00Z');
        const snap = STATS.snapshot(file, now, 'Europe/Moscow');
        assert.strictEqual(snap.days.length, 30);
        assert.strictEqual(snap.days[0].date, '2026-12-01');
        assert.strictEqual(snap.days[29].date, '2026-12-30');
        assert.deepStrictEqual(snap.today, { date: '2026-12-30', visits: 0, checks: 0 });
        assert.deepStrictEqual(snap.period, { days: 30, visits: 0, checks: 0 });
        assert.deepStrictEqual(snap.totals, { visits: 0, checks: 0 });
        assert.strictEqual(snap.timezone, 'Europe/Moscow');
        assert.ok(fs.existsSync(file) === false, 'чтение не должно создавать файл');
    });

    check('посещения и проверки считаются раздельно и ложатся в файл', () => {
        fresh();
        const now = new Date('2026-12-30T10:00:00Z');
        STATS.record(file, 'visits', now, 'Europe/Moscow');
        STATS.record(file, 'visits', now, 'Europe/Moscow');
        STATS.record(file, 'checks', now, 'Europe/Moscow');
        assert.deepStrictEqual(JSON.parse(fs.readFileSync(file, 'utf8')),
            { days: { '2026-12-30': { visits: 2, checks: 1 } } });

        const snap = STATS.snapshot(file, now, 'Europe/Moscow');
        assert.deepStrictEqual(snap.today, { date: '2026-12-30', visits: 2, checks: 1 });
        assert.deepStrictEqual(snap.period, { days: 30, visits: 2, checks: 1 });
        assert.deepStrictEqual(snap.totals, { visits: 2, checks: 1 });
    });

    check('вечернее событие по Москве попадает в следующий день', () => {
        fresh();
        const lateUtc = new Date('2026-12-30T22:30:00Z');
        STATS.record(file, 'visits', lateUtc, 'Europe/Moscow');
        assert.deepStrictEqual(STATS.loadDays(file), { '2026-12-31': { visits: 1, checks: 0 } });
        assert.deepStrictEqual(STATS.snapshot(file, lateUtc, 'Europe/Moscow').today,
            { date: '2026-12-31', visits: 1, checks: 0 });
    });

    check('период заполняет пропущенные дни нулями и не берёт старые дни', () => {
        fresh();
        write({
            days: {
                '2026-11-01': { visits: 7, checks: 3 },
                '2026-12-10': { visits: 2, checks: 1 },
                '2026-12-30': { visits: 1, checks: 0 },
                '2030-01-01': { visits: 5, checks: 5 }
            }
        });
        const snap = STATS.snapshot(file, new Date('2026-12-30T10:00:00Z'), 'Europe/Moscow');
        assert.strictEqual(snap.days.length, 30);
        assert.deepStrictEqual(snap.days.find(day => day.date === '2026-12-10'), { date: '2026-12-10', visits: 2, checks: 1 });
        assert.deepStrictEqual(snap.days.find(day => day.date === '2026-12-15'), { date: '2026-12-15', visits: 0, checks: 0 });
        assert.strictEqual(snap.days.some(day => day.date === '2026-11-01'), false);
        assert.deepStrictEqual(snap.period, { days: 30, visits: 3, checks: 1 });
        assert.deepStrictEqual(snap.totals, { visits: 15, checks: 9 });
    });

    check('отрицательные и нечисловые значения из файла читаются как нули', () => {
        fresh();
        write({
            days: {
                '2026-12-30': { visits: -3, checks: 'много' },
                '2026-12-29': { visits: 2.9, checks: 1.2 },
                'плохой ключ': { visits: 10, checks: 10 },
                '2026-12-28': null
            }
        });
        const snap = STATS.snapshot(file, new Date('2026-12-30T10:00:00Z'), 'Europe/Moscow');
        assert.deepStrictEqual(snap.today, { date: '2026-12-30', visits: 0, checks: 0 });
        assert.deepStrictEqual(snap.days[28], { date: '2026-12-29', visits: 2, checks: 1 });
        assert.deepStrictEqual(snap.days[27], { date: '2026-12-28', visits: 0, checks: 0 });
        assert.deepStrictEqual(snap.totals, { visits: 2, checks: 1 });
    });

    console.log('Ошибки');
    check('битый JSON и неверная структура не считаются пустой статистикой', () => {
        fs.writeFileSync(file, '{ битый json', 'utf8');
        assert.throws(() => STATS.snapshot(file, new Date(), 'UTC'));
        assert.throws(() => STATS.record(file, 'visits', new Date(), 'UTC'));

        write({ visits: 5 });
        assert.throws(() => STATS.loadDays(file), /days/);

        write({ days: [] });
        assert.throws(() => STATS.loadDays(file), /days/);
    });

    check('неизвестный счётчик не пишется в файл', () => {
        fresh();
        assert.throws(() => STATS.record(file, 'clicks', new Date(), 'UTC'), /Неизвестный счётчик/);
        assert.strictEqual(fs.existsSync(file), false);
    });

    check('неизвестный часовой пояс — ошибка, а не молчаливый UTC', () => {
        fresh();
        assert.throws(() => STATS.record(file, 'visits', new Date(), 'Mars/Olympus'));
        assert.strictEqual(fs.existsSync(file), false);
    });
} finally {
    fs.rmSync(dir, { recursive: true, force: true });
}

console.log('\nПройдено: ' + passed + ', провалено: ' + failures.length);
if (failures.length) {
    failures.forEach(f => console.log('  - ' + f));
    process.exit(1);
}
