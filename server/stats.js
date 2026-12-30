/*
 * Счётчики посещений и выполненных проверок по дням.
 *
 * Хранятся в data/stats.json: { "days": { "ГГГГ-ММ-ДД": { "visits": N, "checks": M } } }.
 * День определяется по часовому поясу из STAT_TIMEZONE (по умолчанию Europe/Moscow),
 * чтобы сутки на дашборде совпадали с местным временем, а не с UTC контейнера.
 */
'use strict';

const fs = require('fs');

const PERIOD_DAYS = 30;
const KINDS = ['visits', 'checks'];

function dayKey(date, timeZone) {
    const parts = new Intl.DateTimeFormat('en-US', {
        timeZone: timeZone,
        year: 'numeric',
        month: '2-digit',
        day: '2-digit'
    }).formatToParts(date);
    const values = {};
    parts.forEach(function (part) { values[part.type] = part.value; });
    return values.year + '-' + values.month + '-' + values.day;
}

// Сдвигает календарный день «ГГГГ-ММ-ДД» на delta суток (учитывает конец месяца и года).
function shiftDay(key, delta) {
    const parts = key.split('-').map(Number);
    const date = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2] + delta));
    return date.toISOString().slice(0, 10);
}

function count(value) {
    return Number.isFinite(value) && value > 0 ? Math.floor(value) : 0;
}

function emptyDay() {
    return { visits: 0, checks: 0 };
}

// Отсутствие файла — это ещё не было событий, а не ошибка.
function loadDays(file) {
    if (!fs.existsSync(file)) return {};

    const stored = JSON.parse(fs.readFileSync(file, 'utf8'));
    if (!stored || typeof stored !== 'object' || Array.isArray(stored) ||
        !stored.days || typeof stored.days !== 'object' || Array.isArray(stored.days)) {
        throw new Error('stats.json должен содержать объект days');
    }

    const days = {};
    Object.keys(stored.days).forEach(function (key) {
        const value = stored.days[key];
        if (!/^\d{4}-\d{2}-\d{2}$/.test(key)) return;
        if (!value || typeof value !== 'object' || Array.isArray(value)) return;
        days[key] = { visits: count(value.visits), checks: count(value.checks) };
    });
    return days;
}

function saveDays(file, days) {
    const tmp = file + '.tmp';
    fs.writeFileSync(tmp, JSON.stringify({ days: days }, null, 2) + '\n', 'utf8');
    fs.renameSync(tmp, file);
}

// Увеличивает дневной счётчик kind ('visits' или 'checks') на единицу.
function record(file, kind, date, timeZone) {
    if (KINDS.indexOf(kind) === -1) throw new Error('Неизвестный счётчик: ' + kind);

    const days = loadDays(file);
    const key = dayKey(date, timeZone);
    const day = days[key] || (days[key] = emptyDay());
    day[kind] += 1;
    saveDays(file, days);
    return day;
}

// Сводка для дашборда: последние periodDays дней (пустые дни с нулями),
// итоги за период и за всё время.
function snapshot(file, date, timeZone, periodDays) {
    const length = periodDays || PERIOD_DAYS;
    const stored = loadDays(file);
    const today = dayKey(date, timeZone);
    const days = [];
    const period = { visits: 0, checks: 0 };

    for (let offset = length - 1; offset >= 0; offset--) {
        const key = shiftDay(today, -offset);
        const saved = stored[key] || emptyDay();
        days.push({ date: key, visits: saved.visits, checks: saved.checks });
        period.visits += saved.visits;
        period.checks += saved.checks;
    }

    const totals = { visits: 0, checks: 0 };
    Object.keys(stored).forEach(function (key) {
        totals.visits += stored[key].visits;
        totals.checks += stored[key].checks;
    });

    return {
        days: days,
        today: days[days.length - 1],
        period: { days: length, visits: period.visits, checks: period.checks },
        totals: totals,
        timezone: timeZone
    };
}

module.exports = {
    PERIOD_DAYS: PERIOD_DAYS,
    dayKey: dayKey,
    shiftDay: shiftDay,
    loadDays: loadDays,
    record: record,
    snapshot: snapshot
};
