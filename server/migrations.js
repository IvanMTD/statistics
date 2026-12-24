/*
 * Миграции файлового хранилища data/.
 *
 * Отдельной СУБД у приложения нет: правила, API-ключ и настройки лежат в JSON-файлах
 * каталога DATA_DIR. Миграции меняют эти файлы по очереди, а применённые id
 * записываются в data/migrations.json, чтобы при следующем запуске не выполнять их снова.
 */
'use strict';

const fs = require('fs');
const path = require('path');

const MIGRATIONS_DIR = path.join(__dirname, 'migrations');
const STATE_FILE = 'migrations.json';

function loadMigrations() {
    return fs.readdirSync(MIGRATIONS_DIR)
        .filter(function (name) { return /^\d+.*\.js$/.test(name); })
        .sort()
        .map(function (name) {
            const migration = require(path.join(MIGRATIONS_DIR, name));
            if (!migration || typeof migration.id !== 'string' || typeof migration.up !== 'function') {
                throw new Error('миграция ' + name + ' должна экспортировать id и up(dataDir)');
            }
            return migration;
        });
}

function readApplied(stateFile) {
    if (!fs.existsSync(stateFile)) return [];
    const state = JSON.parse(fs.readFileSync(stateFile, 'utf8'));
    if (!state || !Array.isArray(state.applied)) {
        throw new Error(STATE_FILE + ': ожидался объект с массивом applied');
    }
    return state.applied.slice();
}

function writeApplied(stateFile, applied) {
    const tmp = stateFile + '.tmp';
    fs.writeFileSync(tmp, JSON.stringify({ applied: applied }, null, 2) + '\n', 'utf8');
    fs.renameSync(tmp, stateFile);
}

// Применяет ещё не выполненные миграции по порядку и возвращает их id.
// migrations можно передать явно (для тестов), иначе берутся файлы из server/migrations.
function runMigrations(dataDir, migrations) {
    fs.mkdirSync(dataDir, { recursive: true });
    const list = migrations || loadMigrations();
    const stateFile = path.join(dataDir, STATE_FILE);
    const applied = readApplied(stateFile);
    const done = [];

    for (const migration of list) {
        if (applied.indexOf(migration.id) !== -1) continue;
        migration.up(dataDir);
        applied.push(migration.id);
        writeApplied(stateFile, applied);
        done.push(migration.id);
    }

    return done;
}

module.exports = { runMigrations: runMigrations, loadMigrations: loadMigrations };
