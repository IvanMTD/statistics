/*
 * API для управления набором правил проверки.
 *
 * Правила лежат в data/ruleset.json. Читать их может любой (проверка книги
 * выполняется в браузере), менять — только после входа под одной учётной
 * записью. Заметки оператора (поле note) анонимным клиентам не отдаются.
 */
'use strict';

const http = require('http');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const ENGINE = require('../js/formula-engine.js');
const PARSER = require('../js/parser.js');
const XLSX = require('../js/xlsx.full.min.js');
const { runMigrations } = require('./migrations.js');
const STATS = require('./stats.js');

const PORT = Number(process.env.PORT || 3000);
const DATA_DIR = process.env.DATA_DIR || path.join(__dirname, '..', 'data');
const RULES_FILE = path.join(DATA_DIR, 'ruleset.json');
const KEY_FILE = path.join(DATA_DIR, 'api-key.json');
const TEXTS_FILE = path.join(DATA_DIR, 'app-texts.json');
const STATS_FILE = path.join(DATA_DIR, 'stats.json');
const STATS_TIMEZONE = process.env.STAT_TIMEZONE || 'Europe/Moscow';
const SEED_FILE = process.env.SEED_FILE || path.join(__dirname, '..', 'ruleset.json');

const ADMIN_USER = process.env.STAT_ADMIN_USER || 'stat';
const ADMIN_PASSWORD = process.env.STAT_ADMIN_PASSWORD || '';
const ADMIN_PASSWORD_HASH = process.env.STAT_ADMIN_PASSWORD_HASH || '';

const SESSION_TTL = 8 * 60 * 60 * 1000;
const MAX_BODY = 2 * 1024 * 1024;
const MAX_CHECK_BODY = 10 * 1024 * 1024;
const LOGIN_WINDOW = 10 * 60 * 1000;
const LOGIN_LIMIT = 10;
const MAX_TEXTS = 50;
const MAX_TEXT_LENGTH = 5000;

const sessions = new Map();
const loginFailures = new Map();

// --- пароль ---------------------------------------------------------------

function passwordMatches(plain) {
    if (ADMIN_PASSWORD_HASH) {
        const parts = ADMIN_PASSWORD_HASH.split('$');
        if (parts.length !== 3 || parts[0] !== 'scrypt') return false;
        const expected = Buffer.from(parts[2], 'hex');
        const actual = crypto.scryptSync(plain, Buffer.from(parts[1], 'hex'), expected.length);
        return crypto.timingSafeEqual(expected, actual);
    }
    if (!ADMIN_PASSWORD) return false;
    const a = Buffer.from(plain);
    const b = Buffer.from(ADMIN_PASSWORD);
    return a.length === b.length && crypto.timingSafeEqual(a, b);
}

// --- сессии ---------------------------------------------------------------

function parseCookies(header) {
    const out = {};
    for (const part of String(header || '').split(';')) {
        const i = part.indexOf('=');
        if (i === -1) continue;
        out[part.slice(0, i).trim()] = part.slice(i + 1).trim();
    }
    return out;
}

function currentUser(req) {
    const token = parseCookies(req.headers.cookie).stat_sid;
    if (!token) return null;
    const session = sessions.get(token);
    if (!session || session.expires < Date.now()) {
        sessions.delete(token);
        return null;
    }
    return session.user;
}

function sessionCookie(token, maxAge, secure) {
    let value = 'stat_sid=' + token + '; HttpOnly; SameSite=Lax; Path=/; Max-Age=' + maxAge;
    if (secure) value += '; Secure';
    return value;
}

function isSecure(req) {
    return String(req.headers['x-forwarded-proto'] || '').toLowerCase() === 'https';
}

// --- API-ключ -------------------------------------------------------------

function readKey() {
    try {
        const stored = JSON.parse(fs.readFileSync(KEY_FILE, 'utf8'));
        if (!stored || typeof stored.key !== 'string' || !stored.key) return null;
        return stored;
    } catch (e) {
        return null;
    }
}

function writeKey(key) {
    const data = { key: key, updated: new Date().toISOString() };
    const tmp = KEY_FILE + '.tmp';
    fs.writeFileSync(tmp, JSON.stringify(data, null, 2) + '\n', 'utf8');
    fs.chmodSync(tmp, 0o600);
    fs.renameSync(tmp, KEY_FILE);
    return data;
}

// Ключ — печатные символы без пробелов, от 16 до 128 знаков.
function keyProblem(key) {
    if (typeof key !== 'string') return 'ключ должен быть строкой';
    if (key.length < 16) return 'ключ короче 16 символов';
    if (key.length > 128) return 'ключ длиннее 128 символов';
    if (!/^[\x21-\x7e]+$/.test(key)) return 'в ключе есть пробелы или непечатные символы';
    return null;
}

function keyMatches(provided, stored) {
    const a = Buffer.from(String(provided || ''));
    const b = Buffer.from(String(stored || ''));
    return a.length === b.length && a.length > 0 && crypto.timingSafeEqual(a, b);
}

// --- тексты предупреждений ------------------------------------------------

function readTexts() {
    const stored = JSON.parse(fs.readFileSync(TEXTS_FILE, 'utf8'));
    if (!stored || !Array.isArray(stored.texts)) {
        throw new Error('app-texts.json должен содержать массив texts');
    }
    return stored.texts;
}

function writeTexts(texts) {
    const data = { texts: texts };
    const tmp = TEXTS_FILE + '.tmp';
    fs.writeFileSync(tmp, JSON.stringify(data, null, 2) + '\n', 'utf8');
    fs.renameSync(tmp, TEXTS_FILE);
    return data;
}

function textProblems(texts) {
    if (!Array.isArray(texts)) return ['Ожидался массив texts'];
    if (texts.length > MAX_TEXTS) return ['Слишком много полей: максимум ' + MAX_TEXTS];

    const problems = [];
    texts.forEach(function (text, index) {
        const where = 'Поле № ' + (index + 1) + ': ';
        if (typeof text !== 'string') problems.push(where + 'текст должен быть строкой');
        else if (!text.trim()) problems.push(where + 'текст не заполнен');
        else if (text.length > MAX_TEXT_LENGTH) {
            problems.push(where + 'текст длиннее ' + MAX_TEXT_LENGTH + ' символов');
        }
    });
    return problems;
}

// --- разбор загруженного файла -------------------------------------------

function parseMultipart(buffer, boundary) {
    const delimiter = Buffer.from('--' + boundary);
    const parts = [];
    let start = buffer.indexOf(delimiter);

    while (start !== -1) {
        let from = start + delimiter.length;

        // завершающий «--boundary--»
        if (buffer[from] === 0x2d && buffer[from + 1] === 0x2d) break;
        if (buffer[from] === 0x0d && buffer[from + 1] === 0x0a) from += 2;

        const next = buffer.indexOf(delimiter, from);
        if (next < 0) break;

        let end = next;
        if (buffer[end - 2] === 0x0d && buffer[end - 1] === 0x0a) end -= 2;

        const chunk = buffer.slice(from, end);
        const split = chunk.indexOf('\r\n\r\n');

        if (split > 0) {
            parts.push({
                head: chunk.slice(0, split).toString('utf8'),
                body: chunk.slice(split + 4)
            });
        }

        start = next;
    }

    return parts;
}

function extractUpload(req, body) {
    const type = String(req.headers['content-type'] || '');
    const fallbackName = String(req.headers['x-filename'] || 'upload.xlsx');

    if (type.indexOf('multipart/form-data') === -1) {
        // тело целиком — файл; так проще вызывать из скриптов
        return { name: fallbackName, body: body };
    }

    const match = /boundary=(?:"([^"]+)"|([^;]+))/i.exec(type);
    if (!match) return null;

    const boundary = (match[1] || match[2]).trim();
    if (!boundary) return null;

    for (const part of parseMultipart(body, boundary)) {
        const filename = /filename="([^"]*)"/i.exec(part.head);
        if (filename) return { name: filename[1] || fallbackName, body: part.body };
    }

    return null;
}

// xlsx — это zip (PK\x03\x04), xls — OLE2 (D0 CF 11 E0 ...)
function looksLikeExcel(buffer) {
    if (!buffer || buffer.length < 8) return false;
    const zip = buffer[0] === 0x50 && buffer[1] === 0x4b && buffer[2] === 0x03 && buffer[3] === 0x04;
    const ole = buffer[0] === 0xd0 && buffer[1] === 0xcf && buffer[2] === 0x11 && buffer[3] === 0xe0;
    return zip || ole;
}

// --- данные ---------------------------------------------------------------

function readRules() {
    const text = fs.readFileSync(RULES_FILE, 'utf8');
    const rules = JSON.parse(text);
    if (!Array.isArray(rules)) throw new Error('ruleset.json должен быть массивом');
    return rules;
}

function writeRules(rules) {
    const tmp = RULES_FILE + '.tmp';
    fs.writeFileSync(tmp, JSON.stringify(rules, null, 2) + '\n', 'utf8');
    fs.renameSync(tmp, RULES_FILE);
}

// Отметка события для дашборда. Ошибка записи не должна ломать проверку книги:
// сообщаем о ней в лог, а вызывающий код сам решает, что ответить клиенту.
function recordEvent(kind) {
    try {
        STATS.record(STATS_FILE, kind, new Date(), STATS_TIMEZONE);
        return true;
    } catch (e) {
        console.error('Не удалось записать статистику (' + kind + ') в ' + STATS_FILE + ': ' + e.message);
        return false;
    }
}

function ensureDataDir() {
    fs.mkdirSync(DATA_DIR, { recursive: true });
    if (fs.existsSync(RULES_FILE)) return;

    const seed = fs.readFileSync(SEED_FILE, 'utf8');
    const rules = JSON.parse(seed);
    if (!Array.isArray(rules)) throw new Error('файл-образец не является массивом правил');
    fs.writeFileSync(RULES_FILE, seed, 'utf8');
    console.log('Создан ' + RULES_FILE + ' из ' + SEED_FILE);
}

// Правило, формулу которого движок не разбирает, при проверке книги молча
// выпадает из работы — поэтому такие правила не сохраняем.
function validateRules(rules) {
    const problems = [];

    for (let i = 0; i < rules.length; i++) {
        const rule = rules[i];
        const where = rule && rule.id !== undefined ? 'id ' + rule.id : '№ ' + (i + 1);

        if (!rule || typeof rule !== 'object' || Array.isArray(rule)) {
            problems.push(where + ': правило должно быть объектом');
            continue;
        }
        if (rule.formula !== undefined && typeof rule.formula !== 'string') {
            problems.push(where + ': formula должна быть строкой');
            continue;
        }
        if (rule.note !== undefined && typeof rule.note !== 'string') {
            problems.push(where + ': note должна быть строкой');
            continue;
        }
        if (rule.disabled !== undefined && typeof rule.disabled !== 'boolean') {
            problems.push(where + ': disabled должен быть true или false');
            continue;
        }
        if (rule.rows !== undefined && !Array.isArray(rule.rows)) {
            problems.push(where + ': rows должен быть массивом');
            continue;
        }
        if (rule.ranges !== undefined && !Array.isArray(rule.ranges)) {
            problems.push(where + ': ranges должен быть массивом');
            continue;
        }
        if (!rule.formula) continue;

        try {
            ENGINE.parseFormula(rule.formula);
        } catch (e) {
            problems.push(where + ': формула не разбирается — ' + e.message);
        }
    }

    return problems;
}

// --- HTTP -----------------------------------------------------------------

function json(res, status, body) {
    const text = JSON.stringify(body);
    res.writeHead(status, {
        'Content-Type': 'application/json; charset=utf-8',
        'Content-Length': Buffer.byteLength(text),
        'Cache-Control': 'no-store'
    });
    res.end(text);
}

function readBody(req) {
    return new Promise(function (resolve, reject) {
        let size = 0;
        const chunks = [];
        req.on('data', function (chunk) {
            size += chunk.length;
            if (size > MAX_BODY) {
                reject(new Error('запрос слишком большой'));
                req.destroy();
                return;
            }
            chunks.push(chunk);
        });
        req.on('end', function () { resolve(Buffer.concat(chunks).toString('utf8')); });
        req.on('error', reject);
    });
}

function readBodyBuffer(req, limit) {
    return new Promise(function (resolve, reject) {
        let size = 0;
        const chunks = [];
        req.on('data', function (chunk) {
            size += chunk.length;
            if (size > limit) {
                const error = new Error('запрос слишком большой');
                error.tooLarge = true;
                reject(error);
                req.destroy();
                return;
            }
            chunks.push(chunk);
        });
        req.on('end', function () { resolve(Buffer.concat(chunks)); });
        req.on('error', reject);
    });
}

function loginBlocked(ip) {
    const record = loginFailures.get(ip);
    if (!record) return false;
    if (record.until < Date.now()) {
        loginFailures.delete(ip);
        return false;
    }
    return record.count >= LOGIN_LIMIT;
}

function registerFailure(ip) {
    const now = Date.now();
    const record = loginFailures.get(ip);
    if (!record || record.until < now) {
        loginFailures.set(ip, { count: 1, until: now + LOGIN_WINDOW });
        return;
    }
    record.count++;
}

function clientIp(req) {
    return String(req.headers['x-real-ip'] || req.socket.remoteAddress || '');
}

async function handle(req, res) {
    const url = new URL(req.url, 'http://localhost');
    const route = url.pathname;

    if (route === '/api/me' && req.method === 'GET') {
        return json(res, 200, { user: currentUser(req) });
    }

    if (route === '/api/login' && req.method === 'POST') {
        const ip = clientIp(req);
        if (loginBlocked(ip)) {
            return json(res, 429, { error: 'Слишком много попыток входа, попробуйте позже' });
        }

        let data;
        try {
            data = JSON.parse(await readBody(req) || '{}');
        } catch (e) {
            return json(res, 400, { error: 'Некорректный запрос' });
        }

        const userOk = String(data.user || '') === ADMIN_USER;
        const passOk = passwordMatches(String(data.password || ''));

        if (!userOk || !passOk) {
            registerFailure(ip);
            return json(res, 401, { error: 'Неверный пользователь или пароль' });
        }

        loginFailures.delete(ip);
        const token = crypto.randomBytes(32).toString('hex');
        sessions.set(token, { user: ADMIN_USER, expires: Date.now() + SESSION_TTL });
        res.setHeader('Set-Cookie', sessionCookie(token, SESSION_TTL / 1000, isSecure(req)));
        return json(res, 200, { user: ADMIN_USER });
    }

    if (route === '/api/logout' && req.method === 'POST') {
        const token = parseCookies(req.headers.cookie).stat_sid;
        if (token) sessions.delete(token);
        res.setHeader('Set-Cookie', sessionCookie('', 0, isSecure(req)));
        return json(res, 200, { user: null });
    }

    if (route === '/api/ruleset' && req.method === 'GET') {
        let rules;
        try {
            rules = readRules();
        } catch (e) {
            console.error('Не удалось прочитать ' + RULES_FILE + ': ' + e.message);
            return json(res, 500, { error: 'Файл правил повреждён или недоступен' });
        }

        if (!currentUser(req)) {
            rules = rules.map(function (rule) {
                if (!rule || rule.note === undefined) return rule;
                const copy = Object.assign({}, rule);
                delete copy.note;
                return copy;
            });
        }
        return json(res, 200, rules);
    }

    if (route === '/api/ruleset' && req.method === 'PUT') {
        if (!currentUser(req)) {
            return json(res, 401, { error: 'Требуется вход' });
        }

        let rules;
        try {
            rules = JSON.parse(await readBody(req));
        } catch (e) {
            return json(res, 400, { error: 'Некорректный JSON' });
        }

        if (!Array.isArray(rules)) {
            return json(res, 400, { error: 'Ожидался массив правил' });
        }

        const problems = validateRules(rules);
        if (problems.length) {
            return json(res, 400, { error: 'Правила не сохранены', problems: problems });
        }

        try {
            writeRules(rules);
        } catch (e) {
            console.error('Не удалось записать ' + RULES_FILE + ': ' + e.message);
            return json(res, 500, { error: 'Не удалось сохранить правила' });
        }

        return json(res, 200, { count: rules.length });
    }

    if (route === '/api/api-key' && req.method === 'GET') {
        if (!currentUser(req)) return json(res, 401, { error: 'Требуется вход' });

        const stored = readKey();
        if (!stored) return json(res, 200, { exists: false });
        return json(res, 200, { exists: true, key: stored.key, updated: stored.updated });
    }

    if (route === '/api/api-key' && (req.method === 'POST' || req.method === 'PUT')) {
        if (!currentUser(req)) return json(res, 401, { error: 'Требуется вход' });

        const exists = !!readKey();
        if (req.method === 'POST' && exists) {
            return json(res, 409, { error: 'Ключ уже задан — используйте обновление' });
        }
        if (req.method === 'PUT' && !exists) {
            return json(res, 404, { error: 'Ключа ещё нет — сначала сохраните новый' });
        }

        let data;
        try {
            data = JSON.parse(await readBody(req) || '{}');
        } catch (e) {
            return json(res, 400, { error: 'Некорректный запрос' });
        }

        const problem = keyProblem(data.key);
        if (problem) return json(res, 400, { error: problem });

        const saved = writeKey(data.key);
        return json(res, req.method === 'POST' ? 201 : 200, {
            exists: true,
            key: saved.key,
            updated: saved.updated
        });
    }

    // Тексты предупреждений: читать может любой (их показывает страница проверки),
    // менять — только после входа.
    if (route === '/api/app-texts' && req.method === 'GET') {
        let texts;
        try {
            texts = readTexts();
        } catch (e) {
            console.error('Не удалось прочитать ' + TEXTS_FILE + ': ' + e.message);
            return json(res, 500, { error: 'Файл текстов повреждён или недоступен' });
        }
        return json(res, 200, { texts: texts });
    }

    if (route === '/api/app-texts' && req.method === 'PUT') {
        if (!currentUser(req)) {
            return json(res, 401, { error: 'Требуется вход' });
        }

        let data;
        try {
            data = JSON.parse(await readBody(req));
        } catch (e) {
            return json(res, 400, { error: 'Некорректный JSON' });
        }

        const rawTexts = data && data.texts;
        const problems = textProblems(rawTexts);
        if (problems.length) {
            return json(res, 400, { error: 'Тексты не сохранены', problems: problems });
        }

        const texts = rawTexts.map(function (text) { return text.trim(); });

        try {
            writeTexts(texts);
        } catch (e) {
            console.error('Не удалось записать ' + TEXTS_FILE + ': ' + e.message);
            return json(res, 500, { error: 'Не удалось сохранить тексты' });
        }

        return json(res, 200, { texts: texts });
    }

    // Счётчики дашборда. Посещение отмечает страница проверки, выполненную
    // браузерную проверку — она же после успешного расчёта правил.
    if (route === '/api/visits' && req.method === 'POST') {
        if (!recordEvent('visits')) return json(res, 500, { error: 'Не удалось сохранить статистику' });
        return json(res, 200, { ok: true });
    }

    if (route === '/api/checks' && req.method === 'POST') {
        if (!recordEvent('checks')) return json(res, 500, { error: 'Не удалось сохранить статистику' });
        return json(res, 200, { ok: true });
    }

    if (route === '/api/stats' && req.method === 'GET') {
        if (!currentUser(req)) return json(res, 401, { error: 'Требуется вход' });

        let stats;
        try {
            stats = STATS.snapshot(STATS_FILE, new Date(), STATS_TIMEZONE);
        } catch (e) {
            console.error('Не удалось прочитать ' + STATS_FILE + ': ' + e.message);
            return json(res, 500, { error: 'Файл статистики повреждён или недоступен' });
        }
        return json(res, 200, stats);
    }

    // Проверка книги по ключу: сюда ходит внешняя система, входа в админку не нужно.
    if (route === '/api/check' && req.method === 'POST') {
        const stored = readKey();
        if (!stored || !keyMatches(req.headers['x-api-key'], stored.key)) {
            return json(res, 401, { error: 'Неверный или отсутствующий X-API-Key' });
        }

        let body;
        try {
            body = await readBodyBuffer(req, MAX_CHECK_BODY);
        } catch (e) {
            if (e.tooLarge) {
                return json(res, 413, { error: 'Файл больше ' + Math.round(MAX_CHECK_BODY / 1024 / 1024) + ' МБ' });
            }
            return json(res, 400, { error: 'Не удалось прочитать запрос' });
        }

        const upload = extractUpload(req, body);
        if (!upload) {
            return json(res, 400, { error: 'В запросе нет файла: ожидается multipart/form-data с полем file' });
        }

        if (!looksLikeExcel(upload.body)) {
            return json(res, 415, { error: 'Файл не похож на Excel (.xlsx или .xls)' });
        }

        let rules;
        try {
            rules = readRules();
        } catch (e) {
            console.error('Не удалось прочитать ' + RULES_FILE + ': ' + e.message);
            return json(res, 500, { error: 'Файл правил повреждён или недоступен' });
        }

        const started = Date.now();
        let workbook;
        try {
            workbook = XLSX.read(upload.body, { type: 'buffer' });
        } catch (e) {
            return json(res, 422, { error: 'Не удалось прочитать файл: ' + e.message });
        }

        const errors = await PARSER.validateWorkbook(workbook, rules);
        const ms = Date.now() - started;

        // Проверка дошла до результата — учитываем её в дашборде.
        recordEvent('checks');

        return json(res, 200, {
            file: { name: upload.name, size: upload.body.length },
            rules: rules.length,
            errorsCount: errors.length,
            ms: ms,
            errors: errors.map(function (error) {
                return {
                    id: error.id === undefined ? null : error.id,
                    section: error.section,
                    cells: error.cellList,
                    description: error.description
                };
            })
        });
    }

    return json(res, 404, { error: 'Не найдено' });
}

const server = http.createServer(function (req, res) {
    handle(req, res).catch(function (e) {
        console.error(e);
        json(res, 500, { error: 'Внутренняя ошибка' });
    });
});

try {
    STATS.dayKey(new Date(), STATS_TIMEZONE);
} catch (e) {
    console.error('Неизвестный часовой пояс STAT_TIMEZONE: ' + STATS_TIMEZONE);
    process.exit(1);
}

try {
    ensureDataDir();
    const applied = runMigrations(DATA_DIR);
    if (applied.length) console.log('Применены миграции данных: ' + applied.join(', '));
} catch (e) {
    console.error('Не удалось подготовить каталог данных: ' + e.message);
    process.exit(1);
}

server.listen(PORT, function () {
    console.log('stat-api слушает порт ' + PORT + ', правила: ' + RULES_FILE);
});
