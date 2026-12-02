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

const PORT = Number(process.env.PORT || 3000);
const DATA_DIR = process.env.DATA_DIR || path.join(__dirname, '..', 'data');
const RULES_FILE = path.join(DATA_DIR, 'ruleset.json');
const SEED_FILE = process.env.SEED_FILE || path.join(__dirname, '..', 'ruleset.json');

const ADMIN_USER = process.env.STAT_ADMIN_USER || 'stat';
const ADMIN_PASSWORD = process.env.STAT_ADMIN_PASSWORD || '';
const ADMIN_PASSWORD_HASH = process.env.STAT_ADMIN_PASSWORD_HASH || '';

const SESSION_TTL = 8 * 60 * 60 * 1000;
const MAX_BODY = 2 * 1024 * 1024;
const LOGIN_WINDOW = 10 * 60 * 1000;
const LOGIN_LIMIT = 10;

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

    return json(res, 404, { error: 'Не найдено' });
}

const server = http.createServer(function (req, res) {
    handle(req, res).catch(function (e) {
        console.error(e);
        json(res, 500, { error: 'Внутренняя ошибка' });
    });
});

try {
    ensureDataDir();
} catch (e) {
    console.error('Не удалось подготовить каталог данных: ' + e.message);
    process.exit(1);
}

server.listen(PORT, function () {
    console.log('stat-api слушает порт ' + PORT + ', правила: ' + RULES_FILE);
});
