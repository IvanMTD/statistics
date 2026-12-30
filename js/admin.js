// Управление набором правил: список, добавление, правка, удаление, сохранение.
(function () {
    'use strict';

    const ENGINE = window.ExcelFormula;

    const rulesBody = document.getElementById('rulesBody');
    const rulesCount = document.getElementById('rulesCount');
    const dirtyMark = document.getElementById('dirtyMark');
    const alertBox = document.getElementById('alertBox');
    const editor = document.getElementById('editor');
    const editorTitle = document.getElementById('editorTitle');
    const ruleForm = document.getElementById('ruleForm');
    const saveBtn = document.getElementById('saveBtn');
    const pageTitle = document.getElementById('pageTitle');
    const rulesSubtitle = document.getElementById('rulesSubtitle');

    const fId = document.getElementById('fId');
    const fSection = document.getElementById('fSection');
    const fNote = document.getElementById('fNote');
    const fFormula = document.getElementById('fFormula');
    const fError = document.getElementById('fError');
    const fRows = document.getElementById('fRows');
    const fRanges = document.getElementById('fRanges');

    let rules = [];
    let editingIndex = -1;
    let dirty = false;

    // --- утилиты ----------------------------------------------------------

    function escapeHtml(value) {
        return String(value === undefined || value === null ? '' : value)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');
    }

    function listFromInput(input) {
        return input.value
            .split(',')
            .map(function (part) { return part.trim(); })
            .filter(function (part) { return part !== ''; });
    }

    function showAlert(kind, message, details) {
        alertBox.className = 'alert alert-' + kind;
        alertBox.innerHTML = escapeHtml(message) +
            (details && details.length
                ? '<ul class="mb-0 mt-2">' + details.map(function (line) {
                    return '<li>' + escapeHtml(line) + '</li>';
                }).join('') + '</ul>'
                : '');
        alertBox.classList.remove('d-none');
        window.scrollTo({ top: 0, behavior: 'smooth' });
    }

    function hideAlert() {
        alertBox.classList.add('d-none');
    }

    function markDirty(value) {
        dirty = value;
        saveBtn.disabled = !dirty;
        dirtyMark.classList.toggle('d-none', !dirty);
    }

    // --- отображение ------------------------------------------------------

    function scopeLabel(rule) {
        if (Array.isArray(rule.ranges) && rule.ranges.length) {
            return 'ячейки: ' + rule.ranges.join(', ');
        }
        if (Array.isArray(rule.rows) && rule.rows.length) {
            return 'строки: ' + rule.rows.join(', ');
        }
        return 'однократно';
    }

    function render() {
        rulesCount.textContent = rules.length;

        if (!rules.length) {
            rulesBody.innerHTML = '<tr><td colspan="7" class="text-center text-muted py-4">Правил нет</td></tr>';
            updateMaster();
            return;
        }

        rulesBody.innerHTML = rules.map(function (rule, index) {
            const note = typeof rule.note === 'string' && rule.note.trim()
                ? '<span class="note-tag">#' + escapeHtml(rule.note.trim().replace(/^#/, '')) + '</span>'
                : '<span class="text-muted">—</span>';

            const off = rule.disabled === true;

            return '<tr data-index="' + index + '"' + (off ? ' class="row-disabled"' : '') + '>' +
                '<td class="col-id">' + escapeHtml(rule.id === undefined ? '' : rule.id) + '</td>' +
                '<td class="cell-formula"><code>' + escapeHtml(rule.formula || '') + '</code></td>' +
                '<td class="cell-error">' + escapeHtml(rule.error || '') + '</td>' +
                '<td class="cell-scope">' + escapeHtml(scopeLabel(rule)) + '</td>' +
                '<td class="cell-note">' + note + '</td>' +
                '<td class="col-disabled">' +
                    '<input class="form-check-input rule-disabled" type="checkbox" data-index="' + index + '"' +
                        (off ? ' checked' : '') + ' aria-label="Отключить правило">' +
                '</td>' +
                '<td class="col-actions text-end">' +
                    '<button class="btn btn-sm btn-outline-primary" type="button" data-action="check" title="Проверить формулу">' +
                        '<i class="bi bi-clipboard-check"></i></button> ' +
                    '<button class="btn btn-sm btn-outline-secondary" type="button" data-action="edit" title="Изменить">' +
                        '<i class="bi bi-pencil"></i></button> ' +
                    '<button class="btn btn-sm btn-outline-danger" type="button" data-action="delete" title="Удалить">' +
                        '<i class="bi bi-trash"></i></button>' +
                '</td>' +
            '</tr>';
        }).join('');

        updateMaster();
    }

    // Общий чекбокс: стоит галочка — отключены все, без галочки — включены все.
    function updateMaster() {
        const master = document.getElementById('toggleAll');
        const total = rules.length;
        const off = rules.filter(function (rule) { return rule.disabled === true; }).length;

        master.disabled = total === 0;
        master.checked = total > 0 && off === total;
        master.indeterminate = off > 0 && off < total;
    }

    // --- форма ------------------------------------------------------------

    function openEditor(index) {
        editingIndex = index;
        hideAlert();

        if (index >= 0) {
            const rule = rules[index];
            editorTitle.textContent = 'Правило ' + (rule.id === undefined ? '№ ' + (index + 1) : 'id ' + rule.id);
            fId.value = rule.id === undefined ? '' : rule.id;
            fSection.value = rule.section || '';
            fNote.value = rule.note || '';
            fFormula.value = rule.formula || '';
            fError.value = rule.error || '';
            fRows.value = Array.isArray(rule.rows) ? rule.rows.join(', ') : '';
            fRanges.value = Array.isArray(rule.ranges) ? rule.ranges.join(', ') : '';
        } else {
            editorTitle.textContent = 'Новое правило';
            ruleForm.reset();
        }

        editor.classList.remove('d-none');
        editor.scrollIntoView({ behavior: 'smooth', block: 'start' });
        fFormula.focus();
    }

    function closeEditor() {
        editor.classList.add('d-none');
        editingIndex = -1;
        ruleForm.reset();
        hideAlert();
    }

    function collectRule() {
        const formula = fFormula.value.trim();
        if (!formula) throw new Error('Формула не заполнена');

        try {
            ENGINE.parseFormula(formula);
        } catch (e) {
            throw new Error('Формула не разбирается: ' + e.message);
        }

        const existing = editingIndex >= 0 ? rules[editingIndex] : {};
        const rule = Object.assign({}, existing);

        const idText = fId.value.trim();
        if (idText === '') delete rule.id;
        else rule.id = /^\d+$/.test(idText) ? Number(idText) : idText;

        rule.formula = formula;

        const error = fError.value.trim();
        if (error) rule.error = error; else delete rule.error;

        const section = fSection.value.trim();
        if (section) rule.section = section; else delete rule.section;

        const note = fNote.value.trim();
        if (note) rule.note = note; else delete rule.note;

        const rows = listFromInput(fRows);
        if (rows.length) rule.rows = rows; else delete rule.rows;

        const ranges = listFromInput(fRanges);
        if (ranges.length) rule.ranges = ranges; else delete rule.ranges;

        // rows и ranges взаимоисключающие: при ranges построчный обход игнорируется.
        if (rule.ranges) delete rule.rows;

        return rule;
    }

    // --- сохранение -------------------------------------------------------

    async function putRules() {
        const res = await fetch('/api/ruleset', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(rules)
        });

        if (res.status === 401) {
            window.location.replace('login.html');
            return null;
        }

        const data = await res.json().catch(function () { return {}; });

        if (!res.ok) {
            const error = new Error(data.error || 'HTTP ' + res.status);
            error.problems = data.problems || [];
            throw error;
        }

        return data;
    }

    async function save() {
        hideAlert();

        try {
            const data = await putRules();
            if (!data) return;
            markDirty(false);
            showAlert('success', 'Сохранено правил: ' + data.count);
        } catch (e) {
            showAlert('danger', e.message, e.problems);
        }
    }

    // --- автосохранение переключателей ------------------------------------

    let writeChain = Promise.resolve();

    // Клики по чекбоксам идут подряд, поэтому записи выстраиваем в очередь:
    // иначе два быстрых переключения могли бы прийти на сервер в обратном порядке.
    function queueWrite() {
        writeChain = writeChain.then(async function () {
            try {
                await putRules();
                markDirty(false);
            } catch (e) {
                showAlert('danger', 'Не удалось сохранить переключатель: ' + e.message);
                await reload();
            }
        });
        return writeChain;
    }

    async function reload() {
        try {
            const res = await fetch('/api/ruleset', { cache: 'no-store' });
            if (!res.ok) return;
            rules = await res.json();
            render();
        } catch (e) {
            // состояние на сервере неизвестно, сообщение об ошибке уже показано
        }
    }

    // --- API-ключ ---------------------------------------------------------

    const apiKeyInput = document.getElementById('apiKeyInput');
    const apiKeyStatus = document.getElementById('apiKeyStatus');
    const generateKeyBtn = document.getElementById('generateKeyBtn');
    const saveKeyBtn = document.getElementById('saveKeyBtn');
    const apiKeyExample = document.getElementById('apiKeyExample');
    const curlExample = document.getElementById('curlExample');
    const copyCurlBtn = document.getElementById('copyCurlBtn');

    let keyExists = false;
    let keyStored = '';

    function setKeyStatus(text, kind) {
        apiKeyStatus.textContent = text;
        apiKeyStatus.className = 'api-key-status' + (kind ? ' api-key-status-' + kind : '');
    }

    // Готовый пример запроса с действующим ключом и текущим адресом админки.
    function curlText(key) {
        return 'curl -X POST ' + location.origin + '/api/check \\\n' +
            '  -H "X-API-Key: ' + key + '" \\\n' +
            '  -F "file=@5ФК.xlsx"';
    }

    function showCurlExample(key) {
        if (!key) {
            apiKeyExample.classList.add('d-none');
            curlExample.textContent = '';
            return;
        }
        curlExample.textContent = curlText(key);
        apiKeyExample.classList.remove('d-none');
    }

    function updateKeyButton() {
        const value = apiKeyInput.value.trim();
        saveKeyBtn.disabled = value.length < 16 || value === keyStored;
        saveKeyBtn.textContent = keyExists ? 'Обновить' : 'Сохранить';
    }

    function applyKeyState(data) {
        keyExists = !!data.exists;
        keyStored = keyExists ? data.key : '';
        apiKeyInput.value = keyStored;

        if (keyExists) {
            const when = data.updated ? new Date(data.updated).toLocaleString('ru-RU') : '';
            setKeyStatus(when ? 'ключ задан, обновлён ' + when : 'ключ задан', 'ok');
        } else {
            setKeyStatus('ключа нет — сгенерируйте и сохраните', 'warning');
        }

        showCurlExample(keyStored);
        updateKeyButton();
    }

    async function copyCurl() {
        const text = curlExample.textContent;
        if (!text) return;

        try {
            await navigator.clipboard.writeText(text);
        } catch (e) {
            // без https буфер недоступен — хотя бы выделяем текст для Ctrl+C
            const range = document.createRange();
            range.selectNodeContents(curlExample);
            const selection = window.getSelection();
            selection.removeAllRanges();
            selection.addRange(range);
            return;
        }

        const label = copyCurlBtn.innerHTML;
        copyCurlBtn.innerHTML = '<i class="bi bi-check-lg"></i> Скопировано';
        setTimeout(function () { copyCurlBtn.innerHTML = label; }, 1500);
    }

    async function loadApiKey() {
        try {
            const res = await fetch('/api/api-key', { cache: 'no-store' });
            if (res.status === 401) {
                window.location.replace('login.html');
                return;
            }
            if (!res.ok) throw new Error('HTTP ' + res.status);
            applyKeyState(await res.json());
        } catch (e) {
            setKeyStatus('не удалось получить ключ: ' + e.message, 'error');
        }
    }

    function generateKey() {
        const bytes = new Uint8Array(32);
        crypto.getRandomValues(bytes);
        apiKeyInput.value = Array.from(bytes, function (b) {
            return b.toString(16).padStart(2, '0');
        }).join('');
        updateKeyButton();
    }

    async function saveKey() {
        const key = apiKeyInput.value.trim();
        if (key.length < 16) return;

        saveKeyBtn.disabled = true;

        try {
            const res = await fetch('/api/api-key', {
                method: keyExists ? 'PUT' : 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ key: key })
            });

            if (res.status === 401) {
                window.location.replace('login.html');
                return;
            }

            const data = await res.json().catch(function () { return {}; });

            if (!res.ok) {
                showAlert('danger', data.error || 'Не удалось сохранить ключ');
                // состояние на сервере могло измениться — перечитываем
                await loadApiKey();
                return;
            }

            const wasNew = !keyExists;
            applyKeyState(data);
            showAlert('success', wasNew ? 'API-ключ сохранён' : 'API-ключ обновлён');
        } catch (e) {
            showAlert('danger', 'Сервер недоступен: ' + e.message);
            updateKeyButton();
        }
    }

    generateKeyBtn.addEventListener('click', generateKey);
    saveKeyBtn.addEventListener('click', saveKey);
    apiKeyInput.addEventListener('input', updateKeyButton);
    copyCurlBtn.addEventListener('click', copyCurl);

    // --- тексты предупреждений -------------------------------------------

    const textsList = document.getElementById('textsList');
    const textsStatus = document.getElementById('textsStatus');
    const addTextBtn = document.getElementById('addTextBtn');
    const saveTextsBtn = document.getElementById('saveTextsBtn');

    const MAX_TEXTS = 50;
    const MAX_TEXT_LENGTH = 5000;

    let texts = [];
    let textsSaved = [];
    let textsDirty = false;

    function setTextsStatus(text, kind) {
        textsStatus.textContent = text;
        textsStatus.className = 'api-key-status' + (kind ? ' api-key-status-' + kind : '');
    }

    function textsEqual(a, b) {
        return a.length === b.length && a.every(function (value, index) {
            return value === b[index];
        });
    }

    // Сохранённые тексты с сервера сравниваем с текущими полями, чтобы понять,
    // есть ли несохранённые правки (в том числе после добавления или удаления поля).
    function updateTextsState() {
        textsDirty = !textsEqual(texts, textsSaved);
        saveTextsBtn.disabled = !textsDirty;
        addTextBtn.disabled = texts.length >= MAX_TEXTS;

        if (textsDirty) {
            setTextsStatus('есть несохранённые изменения', 'warning');
        } else {
            setTextsStatus(texts.length ? 'полей: ' + texts.length : 'полей нет');
        }
    }

    function renderTexts() {
        if (!texts.length) {
            textsList.innerHTML = '<p class="texts-empty">Полей нет — при найденных ошибках предупреждение показываться не будет.</p>';
            return;
        }

        textsList.innerHTML = texts.map(function (text, index) {
            return '<div class="text-field">' +
                '<div class="text-field-head">' +
                    '<label class="text-field-label" for="appText' + index + '">Поле ' + (index + 1) + '</label>' +
                    '<button class="btn btn-sm btn-outline-danger" type="button" data-action="remove-text" ' +
                            'data-index="' + index + '" title="Удалить поле" aria-label="Удалить поле ' + (index + 1) + '">' +
                        '<i class="bi bi-trash"></i>' +
                    '</button>' +
                '</div>' +
                '<textarea class="form-control app-text-input" id="appText' + index + '" data-index="' + index +
                        '" rows="4" maxlength="' + MAX_TEXT_LENGTH + '">' + escapeHtml(text) + '</textarea>' +
            '</div>';
        }).join('');
    }

    async function loadTexts() {
        try {
            const res = await fetch('/api/app-texts', { cache: 'no-store' });
            if (!res.ok) throw new Error('HTTP ' + res.status);
            const data = await res.json();
            texts = Array.isArray(data.texts) ? data.texts.slice() : [];
            textsSaved = texts.slice();
            renderTexts();
            updateTextsState();
        } catch (e) {
            textsList.innerHTML = '';
            setTextsStatus('не удалось загрузить тексты: ' + e.message, 'error');
            addTextBtn.disabled = true;
            saveTextsBtn.disabled = true;
        }
    }

    async function saveTexts() {
        const payload = texts.map(function (text) { return text.trim(); });
        const emptyIndex = payload.findIndex(function (text) { return !text; });

        if (emptyIndex !== -1) {
            setTextsStatus('поле № ' + (emptyIndex + 1) + ' не заполнено', 'error');
            const field = textsList.querySelector('.app-text-input[data-index="' + emptyIndex + '"]');
            if (field) {
                field.classList.add('is-invalid');
                field.focus();
            }
            return;
        }

        saveTextsBtn.disabled = true;

        try {
            const res = await fetch('/api/app-texts', {
                method: 'PUT',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ texts: payload })
            });

            if (res.status === 401) {
                window.location.replace('login.html');
                return;
            }

            const data = await res.json().catch(function () { return {}; });

            if (!res.ok) {
                const details = Array.isArray(data.problems) ? data.problems : [];
                showAlert('danger', data.error || 'Не удалось сохранить тексты', details);
                updateTextsState();
                return;
            }

            texts = Array.isArray(data.texts) ? data.texts.slice() : payload;
            textsSaved = texts.slice();
            renderTexts();
            updateTextsState();
            setTextsStatus('сохранено, полей: ' + texts.length, 'ok');
            showAlert('success', 'Тексты сохранены');
        } catch (e) {
            showAlert('danger', 'Сервер недоступен: ' + e.message);
            updateTextsState();
        }
    }

    addTextBtn.addEventListener('click', function () {
        if (texts.length >= MAX_TEXTS) return;

        texts.push('');
        renderTexts();
        updateTextsState();

        const fields = textsList.querySelectorAll('.app-text-input');
        const last = fields[fields.length - 1];
        if (last) {
            last.focus();
            last.scrollIntoView({ block: 'nearest' });
        }
    });

    textsList.addEventListener('input', function (event) {
        const field = event.target.closest('.app-text-input');
        if (!field) return;

        texts[Number(field.dataset.index)] = field.value;
        field.classList.remove('is-invalid');
        updateTextsState();
    });

    textsList.addEventListener('click', function (event) {
        const button = event.target.closest('[data-action="remove-text"]');
        if (!button) return;

        texts.splice(Number(button.dataset.index), 1);
        renderTexts();
        updateTextsState();
    });

    saveTextsBtn.addEventListener('click', saveTexts);

    // --- дашборд ----------------------------------------------------------

    const refreshStatsBtn = document.getElementById('refreshStatsBtn');
    const statsPeriod = document.getElementById('statsPeriod');
    const statsTimezone = document.getElementById('statsTimezone');
    const statsFields = {
        visitsPeriod: document.getElementById('statsVisitsPeriod'),
        visitsToday: document.getElementById('statsVisitsToday'),
        visitsTotal: document.getElementById('statsVisitsTotal'),
        checksPeriod: document.getElementById('statsChecksPeriod'),
        checksToday: document.getElementById('statsChecksToday'),
        checksTotal: document.getElementById('statsChecksTotal')
    };

    let visitsChart = null;
    let checksChart = null;
    let statsLoading = false;

    function plural(count, one, few, many) {
        const mod10 = count % 10;
        const mod100 = count % 100;
        if (mod10 === 1 && mod100 !== 11) return one;
        if (mod10 >= 2 && mod10 <= 4 && (mod100 < 12 || mod100 > 14)) return few;
        return many;
    }

    // «2026-12-30» -> «30.12»
    function shortDate(iso) {
        return iso.slice(8, 10) + '.' + iso.slice(5, 7);
    }

    // «2026-12-30» -> «30.12.2026»
    function fullDate(iso) {
        return iso.slice(8, 10) + '.' + iso.slice(5, 7) + '.' + iso.slice(0, 4);
    }

    function destroyCharts() {
        if (visitsChart) { visitsChart.destroy(); visitsChart = null; }
        if (checksChart) { checksChart.destroy(); checksChart = null; }
    }

    function axisOptions(days, width) {
        // Все 30 подписей сливаются в одну строку: на широком графике показываем
        // каждую пятую, на узком — каждую седьмую, плюс первую и последнюю.
        const step = width < 480 ? 7 : 5;
        const last = days.length - 1;

        return {
            categories: days.map(function (day, index) {
                const regular = index % step === 0 && last - index >= 4;
                const visible = index === 0 || index === last || regular;
                return visible ? shortDate(day.date) : '';
            }),
            axisBorder: { show: false },
            axisTicks: { show: false },
            labels: {
                rotate: 0,
                style: { colors: '#868e96', fontSize: '11px' }
            },
            tooltip: { enabled: false }
        };
    }

    function valueAxis(values) {
        const hasValues = values.some(function (value) { return value > 0; });
        return {
            min: 0,
            // Для пустого графика достаточно шкалы 0–1, иначе ApexCharts рисует запасную «2».
            max: hasValues ? undefined : 1,
            tickAmount: hasValues ? undefined : 1,
            forceNiceScale: hasValues,
            labels: {
                formatter: function (value) { return String(Math.round(value)); },
                style: { colors: '#868e96', fontSize: '11px' }
            }
        };
    }

    function tooltipOptions(days, one, few, many) {
        return {
            x: {
                formatter: function (value, options) {
                    const day = days[options.dataPointIndex];
                    return day ? fullDate(day.date) : value;
                }
            },
            y: {
                formatter: function (value) {
                    return value + ' ' + plural(value, one, few, many);
                }
            }
        };
    }

    function renderCharts(data) {
        if (typeof window.ApexCharts === 'undefined') {
            throw new Error('Не удалось загрузить библиотеку графиков');
        }

        destroyCharts();

        const days = data.days;
        const chartBase = {
            fontFamily: 'inherit',
            height: 300,
            width: '100%',
            toolbar: { show: false },
            zoom: { enabled: false },
            animations: { enabled: false },
            parentHeightOffset: 0
        };

        const visits = days.map(function (day) { return day.visits; });
        const checks = days.map(function (day) { return day.checks; });
        const visitsWidth = document.getElementById('visitsChart').clientWidth;
        const checksWidth = document.getElementById('checksChart').clientWidth;

        visitsChart = new window.ApexCharts(document.getElementById('visitsChart'), {
            chart: Object.assign({ type: 'area' }, chartBase),
            series: [{ name: 'Посещения', data: visits }],
            colors: ['#0d6efd'],
            dataLabels: { enabled: false },
            stroke: { curve: 'smooth', width: 2.5 },
            fill: {
                type: 'gradient',
                gradient: { shadeIntensity: 1, opacityFrom: 0.35, opacityTo: 0.04, stops: [0, 100] }
            },
            markers: { size: 0, hover: { size: 5 } },
            grid: { borderColor: '#e9ecef', strokeDashArray: 4 },
            xaxis: axisOptions(days, visitsWidth),
            yaxis: valueAxis(visits),
            tooltip: tooltipOptions(days, 'посещение', 'посещения', 'посещений')
        });

        checksChart = new window.ApexCharts(document.getElementById('checksChart'), {
            chart: Object.assign({ type: 'bar' }, chartBase),
            series: [{ name: 'Выполненные проверки', data: checks }],
            colors: ['#198754'],
            plotOptions: { bar: { columnWidth: '55%', borderRadius: 3, borderRadiusApplication: 'end' } },
            dataLabels: { enabled: false },
            grid: { borderColor: '#e9ecef', strokeDashArray: 4 },
            xaxis: axisOptions(days, checksWidth),
            yaxis: valueAxis(checks),
            tooltip: tooltipOptions(days, 'проверка', 'проверки', 'проверок')
        });

        visitsChart.render();
        checksChart.render();
    }

    function fillStats(data) {
        const period = data.period;
        const today = data.today;
        const totals = data.totals;

        statsFields.visitsPeriod.textContent = period.visits;
        statsFields.visitsToday.textContent = today.visits;
        statsFields.visitsTotal.textContent = totals.visits;
        statsFields.checksPeriod.textContent = period.checks;
        statsFields.checksToday.textContent = today.checks;
        statsFields.checksTotal.textContent = totals.checks;

        statsPeriod.textContent = 'Последние ' + period.days + ' дней';
        statsTimezone.textContent = data.timezone;
    }

    async function loadStats() {
        if (statsLoading) return;
        statsLoading = true;
        refreshStatsBtn.disabled = true;

        try {
            const res = await fetch('/api/stats', { cache: 'no-store' });
            if (res.status === 401) {
                window.location.replace('login.html');
                return;
            }
            if (!res.ok) {
                const data = await res.json().catch(function () { return {}; });
                throw new Error(data.error || 'HTTP ' + res.status);
            }

            const data = await res.json();
            // пока шёл запрос, администратор мог уйти с дашборда
            if (currentSection !== 'dashboard') return;

            fillStats(data);
            renderCharts(data);
            hideAlert();
        } catch (e) {
            if (currentSection === 'dashboard') {
                showAlert('danger', 'Не удалось загрузить дашборд: ' + e.message);
            }
        } finally {
            statsLoading = false;
            refreshStatsBtn.disabled = false;
        }
    }

    refreshStatsBtn.addEventListener('click', loadStats);

    // --- режимы правок ----------------------------------------------------

    const addRuleBtn = document.getElementById('addRuleBtn');
    const standardView = document.getElementById('standardView');
    const manualView = document.getElementById('manualView');
    const tabStandardBtn = document.getElementById('tabStandardBtn');
    const tabRawBtn = document.getElementById('tabRawBtn');
    const rulesView = document.getElementById('rulesView');
    const settingsView = document.getElementById('settingsView');
    const dashboardView = document.getElementById('dashboardView');

    let ruleView = 'standard';
    let currentSection = 'rules';
    let adminReady = false;

    const rawEditor = document.getElementById('rawRules');
    const rawCheckBtn = document.getElementById('rawCheckBtn');
    const rawSaveBtn = document.getElementById('rawSaveBtn');
    const rawResetBtn = document.getElementById('rawResetBtn');
    const rawStatus = document.getElementById('rawStatus');
    const rawProblems = document.getElementById('rawProblems');

    let rawParsed = null;   // разобранный и проверенный текст
    let rawClean = '';      // текст, совпадающий с текущим rules
    let rawProblemList = [];

    function rulesText() {
        return JSON.stringify(rules, null, 2) + '\n';
    }

    function setRawStatus(text, kind) {
        rawStatus.textContent = text;
        rawStatus.className = 'raw-status' + (kind ? ' raw-status-' + kind : '');
    }

    function clearRawCheck() {
        rawParsed = null;
        rawProblemList = [];
        rawSaveBtn.disabled = true;
        rawProblems.classList.add('d-none');
        rawProblems.innerHTML = '';
    }

    // Кнопки «Добавить правило» и «Сохранить» относятся только к правилам:
    // в ручном режиме и в настройках приложения они не нужны.
    function updateRuleActions() {
        const hide = currentSection !== 'rules' || ruleView === 'manual';
        addRuleBtn.classList.toggle('d-none', hide);
        saveBtn.classList.toggle('d-none', hide);
    }

    function showView(view) {
        const manual = view === 'manual';
        ruleView = view;

        standardView.classList.toggle('d-none', manual);
        manualView.classList.toggle('d-none', !manual);
        tabStandardBtn.classList.toggle('active', !manual);
        tabRawBtn.classList.toggle('active', manual);
        tabStandardBtn.setAttribute('aria-selected', String(!manual));
        tabRawBtn.setAttribute('aria-selected', String(manual));

        updateRuleActions();

        if (manual) syncRawFromRules();
    }

    // Разделы бокового меню: «Правила проверки», «Дашборд» и «Настройки приложения».
    const SECTION_TITLES = {
        rules: 'Правила проверки',
        dashboard: 'Дашборд',
        settings: 'Настройки приложения'
    };

    function sectionFromHash() {
        const section = window.location.hash.slice(1);
        return Object.prototype.hasOwnProperty.call(SECTION_TITLES, section) ? section : 'rules';
    }

    function showSection(section) {
        if (!Object.prototype.hasOwnProperty.call(SECTION_TITLES, section)) section = 'rules';
        currentSection = section;

        rulesView.classList.toggle('d-none', section !== 'rules');
        dashboardView.classList.toggle('d-none', section !== 'dashboard');
        settingsView.classList.toggle('d-none', section !== 'settings');
        pageTitle.textContent = SECTION_TITLES[section];
        document.title = pageTitle.textContent;
        rulesSubtitle.classList.toggle('d-none', section !== 'rules');

        document.querySelectorAll('.admin-nav-link').forEach(function (link) {
            const active = link.dataset.section === section;
            link.classList.toggle('active', active);
            if (active) link.setAttribute('aria-current', 'page');
            else link.removeAttribute('aria-current');
        });

        hideAlert();
        updateRuleActions();

        if (section === 'dashboard' && adminReady) loadStats();
    }

    // Текст в поле не затираем, если в нём есть правки: только предупреждаем,
    // когда таблица успела измениться.
    function syncRawFromRules() {
        const current = rulesText();

        if (rawEditor.value.trim() === '' || rawEditor.value === rawClean) {
            rawEditor.value = current;
            rawClean = current;
            clearRawCheck();
            setRawStatus('');
            return;
        }

        if (rawClean !== current) {
            setRawStatus('В тексте свои правки, таблица тоже менялась — сверьте вручную.', 'warning');
        }
    }

    // Позиция из текста ошибки JSON.parse: «... at position 1234 (line 5 column 3)».
    function jsonErrorOffset(error) {
        const match = /position (\d+)/.exec(String(error && error.message));
        return match ? Number(match[1]) : undefined;
    }

    function checkRawText() {
        let parsed;

        try {
            parsed = JSON.parse(rawEditor.value);
        } catch (e) {
            return { parsed: null, problems: [{ label: 'JSON', message: e.message, offset: jsonErrorOffset(e) }] };
        }

        if (!Array.isArray(parsed)) {
            return { parsed: null, problems: [{ label: 'Структура', message: 'Ожидался массив правил: [ { ... }, ... ]' }] };
        }

        const problems = [];

        parsed.forEach(function (rule, index) {
            const label = rule && rule.id !== undefined ? 'id ' + rule.id : '№ ' + (index + 1);
            const id = rule && rule.id !== undefined ? rule.id : undefined;

            function add(message) {
                problems.push({ index: index, id: id, label: label, message: message });
            }

            if (!rule || typeof rule !== 'object' || Array.isArray(rule)) {
                add('правило должно быть объектом');
                return;
            }
            if (rule.formula !== undefined && typeof rule.formula !== 'string') {
                add('formula должна быть строкой');
                return;
            }
            if (rule.note !== undefined && typeof rule.note !== 'string') {
                add('note должна быть строкой');
                return;
            }
            if (rule.disabled !== undefined && typeof rule.disabled !== 'boolean') {
                add('disabled должен быть true или false');
                return;
            }
            if (rule.rows !== undefined && !Array.isArray(rule.rows)) {
                add('rows должен быть массивом строк');
                return;
            }
            if (rule.ranges !== undefined && !Array.isArray(rule.ranges)) {
                add('ranges должен быть массивом строк');
                return;
            }
            if (!rule.formula) return; // шаблон без формулы проверять нечего

            try {
                ENGINE.parseFormula(rule.formula);
            } catch (e) {
                add('формула не разбирается — ' + e.message);
            }
        });

        return { parsed: parsed, problems: problems };
    }

    function renderRawProblems(problems) {
        rawProblemList = problems;

        if (!problems.length) {
            rawProblems.classList.add('d-none');
            rawProblems.innerHTML = '';
            return;
        }

        const shown = problems.slice(0, 50);

        rawProblems.innerHTML =
            '<div class="raw-problems-title">Проверка не пройдена: ' + problems.length + '</div>' +
            shown.map(function (problem, index) {
                return '<button type="button" class="raw-problem" data-problem="' + index + '">' +
                    '<span class="raw-problem-label">' + escapeHtml(problem.label) + '</span> ' +
                    escapeHtml(problem.message) + '</button>';
            }).join('') +
            (problems.length > shown.length
                ? '<div class="raw-problems-more">показаны первые ' + shown.length + '</div>'
                : '');

        rawProblems.classList.remove('d-none');
    }

    function scrollToOffset(textarea, offset) {
        const line = textarea.value.slice(0, offset).split('\n').length;
        const lineHeight = parseFloat(getComputedStyle(textarea).lineHeight) || 18;
        textarea.scrollTop = Math.max(0, (line - 3) * lineHeight);
    }

    function jumpToProblem(problem) {
        const text = rawEditor.value;

        if (problem.offset !== undefined) {
            // ошибка может стоять в самом конце текста — тогда выделяем последний символ
            const start = Math.min(Math.max(0, problem.offset), Math.max(0, text.length - 1));
            rawEditor.focus();
            rawEditor.setSelectionRange(start, Math.min(text.length, start + 1));
            scrollToOffset(rawEditor, start);
            return;
        }

        if (problem.id === undefined) return;

        const needle = '"id": ' + problem.id;
        const at = text.indexOf(needle);
        if (at < 0) return;

        rawEditor.focus();
        rawEditor.setSelectionRange(at, at + needle.length);
        scrollToOffset(rawEditor, at);
    }

    rawCheckBtn.addEventListener('click', function () {
        const result = checkRawText();

        clearRawCheck();
        renderRawProblems(result.problems);

        if (result.problems.length) {
            setRawStatus('Найдено проблем: ' + result.problems.length, 'error');
            return;
        }

        rawParsed = result.parsed;
        rawSaveBtn.disabled = false;
        setRawStatus('Проверка пройдена, правил: ' + result.parsed.length, 'ok');
    });

    rawSaveBtn.addEventListener('click', async function () {
        if (!rawParsed) return;

        const previous = rules;
        rules = rawParsed;

        try {
            const data = await putRules();
            if (!data) { rules = previous; return; }

            markDirty(false);
            render();
            rawClean = rulesText();
            rawEditor.value = rawClean;
            clearRawCheck();
            setRawStatus('Сохранено, правил: ' + data.count, 'ok');
            showAlert('success', 'Правила сохранены: ' + data.count);
        } catch (e) {
            // файл на сервере не изменился — возвращаем таблице прежнее состояние
            rules = previous;
            showAlert('danger', e.message, e.problems);

            if (e.problems && e.problems.length) {
                renderRawProblems(e.problems.map(function (text) {
                    return { label: 'сервер', message: text };
                }));
                setRawStatus('Сервер отклонил набор', 'error');
            } else {
                setRawStatus('Не удалось сохранить', 'error');
            }
        }
    });

    rawResetBtn.addEventListener('click', function () {
        if (!window.confirm('Заменить текст текущим набором из таблицы?')) return;

        rawEditor.value = rulesText();
        rawClean = rawEditor.value;
        clearRawCheck();
        setRawStatus('Текст восстановлен из таблицы');
    });

    rawProblems.addEventListener('click', function (event) {
        const button = event.target.closest('[data-problem]');
        if (!button) return;

        const problem = rawProblemList[Number(button.dataset.problem)];
        if (problem) jumpToProblem(problem);
    });

    tabStandardBtn.addEventListener('click', function () { showView('standard'); });
    tabRawBtn.addEventListener('click', function () { showView('manual'); });

    window.addEventListener('hashchange', function () {
        showSection(sectionFromHash());
    });
    showSection(sectionFromHash());

    // --- запуск -----------------------------------------------------------

    async function boot() {
        const user = await StatAuth.apiMe();
        if (!user) {
            window.location.replace('login.html');
            return;
        }

        adminReady = true;
        if (currentSection === 'dashboard') loadStats();

        loadApiKey();
        loadTexts();

        try {
            const res = await fetch('/api/ruleset', { cache: 'no-store' });
            if (!res.ok) throw new Error('HTTP ' + res.status);
            rules = await res.json();
            render();
        } catch (e) {
            showAlert('danger', 'Не удалось загрузить правила: ' + e.message);
        }
    }

    // --- проверка одного правила ------------------------------------------

    // Проверяем только читаемость формулы: сможет ли парсер её разобрать.
    function checkRule(index) {
        const rule = rules[index];
        const cell = rulesBody.querySelector('tr[data-index="' + index + '"] .cell-formula');
        if (!rule || !cell) return;

        let ok = false;
        let message = '';

        try {
            if (!rule.formula) throw new Error('в правиле нет формулы');
            ENGINE.parseFormula(rule.formula);
            ok = true;
            message = 'формула разбирается';
        } catch (e) {
            message = rule.formula ? 'формула не разбирается — ' + e.message : e.message;
        }

        const old = cell.querySelector('.rule-check');
        if (old) old.remove();

        const status = document.createElement('div');
        status.className = 'rule-check ' + (ok ? 'rule-check-ok' : 'rule-check-error');
        status.innerHTML = ok
            ? '<i class="bi bi-check-circle-fill"></i> ' + message
            : '<i class="bi bi-x-circle-fill"></i> ' + escapeHtml(message);

        cell.appendChild(status);
    }

    rulesBody.addEventListener('click', function (event) {
        const button = event.target.closest('[data-action]');
        if (!button) return;

        const row = button.closest('tr');
        const index = Number(row.dataset.index);

        if (button.dataset.action === 'check') {
            checkRule(index);
            return;
        }

        if (button.dataset.action === 'edit') {
            openEditor(index);
            return;
        }

        if (button.dataset.action === 'delete') {
            const rule = rules[index];
            const name = rule.id === undefined ? '№ ' + (index + 1) : 'id ' + rule.id;
            if (!window.confirm('Удалить правило ' + name + '?')) return;

            rules.splice(index, 1);
            markDirty(true);
            render();
        }
    });

    // Переключение одного правила сохраняется сразу, без кнопки.
    rulesBody.addEventListener('change', function (event) {
        const box = event.target.closest('.rule-disabled');
        if (!box) return;

        const index = Number(box.dataset.index);
        if (box.checked) rules[index].disabled = true;
        else delete rules[index].disabled;

        render();
        queueWrite();
    });

    // Общий переключатель колонки: ставит или снимает галочки у всех правил.
    document.getElementById('toggleAll').addEventListener('change', function () {
        const disableAll = this.checked;

        rules.forEach(function (rule) {
            if (disableAll) rule.disabled = true;
            else delete rule.disabled;
        });

        render();
        queueWrite();
    });

    ruleForm.addEventListener('submit', function (event) {
        event.preventDefault();

        let rule;
        try {
            rule = collectRule();
        } catch (e) {
            showAlert('warning', e.message);
            return;
        }

        if (editingIndex >= 0) rules[editingIndex] = rule;
        else rules.push(rule);

        markDirty(true);
        closeEditor();
        render();
        hideAlert();
    });

    document.getElementById('addRuleBtn').addEventListener('click', function () { openEditor(-1); });
    document.getElementById('editorCancel').addEventListener('click', closeEditor);
    document.getElementById('editorClose').addEventListener('click', closeEditor);
    saveBtn.addEventListener('click', save);

    document.getElementById('logoutBtn').addEventListener('click', async function () {
        await StatAuth.apiLogout();
        window.location.replace('index.html');
    });

    window.addEventListener('beforeunload', function (event) {
        if (!dirty && rawEditor.value === rawClean && !textsDirty) return;
        event.preventDefault();
        event.returnValue = '';
    });

    boot();
})();
