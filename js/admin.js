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

    // --- запуск -----------------------------------------------------------

    async function boot() {
        const user = await StatAuth.apiMe();
        if (!user) {
            window.location.replace('login.html');
            return;
        }

        try {
            const res = await fetch('/api/ruleset', { cache: 'no-store' });
            if (!res.ok) throw new Error('HTTP ' + res.status);
            rules = await res.json();
            render();
        } catch (e) {
            showAlert('danger', 'Не удалось загрузить правила: ' + e.message);
        }
    }

    rulesBody.addEventListener('click', function (event) {
        const button = event.target.closest('[data-action]');
        if (!button) return;

        const row = button.closest('tr');
        const index = Number(row.dataset.index);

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
        if (!dirty) return;
        event.preventDefault();
        event.returnValue = '';
    });

    boot();
})();
