// Main JavaScript file for statistics project

let loadedWorkbook = null;
let loadedFileName = '';
let currentErrors = [];

// Тексты предупреждений приходят из настроек приложения. Значение ниже — запасной
// вариант на случай, если настройки не удалось загрузить (раньше оно было вшито в разметку).
const DEFAULT_WARNING_TEXT = 'Внимание! Все выявленные «Ошибки» подлежат обязательному исправлению. Если по контрольным вопросам данные заполнены верно, но требуют пояснений, зафиксируйте их в строке «Примечание». После проверки и внесения всех правок выгрузите файл с примечаниями и направьте вместе с корректной итоговой версией отчёта. Строка «Примечание» обязательна к заполнению: пока не заполнены все поля, файл не сформируется.';

let warningTexts = [DEFAULT_WARNING_TEXT];
let warningTextsReady = null;

async function loadWarningTexts() {
    try {
        const res = await fetch('/api/app-texts', { cache: 'no-store' });
        if (!res.ok) throw new Error('HTTP ' + res.status);
        const data = await res.json();
        if (Array.isArray(data.texts)) {
            warningTexts = data.texts.filter(function (text) { return typeof text === 'string'; });
        }
    } catch (e) {
        console.error('Не удалось загрузить тексты предупреждений, используется текст по умолчанию:', e);
    }
}

// Счётчики для дашборда админки: посещение страницы и выполненная проверка.
// Сбой отправки не должен мешать основной работе страницы.
function sendCounter(url) {
    try {
        const request = fetch(url, { method: 'POST', keepalive: true });
        if (request && typeof request.catch === 'function') request.catch(function () {});
    } catch (e) {
        // счётчик недоступен — проверка книги всё равно работает
    }
}

// Посещение считается один раз на вкладку браузера: обновление страницы его не удваивает.
function recordVisit() {
    try {
        if (sessionStorage.getItem('statVisitCounted')) return;
        sessionStorage.setItem('statVisitCounted', '1');
    } catch (e) {
        // без sessionStorage считаем каждое открытие
    }
    sendCounter('/api/visits');
}

function recordCompletedCheck() {
    sendCounter('/api/checks');
}

document.addEventListener('DOMContentLoaded', function() {
    recordVisit();

    const fileInput = document.getElementById('fileInput');
    const checkBtn = document.getElementById('checkBtn');
    const dropZone = document.getElementById('dropZone');
    const fileChip = document.getElementById('fileChip');
    const fileName = document.getElementById('fileName');
    const fileSize = document.getElementById('fileSize');
    const fileClear = document.getElementById('fileClear');
    const resultArea = document.getElementById('resultArea');
    const mainCard = document.getElementById('mainCard');

    let dragDepth = 0;

    warningTextsReady = loadWarningTexts();

    // Файл приходит либо из выбора, либо из перетаскивания — обрабатываем одинаково.
    function selectFile(file) {
        const fileExtension = file.name.split('.').pop().toLowerCase();

        // Проверка расширения файла
        if (fileExtension !== 'xlsx' && fileExtension !== 'xls') {
            alert('Пожалуйста, выберите файл Excel (.xlsx или .xls)');
            resetFile();
            return;
        }

        // Чтение файла с помощью SheetJS
        const reader = new FileReader();
        reader.onload = function(e) {
            const data = new Uint8Array(e.target.result);
            loadedWorkbook = XLSX.read(data, { type: 'array' });

            // Показываем кнопку "Проверить" после успешной загрузки
            checkBtn.classList.remove('d-none');

            // Скрываем результаты при новой загрузке
            resultArea.classList.add('d-none');
            mainCard.classList.remove('expanded');

            fileName.textContent = file.name;
            loadedFileName = file.name;
            fileSize.textContent = formatSize(file.size);
            fileChip.classList.remove('d-none');
            dropZone.classList.add('d-none');
        };
        reader.readAsArrayBuffer(file);
    }

    function resetFile() {
        loadedWorkbook = null;
        loadedFileName = '';
        currentErrors = [];
        dragDepth = 0;
        fileInput.value = '';

        checkBtn.classList.add('d-none');
        resultArea.classList.add('d-none');
        mainCard.classList.remove('expanded');

        fileChip.classList.add('d-none');
        dropZone.classList.remove('d-none', 'dragover');
    }

    function formatSize(bytes) {
        if (bytes < 1024) return bytes + ' Б';
        if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(0) + ' КБ';
        return (bytes / 1024 / 1024).toFixed(1) + ' МБ';
    }

    fileInput.addEventListener('change', function() {
        if (fileInput.files.length) selectFile(fileInput.files[0]);
    });

    fileClear.addEventListener('click', resetFile);

    // dragenter/dragleave приходят и от вложенных элементов, поэтому считаем глубину,
    // иначе подсветка мигает при движении курсора над иконкой и текстом.
    dropZone.addEventListener('dragenter', function(event) {
        event.preventDefault();
        dragDepth++;
        dropZone.classList.add('dragover');
    });

    dropZone.addEventListener('dragover', function(event) {
        event.preventDefault();
    });

    dropZone.addEventListener('dragleave', function(event) {
        event.preventDefault();
        dragDepth--;
        if (dragDepth <= 0) {
            dragDepth = 0;
            dropZone.classList.remove('dragover');
        }
    });

    dropZone.addEventListener('drop', function(event) {
        event.preventDefault();
        dragDepth = 0;
        dropZone.classList.remove('dragover');
        if (event.dataTransfer.files.length) selectFile(event.dataTransfer.files[0]);
    });

    // Файл, брошенный мимо зоны, не должен открываться браузером вместо страницы.
    ['dragover', 'drop'].forEach(function(type) {
        document.addEventListener(type, function(event) { event.preventDefault(); });
    });
    
    // Кнопка выгрузки появляется внутри результатов — ловим клик по контейнеру.
    resultArea.addEventListener('click', function (event) {
        if (event.target.closest('#exportNotesBtn')) exportNotes();
    });

    checkBtn.addEventListener('click', function() {
        if (!loadedWorkbook) {
            alert('Файл не загружен');
            return;
        }
        
        // Показываем оверлей и блокируем взаимодействие
        showLoadingOverlay();
        
        // Запускаем проверку через парсер
        setTimeout(async function() {
            try {
                if (warningTextsReady) await warningTextsReady;
                const errors = await validateWorkbook(loadedWorkbook);
                recordCompletedCheck();
                displayResults(errors);
            } catch (e) {
                displayFailure(e.message);
            } finally {
                hideLoadingOverlay();
            }
        }, 500);
    });
});

// Сообщение о том, что проверка не выполнена (например, недоступны правила).
function displayFailure(message) {
    const resultArea = document.getElementById('resultArea');

    resultArea.innerHTML = `
        <div class="result-failure">
            <i class="bi bi-exclamation-triangle"></i>
            <h5 class="mt-2">${escapeHtml(message)}</h5>
            <p class="mb-0">Проверка не выполнена. Попробуйте ещё раз или сообщите администратору.</p>
        </div>
    `;
    resultArea.classList.remove('d-none');
}

function escapeHtml(value) {
    return String(value)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

// Показать оверлей загрузки
function showLoadingOverlay() {
    document.getElementById('loadingOverlay').classList.remove('d-none');
    document.body.classList.add('loading');
}

// Скрыть оверлей загрузки
function hideLoadingOverlay() {
    document.getElementById('loadingOverlay').classList.add('d-none');
    document.body.classList.remove('loading');
}

// Отображение результатов
function displayResults(errors) {
    const resultArea = document.getElementById('resultArea');
    const mainCard = document.getElementById('mainCard');
    const uploadArea = document.getElementById('uploadArea');
    const checkBtn = document.getElementById('checkBtn');
    
    // Очищаем предыдущие результаты
    resultArea.innerHTML = '';
    
    // Скрываем элементы загрузки и кнопку
    uploadArea.classList.add('d-none');
    checkBtn.classList.add('d-none');
    
    // Увеличиваем карточку если есть ошибки
    if (errors.length > 0) {
        mainCard.classList.add('expanded');
    }
    
    if (errors.length === 0) {
        // Нет ошибок - показываем зеленую галочку
        resultArea.innerHTML = `
            <div class="result-success">
                <svg xmlns="http://www.w3.org/2000/svg" width="80" height="80" fill="currentColor" class="bi bi-check-circle" viewBox="0 0 16 16">
                    <path d="M8 15A7 7 0 1 1 8 1a7 7 0 0 1 0 14zm0 1A8 8 0 1 0 8 0a8 8 0 0 0 0 16z"/>
                    <path d="M10.97 4.97a.235.235 0 0 0-.02.022L7.477 9.417 5.384 7.323a.75.75 0 0 0-1.06 1.06L6.97 11.03a.75.75 0 0 0 1.079-.02l3.992-4.99a.75.75 0 0 0-1.071-1.05z"/>
                </svg>
                <h4 class="mt-3">Ошибок нет</h4>
            </div>
        `;
    } else {
        currentErrors = errors;

        // Есть ошибки - выводим список с тегами
        let errorsHtml = warningTexts.map(function (text) {
            return '<div class="result-warning">' + escapeHtml(text) + '</div>';
        }).join('');
        errorsHtml += '<h6 class="text-danger fw-bold mb-3 mt-4">Найдены ошибки:</h6>';
        errorsHtml += '<div class="error-list">';

        errors.forEach((error, index) => {
            // Каждая ячейка — отдельный тег, чтобы не сливались в одно пятно.
            const cellTags = error.cellList
                .map(cell => `<span class="error-tag tag-cell">${cell}</span>`)
                .join('');

            const idTag = error.id === undefined || error.id === null || error.id === ''
                ? ''
                : `<span class="error-id">id ошибки ${escapeHtml(error.id)}</span>`;

            errorsHtml += `
                <div class="error-item">
                    ${idTag}
                    <span class="error-tag tag-section">${error.section}</span>
                    ${cellTags}
                    <span class="error-description">${error.description}</span>
                    <label class="note-label" for="errorNote${index}">Примечание</label>
                    <textarea class="form-control error-note" id="errorNote${index}" rows="2"
                              placeholder="Пояснение по контрольному вопросу"></textarea>
                    <div class="invalid-feedback">Заполните пояснение — без него файл не сформируется</div>
                </div>
            `;
        });

        errorsHtml += '</div>';

        // Заметки оператора (видны только после входа) — внизу результата.
        const notes = [];
        errors.forEach(error => {
            const note = (error.note || '').replace(/^#/, '').trim();
            if (note && notes.indexOf(note) === -1) notes.push(note);
        });

        if (notes.length) {
            errorsHtml += '<div class="result-notes">' +
                notes.map(note => `<span class="note-tag">#${escapeHtml(note)}</span>`).join('') +
                '</div>';
        }

        errorsHtml += `
            <div class="export-block">
                <button class="btn btn-success btn-lg" type="button" id="exportNotesBtn">
                    <i class="bi bi-file-earmark-excel"></i> Выгрузить примечания
                </button>
            </div>
        `;

        resultArea.innerHTML = errorsHtml;
    }

    resultArea.classList.remove('d-none');
}

// Проверяет примечания и формирует файл с тем же названием, что и книга,
// плюс «-примечания» перед расширением.
function exportNotes() {
    const fields = currentErrors.map(function (error, index) {
        return document.getElementById('errorNote' + index);
    });

    let hasEmpty = false;

    fields.forEach(function (field) {
        if (!field) return;
        const empty = field.value.trim() === '';
        field.classList.toggle('is-invalid', empty);
        if (empty) hasEmpty = true;
    });

    if (hasEmpty) {
        // к началу результата: пустые поля будут встречаться при прокрутке вниз
        const resultArea = document.getElementById('resultArea');
        if (resultArea) resultArea.scrollIntoView({ behavior: 'smooth', block: 'start' });
        return;
    }

    const rows = [['id ошибки', 'Раздел', 'Ячейки', 'Ошибка', 'Примечание']];

    currentErrors.forEach(function (error, index) {
        rows.push([
            error.id === undefined || error.id === null ? '' : String(error.id),
            error.section,
            error.cellList.join(', '),
            error.description,
            fields[index].value.trim()
        ]);
    });

    const sheet = XLSX.utils.aoa_to_sheet(rows);
    sheet['!cols'] = [{ wch: 10 }, { wch: 18 }, { wch: 40 }, { wch: 60 }, { wch: 50 }];

    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, sheet, 'Примечания');

    const data = XLSX.write(book, { bookType: 'xlsx', type: 'array' });
    downloadFile(data, notesFileName());
}

function notesFileName() {
    const name = loadedFileName || 'отчёт';
    const dot = name.lastIndexOf('.');
    const base = dot > 0 ? name.slice(0, dot) : name;
    return base + '-примечания.xlsx';
}

function downloadFile(buffer, name) {
    const blob = new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const url = URL.createObjectURL(blob);

    const link = document.createElement('a');
    link.href = url;
    link.download = name;
    document.body.appendChild(link);
    link.click();
    link.remove();

    setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
}
