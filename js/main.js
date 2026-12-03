// Main JavaScript file for statistics project

let loadedWorkbook = null;

document.addEventListener('DOMContentLoaded', function() {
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
            fileSize.textContent = formatSize(file.size);
            fileChip.classList.remove('d-none');
            dropZone.classList.add('d-none');
        };
        reader.readAsArrayBuffer(file);
    }

    function resetFile() {
        loadedWorkbook = null;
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
                const errors = await validateWorkbook(loadedWorkbook);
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
        // Есть ошибки - выводим список с тегами
        let errorsHtml = '<h6 class="text-danger fw-bold mb-3">Найдены ошибки:</h6>';
        errorsHtml += '<div class="error-list">';
        
        errors.forEach(error => {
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

        resultArea.innerHTML = errorsHtml;
    }
    
    resultArea.classList.remove('d-none');
}
