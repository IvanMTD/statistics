/*
 * Первая миграция настроек: тексты предупреждений на странице проверки.
 * Раньше текст был вшит в js/main.js — переносим его как значение по умолчанию.
 */
'use strict';

const fs = require('fs');
const path = require('path');

const DEFAULT_TEXT = 'Внимание! Все выявленные «Ошибки» подлежат обязательному исправлению. Если по контрольным вопросам данные заполнены верно, но требуют пояснений, зафиксируйте их в строке «Примечание». После проверки и внесения всех правок выгрузите файл с примечаниями и направьте вместе с корректной итоговой версией отчёта. Строка «Примечание» обязательна к заполнению: пока не заполнены все поля, файл не сформируется.';

module.exports = {
    id: '001-app-texts',
    DEFAULT_TEXT: DEFAULT_TEXT,
    up: function (dataDir) {
        const file = path.join(dataDir, 'app-texts.json');
        // Файл уже есть (повторный запуск или ручная подготовка) — не затираем данные.
        if (fs.existsSync(file)) return;

        const tmp = file + '.tmp';
        fs.writeFileSync(tmp, JSON.stringify({ texts: [DEFAULT_TEXT] }, null, 2) + '\n', 'utf8');
        fs.renameSync(tmp, file);
    }
};
