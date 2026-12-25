// ==UserScript==
// @name         Проверка формы + 1С + PDF
// @namespace    local.form.1c.checker
// @version      10.1
// @description  Проверяет форму сертификата, сверяет данные с 1С и проверяет названия PDF-документов
// @match        https://forms.example.invalid/*
// @grant        GM_xmlhttpRequest
// @grant        GM.xmlHttpRequest
// @connect      127.0.0.1
// ==/UserScript==

(function () {
    'use strict';

    const API_1C = 'http://127.0.0.1:8765';

    const RESCAN_DEBOUNCE = 350;      // мс тишины в DOM перед пересканом
    const IDLE_TICK = 3000;           // страховочный тик (фреймворк меняет value без событий)
    const CACHE_TTL = 5 * 60 * 1000;  // сколько держим ответ 1С
    const REQ_TIMEOUT = 20000;

    const REQUIRE_EXPORTED_KEY = true;
    const SHOW_FOUND_FIELDS = true;
    const BLOCK_SUBMIT_IF_ERRORS = false;
    const REQUIRE_FULL_FIO_IN_FILE = false;
    const FIO_STORAGE_KEY = 'form_checker_doc_fio';
    const COLLAPSE_KEY = 'form_checker_collapsed';

    const FIELD_SELECTOR = 'input:not([type="hidden"]), textarea, select, [role="combobox"], [contenteditable="true"]';
    const SKIP_TYPES = ['button', 'submit', 'reset', 'password', 'file', 'checkbox', 'radio'];

    const STYLE = `
        #data-checker-panel {
            position: fixed; right: 15px; bottom: 15px; width: 500px; max-height: 72vh;
            overflow: auto; background: #fff; color: #111; z-index: 999999; border-radius: 14px;
            box-shadow: 0 6px 24px rgba(0,0,0,.25); font-family: Arial, sans-serif; font-size: 13px;
            padding: 12px; border: 1px solid #ddd; line-height: 1.35;
        }
        #data-checker-panel.collapsed { max-height: none; width: 260px; overflow: hidden; }
        #data-checker-panel.collapsed .body { display: none; }
        #data-checker-panel .title {
            font-weight: bold; margin-bottom: 8px; font-size: 15px; cursor: pointer;
            display: flex; justify-content: space-between; gap: 8px; user-select: none;
        }
        #data-checker-panel .ok   { color: #2e7d32; font-weight: bold; margin-bottom: 5px; }
        #data-checker-panel .bad  { color: #c62828; margin-bottom: 5px; }
        #data-checker-panel .warn { color: #ef6c00; margin-bottom: 5px; }
        #data-checker-panel .info { color: #555; margin-bottom: 3px; font-size: 12px; }
        #data-checker-panel .stats {
            margin-top: 10px; padding-top: 8px; border-top: 1px solid #eee;
            color: #666; font-size: 11px;
        }
        #data-checker-panel .dot { font-size: 14px; line-height: 1; }
        #data-checker-panel .dot.up   { color: #2e7d32; }
        #data-checker-panel .dot.down { color: #c62828; }
        #data-checker-panel .dot.idle { color: #999; }
        .fc-ok       { border: 2px solid #43a047 !important; background: #f1fff3 !important; }
        .fc-checked  { border: 2px solid #1e88e5 !important; background: #f4f9ff !important; }
        .fc-error    { border: 2px solid #e53935 !important; background: #fff1f1 !important; }
        .fc-1c-error { border: 2px solid #d50000 !important; background: #fff0f0 !important; }
    `;

    const rules = [
        { key: 'surname', title: 'Фамилия', required: true, patterns: [/^фамилия$/i, /^фамилия\s/i], validate: validateRussianName },
        { key: 'name', title: 'Имя', required: true, patterns: [/^имя$/i, /^имя\s/i], validate: validateRussianName },
        { key: 'patronymic', title: 'Отчество', required: false, patterns: [/^отчество$/i, /^отчество\s/i], validate: validateRussianNameOptional },
        { key: 'passport_series', title: 'Серия паспорта', required: true, patterns: [/^серия$/i, /^серия\s/i, /серия паспорта/i], validate: validatePassportSeries },
        { key: 'passport_number', title: 'Номер паспорта', required: true, patterns: [/^номер$/i, /^номер\s/i, /номер паспорта/i], validate: validatePassportNumber },
        { key: 'passport_date', title: 'Когда выдан', required: true, patterns: [/когда выдан/i, /дата выдачи/i], validate: value => validateDate(value, 'past') },
        { key: 'department_code', title: 'Код подразделения', required: true, patterns: [/код подразделения/i], validate: validateDepartmentCode },
        { key: 'birth_place', title: 'Место рождения', required: true, patterns: [/место рождения/i], validate: validateBirthPlace },
        { key: 'birth_date', title: 'Дата рождения', required: true, patterns: [/дата рождения/i], validate: value => validateDate(value, 'birth') },
        { key: 'email', title: 'Email', required: true, patterns: [/^email$/i, /^e-mail$/i, /электронная почта/i, /емайл/i], validate: validateEmail },
        { key: 'inn', title: 'ИНН', required: true, patterns: [/^инн$/i, /^инн\s/i], validate: validateInn12 },
        { key: 'snils', title: 'СНИЛС', required: true, patterns: [/^снилс$/i, /^снилс\s/i], validate: validateSnils },
        { key: 'region', title: 'Регион организации', required: true, patterns: [/регион организации/i], validate: validateRussianText },
        { key: 'city', title: 'Город организации', required: true, patterns: [/город или населенный пункт организации/i, /город или населённый пункт организации/i], validate: validateCity },
        { key: 'position', title: 'Должность', required: true, patterns: [/ваша должность/i, /^должность$/i, /^должность\s/i], validate: validateRussianText },
        { key: 'division1', title: 'Подразделение 1-го уровня', required: true, patterns: [/подразделение 1-го уровня/i, /подразделение 1 уровня/i], validate: validateRussianText },
        { key: 'division2', title: 'Подразделение 2-го уровня', required: false, patterns: [/подразделение 2-го уровня/i, /подразделение 2 уровня/i], validate: validateRussianTextOptional },
        { key: 'identity_doc', title: 'Документ, удостоверяющий личность', required: true, patterns: [/документ удостоверяющий личность/i, /документ, удостоверяющий личность/i], validate: validateNotPlaceholder },
        { key: 'powers', title: 'Полномочия', required: true, patterns: [/выберите полномочия/i, /полномочия/i], validate: validateNotPlaceholder },
        { key: 'ep_class', title: 'Класс средств ЭП', required: true, patterns: [/класс средств эп/i], validate: validateNotPlaceholder },
        { key: 'crypto', title: 'Криптопровайдер', required: true, patterns: [/криптопровайдер/i, /csp/i], validate: validateNotPlaceholder }
    ];

    const pdfBlocks = [
        { label: 'Документ, подтверждающий полномочия', type: 'power' },
        { label: 'Заявление на сертификат', type: 'cert' }
    ];

    // Какие поля формы вообще есть в 1С. Остальные (регион, город, адрес,
    // класс ЭП, криптопровайдер, полномочия) сверять не с чем — их проверяем
    // только на формат и красим синим, а не зелёным.
    const ONEC_FIELDS = {
        surname:         { title: 'Фамилия', source: 'Фамилия', kind: 'text' },
        name:            { title: 'Имя', source: 'Имя', kind: 'text' },
        patronymic:      { title: 'Отчество', source: 'Отчество', kind: 'text' },
        inn:             { title: 'ИНН', source: 'ИНН', kind: 'digits' },
        snils:           { title: 'СНИЛС', source: 'СНИЛС', kind: 'digits' },
        passport_series: { title: 'Серия паспорта', source: 'ПаспортСерия', kind: 'digits' },
        passport_number: { title: 'Номер паспорта', source: 'ПаспортНомер', kind: 'digits' },
        passport_date:   { title: 'Когда выдан', source: 'ПаспортДата', kind: 'date' },
        department_code: { title: 'Код подразделения', source: 'ПаспортКод', kind: 'digits' },
        birth_date:      { title: 'Дата рождения', source: 'ДатаРождения', kind: 'date' },
        birth_place:     { title: 'Место рождения', source: 'МестоРождения', kind: 'text' },
        email:           { title: 'Email', source: 'Email', kind: 'text' },
        position:        { title: 'Должность', source: 'Должность', kind: 'text' },
        division1:       { title: 'Подразделение 1-го уровня', source: 'Подразделение', kind: 'text' }
    };

    const NORMALIZERS = {
        text: value => normalizeCompare(value),
        digits: value => onlyDigits(value),
        date: value => normalizeDateForCompare(value)
    };

    // =========================================================================
    // Состояние
    // =========================================================================

    let domGen = 0;              // растёт при структурных изменениях DOM
    let dirty = true;
    let rescanTimer = null;
    let isChecking = false;
    let latestHasErrors = false;
    let lastFingerprint = null;
    let ctx = null;              // кэш на один проход

    const labelCache = new WeakMap();
    const cache = new Map();     // url -> {at, data}
    const inflight = new Map();  // url -> Promise

    const oneCState = { searchKey: '', loading: false, response: null, error: null };

    const stats = {
        checks: 0, lastCheckMs: 0,
        requests: 0, cacheHits: 0, errors: 0,
        lastMs: 0, online: null, lastError: ''
    };

    const gmRequest =
        (typeof GM !== 'undefined' && GM && typeof GM.xmlHttpRequest === 'function') ? GM.xmlHttpRequest.bind(GM) :
        (typeof GM_xmlhttpRequest === 'function') ? GM_xmlhttpRequest : null;

    // =========================================================================
    // Планировщик: работаем от изменений, а не по таймеру
    // =========================================================================

    function markDirty(structural) {
        if (structural) domGen++;
        dirty = true;
        clearTimeout(rescanTimer);
        rescanTimer = setTimeout(tick, RESCAN_DEBOUNCE);
    }

    function tick() {
        if (!dirty) return;
        dirty = false;
        runCheck();
    }

    // Дешёвый отпечаток значений — ловим правки, сделанные фреймворком без событий.
    function fingerprint() {
        let s = '';
        for (const el of document.querySelectorAll('input, textarea, select')) s += el.value + '\u0001';
        return s;
    }

    function start() {
        addStyle(STYLE);

        new MutationObserver(mutations => {
            const panel = document.getElementById('data-checker-panel');

            for (const m of mutations) {
                if (panel && panel.contains(m.target)) continue;
                markDirty(true);
                return;
            }
        }).observe(document.body, { childList: true, subtree: true, characterData: true });

        ['input', 'change'].forEach(type => {
            document.addEventListener(type, event => {
                if (event.target && event.target.closest && event.target.closest('#data-checker-panel')) return;
                markDirty(false);
            }, true);
        });

        setInterval(() => {
            const fp = fingerprint();
            if (fp !== lastFingerprint) {
                lastFingerprint = fp;
                markDirty(false);
            }
        }, IDLE_TICK);

        document.addEventListener('submit', event => {
            if (BLOCK_SUBMIT_IF_ERRORS && latestHasErrors) {
                event.preventDefault();
                alert('Форма не отправлена. Исправь ошибки, которые показывает проверка.');
            }
        }, true);

        markDirty(true);
    }

    // =========================================================================
    // Главный проход
    // =========================================================================

    async function runCheck() {
        if (isChecking) return;

        isChecking = true;
        ctx = { index: null, pageText: null, vis: new Map() };

        const started = performance.now();

        try {
            const errors = [];
            const warnings = [];
            const okMessages = [];
            const info = [];
            const fields = {};

            clearMarks();

            checkVisibleFields(errors, info, fields);
            rememberFioFromFields(fields, info);
            checkGender(errors, info);
            checkExportedKey(errors, warnings, info);
            checkDocumentNameField(errors, okMessages, info);
            checkDocumentNumberField(errors, okMessages, info);
            checkPdfBlocks(errors, warnings, okMessages, info);

            const hadData = await check1C(fields, errors, warnings, okMessages, info);
            const unverified = collectUnverified(fields, hadData);

            latestHasErrors = errors.length > 0;
            stats.checks++;
            stats.lastCheckMs = Math.round(performance.now() - started);

            const relevant = Object.keys(fields).length > 0 || info.length > 0 || errors.length > 0 || warnings.length > 0;

            if (relevant) {
                renderPanel(errors, warnings, okMessages, info, unverified);
            } else {
                removePanel();
            }
        } catch (e) {
            renderPanel(['Ошибка работы скрипта: ' + String(e)], [], [], []);
        } finally {
            ctx = null;
            isChecking = false;
        }
    }

    function checkVisibleFields(errors, info, fields) {
        for (const el of document.querySelectorAll(FIELD_SELECTOR)) {
            if (el.closest('#data-checker-panel')) continue;
            if (SKIP_TYPES.includes(String(el.type || '').toLowerCase())) continue;
            if (!isVisible(el)) continue;

            const candidates = getLabelCandidates(el);

            if (isDocumentAttachmentField(candidates)) continue;

            const matched = findRuleByCandidates(candidates);

            if (!matched) continue;

            const rule = matched.rule;
            const value = getFieldValue(el);

            fields[rule.key] = { title: rule.title, value: value, el: el };

            if (!rule.required && isEmptyValue(value)) continue;

            const error = rule.validate(value);
            info.push(`${rule.title}: ${value || 'пусто'}`);

            if (error) {
                markElement(el, 'error');
                errors.push(`${rule.title}: ${error}. Значение: «${value || 'пусто'}»`);
            } else {
                // Синий, а не зелёный: формат в порядке, но с 1С ещё не сверяли.
                // Зелёным поле станет только после совпадения в compareWith.
                markElement(el, 'checked');
            }
        }
    }

    // =========================================================================
    // Сверка с 1С
    // =========================================================================

    async function check1C(fields, errors, warnings, okMessages, info) {
        const innField = fields.inn;
        const surnameField = fields.surname;
        const nameField = fields.name;
        const patronymicField = fields.patronymic;

        let url = '';
        let searchKey = '';

        if (innField && onlyDigits(innField.value).length === 12) {
            const inn = onlyDigits(innField.value);
            url = `${API_1C}/find-employee?inn=${encodeURIComponent(inn)}`;
            searchKey = `inn:${inn}`;
        } else if (surnameField && nameField && surnameField.value && nameField.value) {
            const surname = surnameField.value.trim();
            const name = nameField.value.trim();
            const patronymic = patronymicField ? patronymicField.value.trim() : '';

            url =
                `${API_1C}/find-employee?surname=${encodeURIComponent(surname)}` +
                `&name=${encodeURIComponent(name)}` +
                `&patronymic=${encodeURIComponent(patronymic)}`;

            searchKey = `fio:${surname}|${name}|${patronymic}`;
        } else {
            warnings.push('1С: для сверки нужно заполнить ИНН или ФИО.');
            return;
        }

        if (oneCState.searchKey !== searchKey) {
            oneCState.searchKey = searchKey;
            oneCState.loading = true;
            oneCState.response = null;
            oneCState.error = null;

            apiGet(url).then(
                data => { oneCState.response = data; },
                error => { oneCState.error = String(error); }
            ).then(() => {
                oneCState.loading = false;
                markDirty(false);   // ответ пришёл — перерисовать панель
            });
        }

        if (oneCState.loading) {
            warnings.push('1С: идёт проверка данных...');
            return;
        }

        if (oneCState.error) {
            warnings.push('1С: не удалось получить данные. Проверь, что сервер запущен. Ошибка: ' + oneCState.error);
            return;
        }

        const response = oneCState.response;

        if (!response) {
            warnings.push('1С: нет ответа от сервера.');
            return;
        }

        if (!response.ok) {
            errors.push('1С: ошибка ответа сервера — ' + (response.error || 'неизвестная ошибка'));
            return;
        }

        if (!response.found) {
            errors.push('1С: сотрудник не найден. Проверь ФИО или ИНН.' + (response.message ? ` (${response.message})` : ''));
            return;
        }

        const data = response.data || {};

        info.push(`1С: найдено в ${response.source || '1С'}`);

        for (const key of Object.keys(ONEC_FIELDS)) {
            const field = fields[key];

            if (!field) continue;

            const entry = ONEC_FIELDS[key];
            const expected = data[entry.source];

            if (!expected) {
                field.oneC = 'empty';
                continue;
            }

            compareWith(NORMALIZERS[entry.kind], entry.title, field, expected, errors, okMessages);
        }

        if (String(data['Уволен']).toLowerCase() === 'true') {
            warnings.push('1С: сотрудник помечен как уволенный.');
        }

        if (data['ФИО']) info.push(`1С ФИО: ${data['ФИО']}`);
        if (data['ИНН'] && !fields.inn) info.push(`1С ИНН: ${data['ИНН']}`);
        if (data['СНИЛС'] && !fields.snils) info.push(`1С СНИЛС: ${data['СНИЛС']}`);
        if (data['Должность'] && !fields.position) info.push(`1С должность: ${data['Должность']}`);
        if (data['Подразделение'] && !fields.division1) info.push(`1С подразделение: ${data['Подразделение']}`);

        return true;   // данные из 1С получены, сверка состоялась
    }

    function apiGet(url) {
        const cached = cache.get(url);

        if (cached && Date.now() - cached.at < CACHE_TTL) {
            stats.cacheHits++;
            return Promise.resolve(cached.data);
        }

        if (inflight.has(url)) return inflight.get(url);

        const started = performance.now();

        const promise = httpGet(url).then(
            data => {
                stats.requests++;
                stats.lastMs = Math.round(performance.now() - started);
                stats.online = true;
                stats.lastError = '';
                cache.set(url, { at: Date.now(), data });
                inflight.delete(url);
                return data;
            },
            error => {
                stats.requests++;
                stats.errors++;
                stats.lastMs = Math.round(performance.now() - started);
                stats.online = false;
                stats.lastError = String(error);
                inflight.delete(url);
                throw error;
            }
        );

        inflight.set(url, promise);
        return promise;
    }

    // GM первым: он умеет и cross-origin, и http-запрос со https-страницы.
    function httpGet(url) {
        if (gmRequest) return gmGet(url).catch(gmError => fetchGet(url).catch(() => { throw gmError; }));
        return fetchGet(url);
    }

    function gmGet(url) {
        return new Promise((resolve, reject) => {
            gmRequest({
                method: 'GET',
                url: url,
                timeout: REQ_TIMEOUT,
                headers: { 'Accept': 'application/json' },
                onload: response => {
                    if (response.status < 200 || response.status >= 300) {
                        reject('HTTP ' + response.status);
                        return;
                    }

                    try {
                        resolve(JSON.parse(response.responseText));
                    } catch (e) {
                        reject('сервер вернул не JSON');
                    }
                },
                onerror: () => reject('нет связи с сервером ' + API_1C),
                ontimeout: () => reject('таймаут запроса к серверу')
            });
        });
    }

    function fetchGet(url) {
        return fetch(url, { method: 'GET', cache: 'no-store', headers: { 'Accept': 'application/json' } })
            .then(response => {
                if (!response.ok) throw new Error('HTTP ' + response.status);
                return response.json();
            });
    }

    function compareWith(normalizer, title, field, expected, errors, okMessages) {
        if (!field || !expected) return;

        const current = normalizer(field.value);
        const need = normalizer(expected);

        if (!current || !need) {
            field.oneC = 'empty';
            return;
        }

        if (current !== need) {
            field.oneC = 'mismatch';
            markElement(field.el, '1c-error');
            errors.push(`${title}: не совпадает с 1С. В форме: «${field.value}», в 1С: «${expected}».`);
        } else {
            field.oneC = 'ok';
            markElement(field.el, 'ok');   // зелёный только здесь — после реальной сверки
            okMessages.push(`${title}: совпадает с 1С`);
        }
    }

    // Что из найденного на странице сверить с 1С не получилось и почему.
    function collectUnverified(fields, hadData) {
        const result = [];

        for (const key of Object.keys(fields)) {
            const field = fields[key];

            if (field.oneC === 'ok' || field.oneC === 'mismatch') continue;

            if (!ONEC_FIELDS[key]) {
                result.push(`${field.title} — в 1С не хранится, проверен только формат`);
                continue;
            }

            if (hadData) {
                result.push(`${field.title} — в 1С это поле пустое, сверить не с чем`);
            }
        }

        return result;
    }

    // =========================================================================
    // Обход текста страницы: один TreeWalker на проход вместо клонов body
    // =========================================================================

    function textIndex() {
        if (ctx.index) return ctx.index;

        const panel = document.getElementById('data-checker-panel');
        const index = [];
        const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT, null);

        for (let node; (node = walker.nextNode());) {
            const raw = node.nodeValue;

            if (!raw || !raw.trim()) continue;

            const parent = node.parentElement;

            if (!parent) continue;

            const tag = parent.tagName;

            if (tag === 'SCRIPT' || tag === 'STYLE' || tag === 'NOSCRIPT' || tag === 'TITLE') continue;
            if (panel && panel.contains(parent)) continue;
            if (!isVisible(parent)) continue;

            index.push([cleanLabel(raw), parent]);
        }

        ctx.index = index;
        return index;
    }

    function getPageText() {
        if (ctx.pageText === null) ctx.pageText = textIndex().map(pair => pair[0]).join('\n');
        return ctx.pageText;
    }

    function elementsWithText(needle) {
        const low = needle.toLowerCase();
        return textIndex().filter(pair => pair[0].toLowerCase().includes(low)).map(pair => pair[1]);
    }

    function elementsWithExactText(text) {
        return textIndex().filter(pair => pair[0] === text).map(pair => pair[1]);
    }

    // =========================================================================
    // Поля и подписи
    // =========================================================================

    function getFieldValue(el) {
        const tag = el.tagName.toLowerCase();

        if (tag === 'select') {
            const option = el.options[el.selectedIndex];
            return option ? option.textContent.trim() : '';
        }

        if (el.getAttribute('role') === 'combobox' || el.isContentEditable) {
            return cleanLabel(el.textContent || '');
        }

        return String(el.value || '').trim();
    }

    function getLabelCandidates(input) {
        const hit = labelCache.get(input);

        if (hit && hit.gen === domGen) return hit.list;

        const list = computeLabelCandidates(input);

        labelCache.set(input, { gen: domGen, list });
        return list;
    }

    function computeLabelCandidates(input) {
        const direct = [];

        if (input.id) {
            const label = document.querySelector(`label[for="${escapeCss(input.id)}"]`);
            if (label && isVisible(label)) direct.push(cleanLabel(label.textContent || ''));
        }

        const labelledBy = input.getAttribute('aria-labelledby');

        if (labelledBy) {
            for (const id of labelledBy.split(/\s+/)) {
                const el = document.getElementById(id);
                if (el) direct.push(cleanLabel(el.textContent || ''));
            }
        }

        ['aria-label', 'placeholder'].forEach(attr => {
            const value = input.getAttribute(attr);
            if (value) direct.push(cleanLabel(value));
        });

        const parentLabel = input.closest('label');
        if (parentLabel && isVisible(parentLabel)) direct.push(cleanLabel(parentLabel.textContent || ''));

        // name и id идут последними: они часто безликие вроде "field_12".
        const attributes = ['name', 'id'].map(attr => cleanLabel(input.getAttribute(attr) || ''));

        return unique([...direct, ...nearestLabelTexts(input), ...attributes])
            .filter(Boolean)
            .filter(text => text.length <= 180);
    }

    // Подпись ищем от поля наружу и останавливаемся на первом уровне, где что-то нашлось.
    // Иначе с верхних уровней прилетают подписи СОСЕДНИХ полей: у «Адреса» так подхватывался
    // «Город организации», адрес проходил проверку города и зеленел.
    function nearestLabelTexts(input) {
        let current = input;

        for (let level = 0; level < 6 && current && current.parentElement; level++) {
            const parent = current.parentElement;
            const found = [];

            const own = cleanLabel(getOwnText(parent));
            if (own && own.length <= 140) found.push(own);

            let prev = current.previousElementSibling;

            for (let i = 0; i < 4 && prev; i++) {
                pushLabelText(found, prev, input);
                prev = prev.previousElementSibling;
            }

            const inside = parent.querySelectorAll('label, span, div, p');

            if (inside.length <= 200) {
                const nearby = [];

                for (const el of inside) {
                    if (!(el.compareDocumentPosition(input) & Node.DOCUMENT_POSITION_FOLLOWING)) continue;
                    pushLabelText(nearby, el, input);
                }

                found.push(...nearby.reverse());   // ближайшая к полю подпись — первая
            }

            if (found.length > 0) return found;

            current = parent;
        }

        return [];
    }

    function pushLabelText(target, el, input) {
        if (el.contains(input)) return;
        if (hasFormControl(el)) return;   // это блок другого поля, а не наша подпись
        if (!isVisible(el)) return;

        const text = cleanLabel(el.textContent || '');

        if (text && text.length <= 140) target.push(text);
    }

    function hasFormControl(el) {
        return Boolean(el.querySelector && el.querySelector(FIELD_SELECTOR));
    }

    function findRuleByCandidates(candidates) {
        for (const candidate of candidates) {
            const normalized = normalize(candidate);

            for (const rule of rules) {
                if (rule.patterns.some(pattern => pattern.test(normalized))) return { rule, label: candidate };
            }
        }

        return null;
    }

    function findFieldByLabel(labelRegex) {
        for (const field of document.querySelectorAll(FIELD_SELECTOR)) {
            if (field.closest('#data-checker-panel')) continue;
            if (!isVisible(field)) continue;

            if (getLabelCandidates(field).some(text => labelRegex.test(text))) return field;
        }

        return null;
    }

    function isDocumentAttachmentField(candidates) {
        const label = normalizeDocumentText(candidates.join(' '));
        return label.includes('название документа') || label.includes('номер документа');
    }

    // =========================================================================
    // Пол и экспортируемый ключ
    // =========================================================================

    function checkGender(errors, info) {
        const text = getPageText();

        if (!/пол\*/i.test(text) && !/\bпол\b/i.test(text)) return;

        const male = findButtonLikeByText('Мужской');
        const female = findButtonLikeByText('Женский');

        if (!male && !female) return;

        const selected = [male, female].filter(Boolean).find(isSelectedOption);

        if (!selected) {
            errors.push('Пол: не выбран. Нужно выбрать «Мужской» или «Женский».');
            return;
        }

        info.push(`Пол: ${cleanLabel(selected.textContent || '')}`);
    }

    function findButtonLikeByText(text) {
        for (const el of elementsWithExactText(text)) {
            let node = el;

            // Поднимаемся к внешней обёртке с тем же текстом — это и есть кнопка.
            while (node.parentElement && cleanLabel(node.parentElement.textContent || '') === text) {
                node = node.parentElement;
            }

            return node;
        }

        return null;
    }

    function checkExportedKey(errors, warnings, info) {
        if (!getPageText().toLowerCase().includes('экспортируемый закрытый ключ')) return;

        const status = detectExportedKeyStatus();

        if (status === null) {
            warnings.push('Экспортируемый закрытый ключ: не удалось определить, включён переключатель или нет.');
            return;
        }

        info.push(`Экспортируемый закрытый ключ: ${status ? 'включён' : 'выключен'}`);

        if (REQUIRE_EXPORTED_KEY && !status) {
            errors.push('Экспортируемый закрытый ключ: переключатель выключен. Нужно включить.');
        }
    }

    function detectExportedKeyStatus() {
        for (const label of elementsWithText('экспортируемый закрытый ключ')) {
            let current = label;

            for (let i = 0; i < 8 && current; i++) {
                const status = findSwitchStatusInside(current);
                if (status !== null) return status;
                current = current.parentElement;
            }
        }

        for (const control of document.querySelectorAll('input[type="checkbox"], [role="switch"]')) {
            if (!isVisible(control)) continue;
            if (getNearbyText(control).toLowerCase().includes('экспортируемый закрытый ключ')) return isSwitchOn(control);
        }

        return null;
    }

    function findSwitchStatusInside(container) {
        const controls = container.querySelectorAll('input[type="checkbox"], [role="switch"], button, div, span');
        const limit = Math.min(controls.length, 80);

        for (let i = 0; i < limit; i++) {
            if (!isVisible(controls[i])) continue;

            const status = isSwitchOn(controls[i]);
            if (status !== null) return status;
        }

        return null;
    }

    function isSwitchOn(el) {
        if (!el) return null;

        if (el.tagName === 'INPUT' && String(el.type).toLowerCase() === 'checkbox') return Boolean(el.checked);

        const ariaChecked = el.getAttribute('aria-checked');

        if (ariaChecked === 'true') return true;
        if (ariaChecked === 'false') return false;

        const className = String(el.className || '').toLowerCase();

        if (className.includes('checked') || className.includes('active') || className.includes('on') || className.includes('enabled')) {
            return true;
        }

        const rect = el.getBoundingClientRect();

        if (rect.width >= 25 && rect.width <= 100 && rect.height >= 12 && rect.height <= 50) {
            const style = window.getComputedStyle(el);

            if (looksBlue(style.backgroundColor) || looksBlue(style.borderColor)) return true;
            if (looksGray(style.backgroundColor) || looksGray(style.borderColor)) return false;
        }

        return null;
    }

    function isSelectedOption(el) {
        if (!el) return false;

        if (
            el.getAttribute('aria-pressed') === 'true' ||
            el.getAttribute('aria-selected') === 'true' ||
            el.getAttribute('aria-checked') === 'true'
        ) {
            return true;
        }

        const input = el.querySelector('input[type="radio"], input[type="checkbox"]');

        if (input && input.checked) return true;

        const className = String(el.className || '').toLowerCase();

        if (className.includes('active') || className.includes('selected') || className.includes('checked')) return true;

        const style = window.getComputedStyle(el);

        return looksBlue(style.color) || looksBlue(style.borderColor) || looksBlue(style.backgroundColor);
    }

    // =========================================================================
    // Название и номер документа
    // =========================================================================

    function checkDocumentNameField(errors, okMessages, info) {
        const field = findFieldByLabel(/название документа/i);

        if (!field) return;

        const value = getFieldValue(field);
        const normalized = normalizeDocumentText(value);
        const context = normalizeDocumentText(getNearestDialogText(field)) || normalizeDocumentText(getPageText());

        info.push(`Название документа: ${value || 'пусто'}`);

        if (!value) {
            markElement(field, 'error');
            errors.push('Название документа: поле не заполнено.');
            return;
        }

        const valueLooksLikePower = normalized.includes('выпис') || normalized.includes('приказ');
        const valueLooksLikeStatement =
            normalized.includes('заявление') || normalized.includes('сертификат') || normalized.includes('сертефикат');

        const contextIsPowerDocument =
            context.includes('полномочия') ||
            context.includes('документ дающий полномочия') ||
            context.includes('подтверждающий полномочия') ||
            context.includes('получать сертификат');

        const contextIsCertificateStatement = context.includes('заявление на сертификат');
        const isCertificateStatement = contextIsCertificateStatement || (!contextIsPowerDocument && valueLooksLikeStatement);
        const isPowerDocument = contextIsPowerDocument || (!contextIsCertificateStatement && valueLooksLikePower);

        if (isCertificateStatement) {
            if (normalized.includes('сертефикат')) {
                markElement(field, 'error');
                errors.push('Название документа: ошибка «сертефикат». Нужно: «сертификат».');
                return;
            }

            if (normalized !== 'заявление на сертификат') {
                markElement(field, 'error');
                errors.push(`Название документа: должно быть строго «Заявление на сертификат», сейчас: «${value}».`);
                return;
            }

            markElement(field, 'ok');
            okMessages.push('Название документа: «Заявление на сертификат» написано правильно.');
            return;
        }

        if (isPowerDocument) {
            if (detectPowerTitleMistake(normalized)) {
                markElement(field, 'error');
                errors.push(`Название документа: ошибка «${value}». Нужно строго: «Выписка из приказа».`);
                return;
            }

            if (normalized !== 'выписка из приказа') {
                markElement(field, 'error');
                errors.push(`Название документа: должно быть строго «Выписка из приказа», сейчас: «${value}».`);
                return;
            }

            markElement(field, 'ok');
            okMessages.push('Название документа: «Выписка из приказа» написано правильно.');
            return;
        }

        if (detectPowerTitleMistake(normalized)) {
            markElement(field, 'error');
            errors.push(`Название документа: возможно ошибка. Правильно: «Выписка из приказа». Сейчас: «${value}».`);
            return;
        }

        markElement(field, 'ok');
    }

    function checkDocumentNumberField(errors, okMessages, info) {
        const field = findFieldByLabel(/номер документа/i);

        if (!field) return;

        const value = getFieldValue(field);

        info.push(`Номер документа: ${value || 'пусто'}`);

        if (!value) {
            markElement(field, 'error');
            errors.push('Номер документа: поле не заполнено.');
            return;
        }

        markElement(field, 'ok');
        okMessages.push('Номер документа заполнен.');
    }

    function getNearestDialogText(el) {
        let current = el;

        for (let i = 0; i < 10 && current; i++) {
            const text = cleanLabel(current.textContent || '');
            const normalized = normalizeDocumentText(text);

            if (
                normalized.includes('прикрепите документ') ||
                normalized.includes('название документа') ||
                normalized.includes('заявление на сертификат') ||
                normalized.includes('полномочия')
            ) {
                return text;
            }

            current = current.parentElement;
        }

        return '';
    }

    // =========================================================================
    // PDF
    // =========================================================================

    function checkPdfBlocks(errors, warnings, okMessages, info) {
        const pageText = getPageText().toLowerCase();
        const checkedFiles = new Set();
        const fio = getSavedFio();

        for (const block of pdfBlocks) {
            if (!pageText.includes(block.label.toLowerCase())) continue;

            const fileName = findPdfNameNearText(block.label);

            if (!fileName) {
                warnings.push(`В блоке «${block.label}» не найдено название PDF-файла.`);
                continue;
            }

            const normalized = normalizeDocumentText(fileName);

            info.push(`${block.label}: ${fileName}`);
            checkedFiles.add(normalized);

            if (block.type === 'power') {
                checkPowerPdfName(fileName, fio, errors, warnings, okMessages);
            } else if (!isPowerPdfName(normalized) || isStatementPdfName(normalized)) {
                checkStatementPdfName(fileName, fio, errors, warnings, okMessages);
            }
        }

        for (const fileName of extractPdfNamesFromPage()) {
            const normalized = normalizeDocumentText(fileName);

            if (checkedFiles.has(normalized)) continue;

            if (isPowerPdfName(normalized)) {
                info.push(`PDF полномочий: ${fileName}`);
                checkedFiles.add(normalized);
                checkPowerPdfName(fileName, fio, errors, warnings, okMessages);
                continue;
            }

            if (isStatementPdfName(normalized)) {
                info.push(`PDF заявления: ${fileName}`);
                checkedFiles.add(normalized);
                checkStatementPdfName(fileName, fio, errors, warnings, okMessages);
            }
        }
    }

    function findPdfNameNearText(labelText) {
        for (const el of elementsWithText(labelText)) {
            let current = el;

            for (let i = 0; i < 8 && current; i++) {
                const text = current.textContent || '';

                if (text.toLowerCase().includes('.pdf')) {
                    const name = extractPdfName(text, labelText);
                    if (name) return name;
                }

                current = current.parentElement;
            }
        }

        return null;
    }

    function extractPdfName(text, labelText) {
        const normalized = text.replace(/\s+/g, ' ').replace(labelText, ' ').trim();
        const matches = normalized.match(/[А-Яа-яЁёA-Za-z0-9№_\- ().]+\.pdf/gi);

        if (!matches || matches.length === 0) return null;

        return matches.map(trimPdfFileName).filter(x => x.length > 4).sort((a, b) => a.length - b.length)[0];
    }

    function extractPdfNamesFromPage() {
        const matches = getPageText().match(/[А-Яа-яЁёA-Za-z0-9№_\- ().]+\.pdf/gi) || [];
        return unique(matches.map(trimPdfFileName).filter(x => x.length > 4));
    }

    function checkPowerPdfName(fileName, fio, errors, warnings, okMessages) {
        const name = fileName.trim();

        checkFileNameBasics(name, errors, warnings);

        if (!isAcceptedPowerPdfTitle(normalizeDocumentText(name))) {
            errors.push(`Файл «${name}»: должно быть «Выписка из приказа Фамилия.pdf».`);
            return;
        }

        checkFioInFileName(name, fio, 'Выписка из приказа', errors, warnings, okMessages);
    }

    function checkStatementPdfName(fileName, fio, errors, warnings, okMessages) {
        const name = fileName.trim();
        const normalized = normalizeDocumentText(name);

        checkFileNameBasics(name, errors, warnings);

        if (normalized.includes('сертефикат')) {
            errors.push(`Файл «${name}»: ошибка, нужно писать «сертификат».`);
            return;
        }

        if (!normalized.includes('заявление на сертификат')) {
            errors.push(`Файл «${name}»: должно быть «Заявление на сертификат Фамилия.pdf».`);
            return;
        }

        checkFioInFileName(name, fio, 'Заявление на сертификат', errors, warnings, okMessages);
    }

    function checkFileNameBasics(name, errors, warnings) {
        if (!/\.pdf$/i.test(name)) errors.push(`Файл «${name}»: должен заканчиваться на .pdf.`);
        if (/[<>:"\/\\|?*]/.test(name)) warnings.push(`В названии файла есть запрещённые символы: «${name}».`);
    }

    function checkFioInFileName(fileName, fio, docTitle, errors, warnings, okMessages) {
        if (!fio || !fio.surname) {
            warnings.push(`Файл «${fileName}»: не могу проверить ФИО, потому что ФИО ещё не было найдено на предыдущей странице.`);
            return;
        }

        const normalizedFile = normalizeDocumentText(fileName);
        const missing = [];

        if (!normalizedFile.includes(normalizeDocumentText(fio.surname))) missing.push(fio.surname);

        if (REQUIRE_FULL_FIO_IN_FILE) {
            if (fio.name && !normalizedFile.includes(normalizeDocumentText(fio.name))) missing.push(fio.name);
            if (fio.patronymic && !normalizedFile.includes(normalizeDocumentText(fio.patronymic))) missing.push(fio.patronymic);
        }

        if (missing.length > 0) {
            errors.push(
                `Файл «${fileName}»: в названии не найдена фамилия. ` +
                `Нужно примерно: «${docTitle} ${fio.surname}.pdf». Не найдено: ${missing.join(', ')}.`
            );
            return;
        }

        okMessages.push(`Файл «${fileName}»: название и фамилия проверены.`);
    }

    const POWER_TITLE_MISTAKES = [
        'выписк аиз приказа', 'выпискаи з приказа', 'выписка изприказа',
        'выписка с приказа', 'выписка от приказа', 'выписка приказа', 'выпис ка из приказа'
    ];

    function trimPdfFileName(value) {
        const text = String(value || '').replace(/\s+/g, ' ').trim();
        const lower = normalizeDocumentText(text);

        const starts = ['выписка из приказа', ...POWER_TITLE_MISTAKES, 'заявление на сертификат', 'заявление на сертефикат']
            .map(marker => lower.indexOf(marker))
            .filter(index => index >= 0);

        if (starts.length === 0) return text;

        return text.slice(Math.min(...starts)).trim();
    }

    function isPowerPdfName(normalized) {
        return normalized.includes('выписка') || normalized.includes('приказа') || normalized.includes('выписк аиз');
    }

    function isStatementPdfName(normalized) {
        return normalized.startsWith('заявление на сертификат') || normalized.startsWith('заявление на сертефикат');
    }

    function isAcceptedPowerPdfTitle(normalized) {
        return normalized.includes('выписка из приказа') || normalized.includes('выписка с приказа');
    }

    function detectPowerTitleMistake(normalized) {
        return POWER_TITLE_MISTAKES.some(mistake => normalized.includes(mistake));
    }

    // =========================================================================
    // ФИО между страницами
    // =========================================================================

    function rememberFioFromFields(fields, info) {
        const surname = fields.surname ? fields.surname.value : '';
        const name = fields.name ? fields.name.value : '';
        const patronymic = fields.patronymic ? fields.patronymic.value : '';

        if (!surname || !name) return;

        try {
            localStorage.setItem(FIO_STORAGE_KEY, JSON.stringify({ surname, name, patronymic, savedAt: Date.now() }));
            info.push(`ФИО сохранено для проверки файлов: ${[surname, name, patronymic].filter(Boolean).join(' ')}`);
        } catch (e) {}
    }

    function getSavedFio() {
        try {
            const data = JSON.parse(localStorage.getItem(FIO_STORAGE_KEY) || 'null');

            if (!data || !data.surname) return null;

            return {
                surname: String(data.surname || '').trim(),
                name: String(data.name || '').trim(),
                patronymic: String(data.patronymic || '').trim()
            };
        } catch (e) {
            return null;
        }
    }

    // =========================================================================
    // Валидаторы
    // =========================================================================

    function validateRussianName(value) {
        value = String(value || '').trim();

        if (!value) return 'поле не заполнено';
        if (/[A-Za-z]/.test(value)) return 'есть английские буквы';
        if (/\d/.test(value)) return 'не должно быть цифр';
        if (!/^[А-ЯЁ][а-яё-]+$/.test(value)) return 'должно начинаться с большой буквы и содержать только русские буквы';

        return null;
    }

    function validateRussianNameOptional(value) {
        return String(value || '').trim() ? validateRussianName(value) : null;
    }

    function validatePassportSeries(value) {
        const digits = onlyDigits(value);

        if (!digits) return 'серия паспорта не заполнена';
        if (digits.length !== 4) return 'серия паспорта должна содержать 4 цифры';

        return null;
    }

    function validatePassportNumber(value) {
        const digits = onlyDigits(value);

        if (!digits) return 'номер паспорта не заполнен';
        if (digits.length !== 6) return 'номер паспорта должен содержать 6 цифр';

        return null;
    }

    function validateDepartmentCode(value) {
        value = String(value || '').trim();

        if (!value) return 'код подразделения не заполнен';
        if (!/^\d{3}-\d{3}$/.test(value)) return 'код подразделения должен быть в формате 000-000';

        return null;
    }

    function validateDate(value, mode) {
        value = String(value || '').trim();

        if (!value) return 'дата не заполнена';

        const date = parseDate(value);

        if (!date) return 'неверный формат даты. Нужно ДД.ММ.ГГГГ';
        if (date > new Date()) return 'дата не может быть в будущем';
        if (date.getFullYear() < 1900) return 'слишком старая дата';

        if (mode === 'birth') {
            const age = getAge(date);

            if (age < 14) return 'возраст меньше 14 лет, проверь дату рождения';
            if (age > 100) return 'возраст больше 100 лет, проверь дату рождения';
        }

        return null;
    }

    function validateBirthPlace(value) {
        value = String(value || '').trim();

        if (!value) return 'место рождения не заполнено';
        if (/[A-Za-z]/.test(value)) return 'есть английские буквы';
        if (value.length < 5) return 'слишком короткое значение';
        if (!/^[А-Яа-яЁё0-9\s.,№\-()]+$/.test(value)) return 'есть лишние символы';

        return null;
    }

    function validateRussianText(value) {
        value = String(value || '').trim();

        if (!value) return 'поле не заполнено';
        if (/[A-Za-z]/.test(value)) return 'есть английские буквы';
        if (/[<>={}\[\]\\]/.test(value)) return 'есть подозрительные символы';
        if (!/[А-Яа-яЁё]/.test(value)) return 'должны быть русские буквы';

        return null;
    }

    function validateRussianTextOptional(value) {
        return String(value || '').trim() ? validateRussianText(value) : null;
    }

    function validateCity(value) {
        value = String(value || '').trim();

        if (!value) return 'город не заполнен';
        if (/[A-Za-z]/.test(value)) return 'есть английские буквы';
        if (!/[А-Яа-яЁё]/.test(value)) return 'должны быть русские буквы';
        if (!/^[А-Яа-яЁё0-9\s.,№\-()]+$/.test(value)) return 'есть лишние символы';

        return null;
    }

    function validateEmail(value) {
        value = String(value || '').trim();

        if (!value) return 'email не заполнен';
        if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(value)) return 'неверный формат email';

        return null;
    }

    function validateInn12(value) {
        const digits = onlyDigits(value);

        if (!digits) return 'ИНН не заполнен';
        if (digits.length !== 12) return 'ИНН физического лица должен содержать 12 цифр';
        if (!checkInn12(digits)) return 'контрольная сумма ИНН не совпадает';

        return null;
    }

    function validateSnils(value) {
        const digits = onlyDigits(value);

        if (!digits) return 'СНИЛС не заполнен';
        if (digits.length !== 11) return 'СНИЛС должен содержать 11 цифр';
        if (!checkSnils(digits)) return 'контрольное число СНИЛС не совпадает';

        return null;
    }

    function validateNotPlaceholder(value) {
        value = String(value || '').trim();

        if (!value) return 'поле не заполнено';

        const lower = value.toLowerCase();

        if (lower.includes('выберите') || lower.includes('укажите') || lower.includes('не выбрано') || lower.includes('select')) {
            return 'значение не выбрано';
        }

        return null;
    }

    function parseDate(value) {
        value = String(value || '').trim();

        let m = value.match(/^(\d{2})\.(\d{2})\.(\d{4})$/);

        if (m) return makeDate(Number(m[3]), Number(m[2]) - 1, Number(m[1]));

        m = value.match(/^(\d{4})-(\d{2})-(\d{2})$/);

        if (m) return makeDate(Number(m[1]), Number(m[2]) - 1, Number(m[3]));

        return null;
    }

    function makeDate(y, mo, d) {
        const date = new Date(y, mo, d);
        return (date.getFullYear() === y && date.getMonth() === mo && date.getDate() === d) ? date : null;
    }

    function normalizeDateForCompare(value) {
        const parsed = parseDate(String(value || '').trim());

        if (!parsed) {
            const digits = onlyDigits(value);
            return digits.length >= 8 ? digits.slice(0, 8) : '';
        }

        const d = String(parsed.getDate()).padStart(2, '0');
        const m = String(parsed.getMonth() + 1).padStart(2, '0');

        return `${d}${m}${parsed.getFullYear()}`;
    }

    function getAge(date) {
        const now = new Date();
        let age = now.getFullYear() - date.getFullYear();
        const m = now.getMonth() - date.getMonth();

        if (m < 0 || (m === 0 && now.getDate() < date.getDate())) age--;

        return age;
    }

    function checkInn12(inn) {
        const n = inn.split('').map(Number);

        const c11 = ((7*n[0] + 2*n[1] + 4*n[2] + 10*n[3] + 3*n[4] + 5*n[5] + 9*n[6] + 4*n[7] + 6*n[8] + 8*n[9]) % 11) % 10;
        const c12 = ((3*n[0] + 7*n[1] + 2*n[2] + 4*n[3] + 10*n[4] + 3*n[5] + 5*n[6] + 9*n[7] + 4*n[8] + 6*n[9] + 8*n[10]) % 11) % 10;

        return c11 === n[10] && c12 === n[11];
    }

    function checkSnils(snils) {
        const nums = snils.split('').map(Number);
        let sum = 0;

        for (let i = 0; i < 9; i++) sum += nums[i] * (9 - i);

        let control;

        if (sum < 100) {
            control = sum;
        } else if (sum === 100 || sum === 101) {
            control = 0;
        } else {
            control = sum % 101;
            if (control === 100) control = 0;
        }

        return control === Number(snils.slice(9, 11));
    }

    // =========================================================================
    // Мелочи
    // =========================================================================

    function onlyDigits(value) {
        return String(value || '').replace(/\D/g, '');
    }

    function normalizeCompare(value) {
        return String(value || '').toLowerCase().replace(/ё/g, 'е').replace(/[«»"]/g, '').replace(/\s+/g, ' ').trim();
    }

    const normalizeDocumentText = normalizeCompare;

    function isEmptyValue(value) {
        if (!value) return true;

        const lower = String(value).toLowerCase();

        return lower.includes('укажите') || lower.includes('выберите') || lower.includes('не выбрано');
    }

    function cleanLabel(value) {
        return String(value || '').replace(/\*/g, ' ').replace(/\s+/g, ' ').trim();
    }

    function normalize(value) {
        return cleanLabel(value).toLowerCase();
    }

    function getOwnText(el) {
        let text = '';

        for (const node of el.childNodes) {
            if (node.nodeType === Node.TEXT_NODE) text += node.textContent.trim() + ' ';
        }

        return text.trim();
    }

    function getNearbyText(el) {
        const parts = [];
        let current = el;

        for (let i = 0; i < 6 && current; i++) {
            const text = cleanLabel(current.textContent || '');
            if (text && text.length < 400) parts.push(text);
            current = current.parentElement;
        }

        return parts.join(' ');
    }

    function looksBlue(color) {
        const nums = parseRgb(color);

        if (!nums) return false;

        return nums[2] > 140 && nums[1] > 70 && nums[0] < 140;
    }

    function looksGray(color) {
        const nums = parseRgb(color);

        if (!nums) return false;

        const [r, g, b] = nums;

        return Math.abs(r - g) < 25 && Math.abs(g - b) < 25 && r > 120 && r < 245;
    }

    function parseRgb(color) {
        const m = String(color).match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
        return m ? [Number(m[1]), Number(m[2]), Number(m[3])] : null;
    }

    function isVisible(el) {
        if (!el || el.nodeType !== 1) return false;

        const cached = ctx && ctx.vis;

        if (cached && cached.has(el)) return cached.get(el);

        let visible;

        if (el.checkVisibility) {
            visible = el.checkVisibility({ opacityProperty: true, visibilityProperty: true, contentVisibilityAuto: true });
        } else {
            const style = window.getComputedStyle(el);
            visible = style.display !== 'none' && style.visibility !== 'hidden' && style.opacity !== '0';
        }

        if (visible) {
            const rect = el.getBoundingClientRect();
            visible = rect.width > 0 && rect.height > 0;
        }

        if (cached) cached.set(el, visible);

        return visible;
    }

    function unique(arr) {
        return [...new Set(arr.filter(Boolean))];
    }

    const MARK_CLASSES = ['fc-error', 'fc-ok', 'fc-checked', 'fc-1c-error'];

    function clearMarks() {
        for (const el of document.querySelectorAll('.' + MARK_CLASSES.join(', .'))) {
            el.classList.remove(...MARK_CLASSES);
        }
    }

    // ok      — зелёный, значение сверено с 1С и совпало
    // checked — синий, формат правильный, но с 1С не сверялось
    // error / 1c-error — красный
    function markElement(el, status) {
        if (!el) return;

        el.classList.remove(...MARK_CLASSES);

        if (status === 'ok') el.classList.add('fc-ok');
        if (status === 'checked') el.classList.add('fc-checked');
        if (status === 'error') el.classList.add('fc-error');
        if (status === '1c-error') el.classList.add('fc-1c-error');
    }

    // =========================================================================
    // Панель
    // =========================================================================

    function removePanel() {
        const panel = document.getElementById('data-checker-panel');
        if (panel) panel.remove();
    }

    function renderPanel(errors, warnings, okMessages, info, unverified) {
        let panel = document.getElementById('data-checker-panel');

        if (!panel) {
            panel = document.createElement('div');
            panel.id = 'data-checker-panel';

            if (localStorage.getItem(COLLAPSE_KEY) === '1') panel.classList.add('collapsed');

            panel.addEventListener('click', event => {
                if (!event.target.closest('.title')) return;

                panel.classList.toggle('collapsed');
                localStorage.setItem(COLLAPSE_KEY, panel.classList.contains('collapsed') ? '1' : '0');
            });

            document.body.appendChild(panel);
        }

        const uniqueErrors = unique(errors);
        const uniqueWarnings = unique(warnings);
        const uniqueOk = unique(okMessages);
        const uniqueInfo = unique(info);

        const badge = uniqueErrors.length > 0 ? `❌ ${uniqueErrors.length}` : '✓';

        let html = `<div class="title"><span>Проверка данных + 1С</span><span>${badge} ▾</span></div><div class="body">`;

        if (uniqueErrors.length === 0 && uniqueWarnings.length === 0) {
            html += `<div class="ok">✓ Ошибок не найдено</div>`;
        }

        html += section('Ошибки:', uniqueErrors, 'bad');
        html += section('Предупреждения:', uniqueWarnings, 'warn');
        html += section('Совпало с 1С:', uniqueOk, 'ok');
        html += section('С 1С не сверялось:', unique(unverified || []), 'info');

        html +=
            `<div class="stats" style="margin-top:8px;padding-top:6px;">` +
            `<span style="color:#2e7d32">■</span> сверено с 1С &nbsp; ` +
            `<span style="color:#1e88e5">■</span> формат верный, но в 1С этого нет &nbsp; ` +
            `<span style="color:#c62828">■</span> ошибка` +
            `</div>`;

        if (SHOW_FOUND_FIELDS) {
            html += `<div style="margin-top:8px;"><b>Найденные данные:</b></div>`;
            html += uniqueInfo.length === 0
                ? `<div class="info">Пока поля не найдены на этой странице.</div>`
                : uniqueInfo.map(f => `<div class="info">• ${escapeHtml(f)}</div>`).join('');
        }

        html += renderStats() + `</div>`;

        panel.innerHTML = html;
    }

    function section(title, items, cls) {
        if (items.length === 0) return '';

        return `<div style="margin-top:8px;"><b>${title}</b></div>` +
            items.map(item => `<div class="${cls}">• ${escapeHtml(item)}</div>`).join('');
    }

    function renderStats() {
        const dotClass = stats.online === null ? 'idle' : stats.online ? 'up' : 'down';
        const state = stats.online === null ? 'нет запросов' : stats.online ? 'онлайн' : 'нет связи';
        const latency = stats.lastMs ? `${(stats.lastMs / 1000).toFixed(1)} с` : '—';

        let html =
            `<div class="stats">` +
            `<span class="dot ${dotClass}">●</span> 1С ${escapeHtml(API_1C)}: ${state} · ответ ${latency}<br>` +
            `запросов ${stats.requests} · из кэша ${stats.cacheHits} · ошибок ${stats.errors} · ` +
            `проверок ${stats.checks} по ${stats.lastCheckMs} мс`;

        if (stats.lastError) html += `<br>последняя ошибка: ${escapeHtml(stats.lastError)}`;

        return html + `</div>`;
    }

    function escapeHtml(text) {
        return String(text)
            .replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')
            .replaceAll('"', '&quot;').replaceAll("'", '&#039;');
    }

    function escapeCss(value) {
        if (window.CSS && window.CSS.escape) return window.CSS.escape(value);
        return String(value).replace(/["\\]/g, '\\$&');
    }

    function addStyle(css) {
        const old = document.getElementById('data-checker-style');

        if (old) old.remove();

        const style = document.createElement('style');
        style.id = 'data-checker-style';
        style.textContent = css;
        (document.head || document.documentElement).appendChild(style);
    }

    // =========================================================================
    // Самопроверка: открой страницу с #fc-test или вызови __formCheckerSelfTest()
    // =========================================================================

    function selfTest() {
        const eq = (actual, expected, label) => {
            if (actual !== expected) throw new Error(`${label}: получили ${JSON.stringify(actual)}, ждали ${JSON.stringify(expected)}`);
        };

        eq(checkInn12('500100732259'), true, 'ИНН валидный');
        eq(checkInn12('500100732258'), false, 'ИНН с битой контрольной суммой');
        eq(checkSnils('11223344595'), true, 'СНИЛС валидный');
        eq(checkSnils('11223344594'), false, 'СНИЛС с битым контрольным числом');
        eq(validateDepartmentCode('770-053'), null, 'код подразделения');
        eq(validateDepartmentCode('770053') !== null, true, 'код подразделения без дефиса');
        eq(normalizeDateForCompare('01.02.2003'), '01022003', 'дата ДД.ММ.ГГГГ');
        eq(normalizeDateForCompare('2003-02-01'), '01022003', 'дата ISO');
        eq(validateDate('31.02.2003', 'past') !== null, true, '31 февраля');
        eq(trimPdfFileName('скачать Выписка из приказа Иванов.pdf'), 'Выписка из приказа Иванов.pdf', 'обрезка имени файла');
        eq(detectPowerTitleMistake('выписка с приказа'), true, 'ошибка в названии');
        eq(validateRussianName('Иванов'), null, 'фамилия');
        eq(validateRussianName('Ivanov') !== null, true, 'латиница в фамилии');

        testLabelMatching(eq);

        console.log('%cform_checker: самопроверка пройдена', 'color:#2e7d32');
    }

    // Главная проверка после версии 10.1: поле не должно подхватывать подпись соседнего поля.
    function testLabelMatching(eq) {
        const box = document.createElement('div');

        box.innerHTML =
            '<div><label>Город или населенный пункт организации*</label><div><input id="fc-t-city"></div></div>' +
            '<div><label>Адрес (название улицы и номер дома юридического лица)*</label><div><input id="fc-t-addr"></div></div>' +
            '<div><label for="fc-t-inn">ИНН*</label><div><input id="fc-t-inn"></div></div>' +
            '<div><label>Ваша должность*</label><div><input id="fc-t-post"></div></div>';

        document.body.appendChild(box);

        if (!document.getElementById('fc-t-city')) {
            box.remove();
            console.log('form_checker: проверка подписей пропущена — нет настоящего DOM');
            return;
        }

        try {
            const ruleOf = id => {
                const matched = findRuleByCandidates(computeLabelCandidates(document.getElementById(id)));
                return matched ? matched.rule.key : null;
            };

            eq(ruleOf('fc-t-city'), 'city', 'город определяется по своей подписи');
            eq(ruleOf('fc-t-addr'), null, 'адрес не должен подхватывать правило соседнего поля');
            eq(ruleOf('fc-t-inn'), 'inn', 'ИНН определяется по label[for]');
            eq(ruleOf('fc-t-post'), 'position', 'должность определяется по своей подписи');
        } finally {
            box.remove();
        }
    }

    window.__formCheckerSelfTest = selfTest;

    if (location.hash === '#fc-test') selfTest();

    start();
})();
