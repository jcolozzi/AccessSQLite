// @ts-check
/**
 * AxLite — Monaco-powered SQLite Front-End Client for Microsoft Access
 * Features:
 *   - Multi-tab Monaco SQL editor with live SQLite schema IntelliSense
 *   - Schema Explorer (Tables, Columns w/ PK/FK/NOT NULL/Type badges, Indexes, Views, Triggers)
 *   - Stored Queries manager (persisted in _axlite_saved_queries)
 *   - Executes all SQL operations (SELECT, DML, DDL, PRAGMA, RETURNING, transactions, multi-statement scripts)
 *   - Sortable Results Grid, Execution Messages, Explain Query Plan, CSV/JSON Export & Query History
 */
(function (AxLite) {
    'use strict';

    const bridge = AxLite.bridge;

    const SQLITE_KEYWORDS_AND_FUNCS = [
        'PRAGMA journal_mode;', 'PRAGMA foreign_keys;', 'PRAGMA table_xinfo(', 'PRAGMA index_list(',
        'PRAGMA integrity_check;', 'PRAGMA compile_options;', 'EXPLAIN QUERY PLAN ',
        'BEGIN IMMEDIATE TRANSACTION;', 'COMMIT;', 'ROLLBACK;', 'SAVEPOINT ', 'VACUUM;',
        'COALESCE(', 'IFNULL(', 'NULLIF(', 'IIF(', 'PRINTF(', 'SUBSTR(', 'INSTR(', 'REPLACE(',
        'ROUND(', 'ABS(', 'TOTAL(', 'GROUP_CONCAT(', 'JSON_EXTRACT(', 'JSON_OBJECT(', 'JSON_GROUP_ARRAY(',
        'ROW_NUMBER() OVER (', 'LAG(', 'LEAD(', 'RETURNING *'
    ];

    /** Loads Monaco 0.52.2 AMD build using same-origin workerMain.js (safe on https://msaccess/). */
    function loadMonaco() {
        const base = new URL('../vendor/monaco/', location.href).href;
        window['MonacoEnvironment'] = {
            getWorkerUrl: (_moduleId, label) => `${base}vs/base/worker/workerMain.js#${label}`
        };
        return new Promise((resolve, reject) => {
            const amdRequire = window['require'];
            if (!amdRequire) {
                reject(new Error('Monaco loader.js was not found at ../vendor/monaco/vs/loader.js'));
                return;
            }
            amdRequire.config({ paths: { vs: `${base}vs` } });
            amdRequire(['vs/editor/editor.main'], () => resolve(window['monaco']), reject);
        });
    }

    function quoteIdent(name) {
        return `"${String(name).replace(/"/g, '""')}"`;
    }

    function formatBytes(bytes) {
        const n = Number(bytes || 0);
        if (n <= 0) return 'in-memory';
        if (n < 1024) return `${n} B`;
        if (n < 1048576) return `${(n / 1024).toFixed(1)} KB`;
        return `${(n / 1048576).toFixed(2)} MB`;
    }

    function el(tag, attrs = {}, ...children) {
        const node = document.createElement(tag);
        for (const [k, v] of Object.entries(attrs || {})) {
            if (v === null || v === undefined || v === false) continue;
            if (k === 'class') node.className = v;
            else if (k === 'title') node.title = v;
            else if (k === 'disabled') node.disabled = Boolean(v);
            else if (k === 'value') /** @type {any} */ (node).value = v;
            else if (k === 'style' && typeof v === 'object') Object.assign(node.style, v);
            else if (k === 'on' && typeof v === 'object') {
                for (const [ev, fn] of Object.entries(v)) node.addEventListener(ev, fn);
            } else {
                node.setAttribute(k, String(v));
            }
        }
        for (const child of children.flat()) {
            if (child === null || child === undefined || child === false) continue;
            node.append(child instanceof Node ? child : document.createTextNode(String(child)));
        }
        return node;
    }

    function setChildren(target, ...children) {
        const clean = [];
        for (const child of children.flat()) {
            if (child === null || child === undefined || child === false) continue;
            clean.push(child instanceof Node ? child : document.createTextNode(String(child)));
        }
        target.replaceChildren(...clean);
    }

    /** Extracts distinct named SQL parameters (@name / :name) outside comments and quotes. */
    function extractSqlParams(sql) {
        if (!sql) return [];
        const cleaned = String(sql)
            .replace(/--[^\r\n]*/g, ' ')
            .replace(/\/\*[\s\S]*?\*\//g, ' ')
            .replace(/'(?:''|[^'])*'/g, ' ')
            .replace(/"(?:""|[^"])*"/g, ' ');
        const found = [];
        const seen = new Set();
        const re = /(?:^|[\s,(=\+\-\*\/<>!])([@:][A-Za-z_][A-Za-z0-9_]*)/g;
        let m;
        while ((m = re.exec(cleaned)) !== null) {
            const token = m[1];
            const key = token.toLowerCase();
            if (!seen.has(key)) {
                seen.add(key);
                found.push(token);
            }
        }
        return found;
    }

    const STORAGE_KEY = 'axlite.state.v1';

    class AxLiteApp {
        #monaco;
        #editor;
        #root;
        #darkMode = true;
        #busy = false;
        #progressNote = '';

        #dbInfo = {
            dbPath: '',
            dbName: '(Connecting...)',
            engineVersion: '',
            driverTitle: '',
            journalMode: '',
            foreignKeys: 1,
            fileSizeBytes: 0,
            inTransaction: false
        };

        #schema = { tables: [], views: [], triggers: [], attachedDbs: [] };
        #savedQueries = [];
        #expandedNodes = new Set();
        #treeFilter = '';

        /** @type {Array<{ id: string, title: string, savedName: string, category: string, description: string, model: any, savedAltVer: number, viewState: any }>} */
        #tabs = [];
        #activeTabId = '';
        #tabSeq = 0;

        #rowLimit = 1000;
        #activeBottomTab = 'results'; // results | messages | plan | history | erd
        #lastResult = null;
        #resultSets = [];
        #activeResultSetIdx = 0;
        #sortColIdx = -1;
        #sortAsc = true;
        #messages = [];
        #planNodes = [];
        #planSuggestions = [];
        #history = [];

        // Named SQL parameter values (@name / :name -> string)
        #paramValues = new Map();
        #detectedParams = [];

        // Inline Grid Editing state
        #selectedRowIdx = -1;
        /** @type {Map<string, Record<string, any>>} rowKey -> { colName: newVal } */
        #gridUpdates = new Map();
        /** @type {Array<Record<string, any>>} */
        #gridInserts = [];
        /** @type {Set<string>} rowKey */
        #gridDeletes = new Set();
        #virtualScrollCleanup = null;

        // DOM references
        #topbarEl;
        #treeEl;
        #queryTabsEl;
        #paramsBarEl;
        #editorPaneEl;
        #monacoHostEl;
        #resBarEl;
        #resSubBarEl;
        #resBodyEl;
        #statusEl;

        constructor(rootEl, monaco) {
            this.#root = rootEl;
            this.#monaco = monaco;
            const restored = this.#loadPersistedState();
            this.#buildShell();
            this.#initMonaco();
            this.#registerSqlCompletionProvider();
            this.#wireSaveModal();
            this.#wireAccessModal();

            if (!this.#darkMode) {
                document.body.classList.add('theme-light');
                this.#monaco.editor.setTheme('vs');
            }

            if (restored && Array.isArray(restored.tabs) && restored.tabs.length > 0) {
                for (const t of restored.tabs.slice(0, 12)) {
                    this.#createTab(t.title || 'Query', t.sql || '', {
                        savedName: t.savedName || '',
                        category: t.category || 'General',
                        description: t.description || ''
                    });
                }
                const targetIdx = Math.min(Math.max(0, Number(restored.activeTabIndex || 0)), this.#tabs.length - 1);
                this.#switchTab(this.#tabs[targetIdx].id);
            } else {
                this.#createTab('Query 1', '-- Press Ctrl+Enter or F5 to execute SQL (runs selection if highlighted)\nSELECT sqlite_version() AS SQLiteVersion;\n');
            }

            if (AxLite.events) {
                AxLite.events.on('query.progress', (info) => {
                    if (info && info.fetched) {
                        this.#progressNote = `Fetching... ${info.fetched.toLocaleString()} rows`;
                        this.#renderStatusBar(this.#progressNote);
                    }
                });
            }

            this.connectInitial();
        }

        #buildShell() {
            this.#topbarEl = el('header', { class: 'ss-topbar' });

            const searchInput = el('input', {
                class: 'ss-input',
                type: 'search',
                placeholder: 'Filter tables, columns, queries...',
                on: {
                    input: (e) => {
                        this.#treeFilter = String(e.target.value || '').trim().toLowerCase();
                        this.#renderTree();
                    }
                }
            });
            this.#treeEl = el('div', { class: 'ss-tree' });
            const sidebar = el('aside', { class: 'ss-sidebar' },
                el('div', { class: 'ss-sidebar-search' }, searchInput),
                this.#treeEl
            );

            this.#queryTabsEl = el('div', { class: 'ss-query-tabs' });
            this.#paramsBarEl = el('div', { class: 'ss-params-bar', hidden: true });
            this.#monacoHostEl = el('div', { class: 'ss-monaco-host' });
            this.#editorPaneEl = el('div', { class: 'ss-editor-pane' }, this.#monacoHostEl);

            const splitter = el('div', { class: 'ss-splitter', title: 'Drag to resize editor / results' });
            this.#wireSplitter(splitter);

            this.#resBarEl = el('div', { class: 'ss-res-bar' });
            this.#resSubBarEl = el('div', { class: 'ss-res-subbar', hidden: true });
            this.#resBodyEl = el('div', { class: 'ss-res-body' });
            const resultsPane = el('div', { class: 'ss-results-pane' }, this.#resBarEl, this.#resSubBarEl, this.#resBodyEl);

            const center = el('section', { class: 'ss-center' },
                this.#queryTabsEl,
                this.#paramsBarEl,
                this.#editorPaneEl,
                splitter,
                resultsPane
            );

            this.#statusEl = el('footer', { class: 'ss-statusbar' });

            this.#root.replaceChildren(
                this.#topbarEl,
                el('div', { class: 'ss-workspace' }, sidebar, center),
                this.#statusEl
            );
        }

        #wireSplitter(splitter) {
            splitter.addEventListener('mousedown', (startEv) => {
                startEv.preventDefault();
                const startY = startEv.clientY;
                const startHeight = this.#editorPaneEl.getBoundingClientRect().height;
                const parentHeight = this.#editorPaneEl.parentElement.getBoundingClientRect().height;

                const onMove = (moveEv) => {
                    const next = Math.max(110, Math.min(parentHeight - 130, startHeight + (moveEv.clientY - startY)));
                    this.#editorPaneEl.style.height = `${next}px`;
                };
                const onUp = () => {
                    window.removeEventListener('mousemove', onMove);
                    window.removeEventListener('mouseup', onUp);
                };
                window.addEventListener('mousemove', onMove);
                window.addEventListener('mouseup', onUp);
            });
        }

        #initMonaco() {
            this.#editor = this.#monaco.editor.create(this.#monacoHostEl, {
                theme: 'vs-dark',
                language: 'sql',
                automaticLayout: true,
                fontSize: 13.5,
                fontFamily: '"Cascadia Code", Consolas, "Courier New", monospace',
                minimap: { enabled: false },
                tabSize: 4,
                insertSpaces: true,
                scrollBeyondLastLine: false,
                wordWrap: 'on',
                suggestOnTriggerCharacters: true,
                model: null
            });

            // Keyboard shortcuts: Ctrl+Enter or F5 -> Run SQL; Ctrl+S -> Save Stored Query
            this.#editor.addCommand(this.#monaco.KeyMod.CtrlCmd | this.#monaco.KeyCode.Enter, () => this.runActiveSql());
            this.#editor.addCommand(this.#monaco.KeyCode.F5, () => this.runActiveSql());
            this.#editor.addCommand(this.#monaco.KeyMod.CtrlCmd | this.#monaco.KeyCode.KeyS, () => this.promptSaveQuery());
            this.#editor.onDidChangeCursorPosition(() => this.#renderStatusBar());

            document.addEventListener('keydown', (e) => {
                if ((e.ctrlKey || e.metaKey) && String(e.key || '').toLowerCase() === 's') {
                    e.preventDefault();
                    this.promptSaveQuery();
                } else if (e.key === 'F5') {
                    e.preventDefault();
                    this.runActiveSql();
                }
            });
        }

        #registerSqlCompletionProvider() {
            const monaco = this.#monaco;
            monaco.languages.registerCompletionItemProvider('sql', {
                triggerCharacters: ['.', ' ', '"'],
                provideCompletionItems: (model, position) => {
                    const word = model.getWordUntilPosition(position);
                    const range = {
                        startLineNumber: position.lineNumber,
                        endLineNumber: position.lineNumber,
                        startColumn: word.startColumn,
                        endColumn: word.endColumn
                    };

                    const linePrefix = model.getValueInRange({
                        startLineNumber: position.lineNumber,
                        startColumn: 1,
                        endLineNumber: position.lineNumber,
                        endColumn: position.column
                    });

                    const dotMatch = /([A-Za-z0-9_"]+)\.\s*[A-Za-z0-9_]*$/.exec(linePrefix);
                    const suggestions = [];

                    if (dotMatch) {
                        const rawTable = dotMatch[1].replace(/"/g, '').toLowerCase();
                        const matchObj = [...this.#schema.tables, ...this.#schema.views]
                            .find((t) => t.name.toLowerCase() === rawTable);
                        if (matchObj) {
                            for (const c of matchObj.columns || []) {
                                suggestions.push({
                                    label: c.name,
                                    kind: monaco.languages.CompletionItemKind.Field,
                                    detail: `${matchObj.name}.${c.name} (${c.type || 'ANY'})`,
                                    insertText: /\W/.test(c.name) ? quoteIdent(c.name) : c.name,
                                    range
                                });
                            }
                            return { suggestions };
                        }
                    }

                    for (const tbl of this.#schema.tables || []) {
                        suggestions.push({
                            label: tbl.name,
                            kind: monaco.languages.CompletionItemKind.Class,
                            detail: `Table (${tbl.rowCount ?? 0} rows)`,
                            insertText: /\W/.test(tbl.name) ? quoteIdent(tbl.name) : tbl.name,
                            range
                        });
                        for (const col of tbl.columns || []) {
                            suggestions.push({
                                label: col.name,
                                kind: monaco.languages.CompletionItemKind.Field,
                                detail: `${tbl.name} · ${col.type || 'ANY'}${col.pk ? ' [PK]' : ''}`,
                                insertText: /\W/.test(col.name) ? quoteIdent(col.name) : col.name,
                                range
                            });
                        }
                    }

                    for (const vw of this.#schema.views || []) {
                        suggestions.push({
                            label: vw.name,
                            kind: monaco.languages.CompletionItemKind.Interface,
                            detail: 'View',
                            insertText: /\W/.test(vw.name) ? quoteIdent(vw.name) : vw.name,
                            range
                        });
                    }

                    for (const kw of SQLITE_KEYWORDS_AND_FUNCS) {
                        suggestions.push({
                            label: kw,
                            kind: monaco.languages.CompletionItemKind.Function,
                            detail: 'SQLite built-in / PRAGMA',
                            insertText: kw,
                            range
                        });
                    }

                    return { suggestions };
                }
            });
        }

        // =====================================================================
        // Connection & Schema Sync
        // =====================================================================

        async connectInitial() {
            this.#renderAll();
            try {
                const initData = await bridge.call('axlite.init');
                this.#applyHostState(initData);
                this.#logMessage('ok', `Connected to ${this.#dbInfo.dbPath || ':memory:'} (${this.#dbInfo.driverTitle} v${this.#dbInfo.engineVersion})`);
                if (this.#schema.tables.length > 0 && this.#tabs.length === 1) {
                    const preferred = this.#schema.tables.find((t) => !String(t.name).startsWith('_')) || this.#schema.tables[0];
                    const firstTbl = preferred.name;
                    this.#expandedNodes.add(`tbl:${firstTbl}`);
                    const tab = this.activeTab;
                    if (tab && tab.model.getValue().includes('SELECT sqlite_version()')) {
                        const starterSql = `-- Connected to ${this.#dbInfo.dbName}\n-- Press Ctrl+Enter or F5 to execute; highlight any block to run just that selection.\nSELECT * FROM ${quoteIdent(firstTbl)} LIMIT 100;\n`;
                        tab.model.setValue(starterSql);
                        tab.savedAltVer = tab.model.getAlternativeVersionId();
                        this.#renderAll();
                        await this.runActiveSql(starterSql);
                        return;
                    }
                }
                this.#renderAll();
            } catch (err) {
                this.#logMessage('err', `Host connection error: ${err.message}`);
                this.#activeBottomTab = 'messages';
                this.#renderAll();
            }
        }

        #applyHostState(data) {
            if (!data) return;
            if (data.dbPath !== undefined) this.#dbInfo.dbPath = data.dbPath;
            if (data.dbName !== undefined) this.#dbInfo.dbName = data.dbName;
            if (data.engineVersion !== undefined) this.#dbInfo.engineVersion = data.engineVersion;
            if (data.driverTitle !== undefined) this.#dbInfo.driverTitle = data.driverTitle;
            if (data.journalMode !== undefined) this.#dbInfo.journalMode = data.journalMode;
            if (data.foreignKeys !== undefined) this.#dbInfo.foreignKeys = data.foreignKeys;
            if (data.fileSizeBytes !== undefined) this.#dbInfo.fileSizeBytes = data.fileSizeBytes;
            if (data.inTransaction !== undefined) this.#dbInfo.inTransaction = Boolean(data.inTransaction);
            if (data.schema) this.#schema = data.schema;
            if (data.savedQueries) this.#savedQueries = data.savedQueries;
        }

        async refreshSchema() {
            try {
                const res = await bridge.call('axlite.init');
                this.#applyHostState(res);
                this.#renderAll();
            } catch (err) {
                this.#logMessage('err', `Schema refresh failed: ${err.message}`);
                this.#activeBottomTab = 'messages';
                this.#renderResultsPane();
            }
        }

        async openDatabaseDialog(mode) {
            try {
                const res = await bridge.call('axlite.openDialog', { mode });
                if (res && !res.cancelled) {
                    this.#expandedNodes.clear();
                    this.#lastResult = null;
                    this.#applyHostState(res);
                    if (this.#schema.tables.length > 0) {
                        this.#expandedNodes.add(`tbl:${this.#schema.tables[0].name}`);
                    }
                    this.#logMessage('ok', `Opened database: ${this.#dbInfo.dbPath}`);
                    this.#renderAll();
                }
            } catch (err) {
                this.#logMessage('err', `Open database error: ${err.message}`);
                this.#activeBottomTab = 'messages';
                this.#renderAll();
            }
        }

        async openInMemoryDb() {
            try {
                const res = await bridge.call('axlite.openPath', { dbPath: ':memory:' });
                this.#expandedNodes.clear();
                this.#lastResult = null;
                this.#applyHostState(res);
                this.#logMessage('ok', 'Switched to isolated :memory: SQLite database.');
                this.#renderAll();
            } catch (err) {
                this.#logMessage('err', err.message);
                this.#activeBottomTab = 'messages';
                this.#renderAll();
            }
        }

        // =====================================================================
        // SQL Execution, Explain & DB Maintenance
        // =====================================================================

        get activeTab() {
            return this.#tabs.find((t) => t.id === this.#activeTabId) || null;
        }

        #getSqlToExecute() {
            const model = this.#editor.getModel();
            if (!model) return '';
            const sel = this.#editor.getSelection();
            if (sel && !sel.isEmpty()) {
                const selectedText = model.getValueInRange(sel).trim();
                if (selectedText.length > 0) return selectedText;
            }
            return model.getValue().trim();
        }

        async runActiveSql(overrideSql = '') {
            const sql = (overrideSql || this.#getSqlToExecute()).trim();
            if (!sql || this.#busy) return;

            this.#busy = true;
            this.#progressNote = '';
            this.#renderTopbar();
            this.#renderStatusBar('Running SQL...');

            const detected = extractSqlParams(sql);
            const paramsPayload = {};
            for (const pName of detected) {
                if (this.#paramValues.has(pName)) {
                    paramsPayload[pName] = this.#paramValues.get(pName);
                }
            }

            const startedAt = new Date().toLocaleTimeString();
            try {
                const res = await bridge.call('axlite.execSql', {
                    sql,
                    rowLimit: this.#rowLimit,
                    params: paramsPayload
                });

                this.#dbInfo.inTransaction = Boolean(res.inTransaction);
                if (res.fileSizeBytes !== undefined) this.#dbInfo.fileSizeBytes = res.fileSizeBytes;

                this.#history.unshift({
                    time: startedAt,
                    sql,
                    ok: true,
                    elapsedMs: res.totalElapsedMs,
                    summary: res.hasResultSet
                        ? `${res.rowCount} row(s)${res.truncated ? '+' : ''}`
                        : `${res.totalChanges} row(s) affected`
                });
                if (this.#history.length > 50) this.#history.length = 50;

                const stmtLines = (res.statements || []).map((s) =>
                    s.isQuery
                        ? `[#${s.index}] Query returned ${s.rowCount} row(s) in ${Number(s.elapsedMs).toFixed(2)} ms — ${s.sqlPreview}`
                        : `[#${s.index}] ${s.rowsAffected} row(s) affected (lastRowId=${s.lastInsertRowId}) in ${Number(s.elapsedMs).toFixed(2)} ms — ${s.sqlPreview}`
                );
                this.#logMessage('ok',
                    `Executed ${(res.statements || []).length} statement(s) in ${Number(res.totalElapsedMs).toFixed(2)} ms.` +
                    (stmtLines.length ? '\n' + stmtLines.join('\n') : '')
                );

                this.#clearGridEdits();
                if (res.hasResultSet) {
                    this.#resultSets = (Array.isArray(res.resultSets) && res.resultSets.length > 0)
                        ? res.resultSets
                        : [{
                            index: 1,
                            sqlPreview: sql.slice(0, 140),
                            columns: res.columns || [],
                            rows: res.rows || [],
                            rowCount: res.rowCount || 0,
                            truncated: Boolean(res.truncated),
                            elapsedMs: res.totalElapsedMs || 0,
                            editableTable: res.editableTable || '',
                            pkColumns: res.pkColumns || []
                        }];
                    this.#activeResultSetIdx = this.#resultSets.length - 1;
                    this.#lastResult = res;
                    this.#sortColIdx = -1;
                    this.#sortAsc = true;
                    this.#activeBottomTab = 'results';
                } else {
                    this.#resultSets = [];
                    this.#activeResultSetIdx = 0;
                    this.#lastResult = null;
                    this.#activeBottomTab = 'messages';
                }

                if (res.schemaChanged) {
                    const refreshed = await bridge.call('axlite.init');
                    this.#applyHostState(refreshed);
                }
                this.#persistState();
            } catch (err) {
                this.#history.unshift({
                    time: startedAt,
                    sql,
                    ok: false,
                    elapsedMs: 0,
                    summary: err.message
                });
                this.#logMessage('err', err.message);
                this.#activeBottomTab = 'messages';
            } finally {
                this.#busy = false;
                this.#progressNote = '';
                this.#renderAll();
                this.#editor.focus();
            }
        }

        async cancelActiveSql() {
            try {
                await bridge.call('axlite.cancelQuery', {});
                this.#logMessage('err', 'Cancel requested (sqlite3_interrupt sent).');
            } catch (_err) {
                // Ignore if already finished
            }
        }

        async explainActiveSql() {
            const sql = this.#getSqlToExecute();
            if (!sql || this.#busy) return;
            try {
                const res = await bridge.call('axlite.explainSql', { sql });
                this.#planNodes = res.nodes || [];
                this.#planSuggestions = res.suggestions || [];
                this.#activeBottomTab = 'plan';
                this.#renderResultsPane();
            } catch (err) {
                this.#logMessage('err', `Explain Plan failed: ${err.message}`);
                this.#activeBottomTab = 'messages';
                this.#renderResultsPane();
            }
        }

        async attachDatabase() {
            if (this.#busy) return;
            try {
                const res = await bridge.call('axlite.attachDb', {});
                if (res && !res.cancelled) {
                    if (res.init) this.#applyHostState(res.init);
                    this.#logMessage('ok', `Attached database "${res.alias}" (${res.dbPath}).`);
                    this.#renderAll();
                }
            } catch (err) {
                this.#logMessage('err', `Attach DB failed: ${err.message}`);
                this.#activeBottomTab = 'messages';
                this.#renderResultsPane();
            }
        }

        async detachDatabase(alias, ev) {
            if (ev) ev.stopPropagation();
            if (!alias || this.#busy) return;
            try {
                const res = await bridge.call('axlite.detachDb', { alias });
                if (res && res.init) this.#applyHostState(res.init);
                this.#logMessage('ok', `Detached database "${alias}".`);
                this.#renderAll();
            } catch (err) {
                this.#logMessage('err', `Detach DB failed: ${err.message}`);
                this.#activeBottomTab = 'messages';
                this.#renderResultsPane();
            }
        }

        async openDevTools() {
            try {
                await bridge.call('axlite.openDevTools', {});
            } catch (_err) {
                // Non-WebView2 fallback
            }
        }

        #getActiveResultSet() {
            if (this.#resultSets.length > 0) {
                const idx = Math.min(Math.max(0, this.#activeResultSetIdx), this.#resultSets.length - 1);
                return this.#resultSets[idx];
            }
            return this.#lastResult;
        }

        #clearGridEdits() {
            this.#selectedRowIdx = -1;
            this.#gridUpdates.clear();
            this.#gridInserts = [];
            this.#gridDeletes.clear();
        }

        #pendingEditCount() {
            let count = this.#gridInserts.length + this.#gridDeletes.size;
            for (const map of this.#gridUpdates.values()) {
                count += Object.keys(map).length;
            }
            return count;
        }

        #makeRowPkKey(rs, row) {
            const pkCols = rs.pkColumns || [];
            const cols = rs.columns || [];
            const parts = pkCols.map((pkName) => {
                const idx = cols.findIndex((c) => String(c.name).toLowerCase() === String(pkName).toLowerCase());
                return idx >= 0 ? String(row[idx]) : '';
            });
            return parts.join('\u001F');
        }

        #buildRowPkDict(rs, row) {
            const pkCols = rs.pkColumns || [];
            const cols = rs.columns || [];
            const obj = {};
            for (const pkName of pkCols) {
                const idx = cols.findIndex((c) => String(c.name).toLowerCase() === String(pkName).toLowerCase());
                if (idx >= 0) obj[pkName] = row[idx];
            }
            return obj;
        }

        #addGridRow() {
            const rs = this.#getActiveResultSet();
            if (!rs || !rs.editableTable) return;
            const blank = {};
            for (const col of rs.columns || []) {
                blank[col.name] = null;
            }
            this.#gridInserts.push(blank);
            this.#renderResultsPane();
        }

        #toggleDeleteSelectedRow() {
            const rs = this.#getActiveResultSet();
            if (!rs || !rs.editableTable || this.#selectedRowIdx < 0) return;
            const rows = this.#getSortedRows();
            if (this.#selectedRowIdx >= rows.length) return;
            const key = this.#makeRowPkKey(rs, rows[this.#selectedRowIdx]);
            if (this.#gridDeletes.has(key)) this.#gridDeletes.delete(key);
            else this.#gridDeletes.add(key);
            this.#renderResultsPane();
        }

        #buildGridEditsPayload() {
            const rs = this.#getActiveResultSet();
            if (!rs || !rs.editableTable) return null;
            const rows = this.#getSortedRows();
            const pkByKey = new Map();
            for (const r of rows) {
                pkByKey.set(this.#makeRowPkKey(rs, r), this.#buildRowPkDict(rs, r));
            }
            const updates = [];
            for (const [key, changes] of this.#gridUpdates.entries()) {
                if (!this.#gridDeletes.has(key) && Object.keys(changes).length > 0 && pkByKey.has(key)) {
                    updates.push({ pkValues: pkByKey.get(key), changes });
                }
            }
            const inserts = this.#gridInserts.map((vals) => {
                const clean = {};
                for (const [k, v] of Object.entries(vals)) {
                    if (v !== null && v !== undefined && v !== '') clean[k] = v;
                }
                return { values: clean };
            });
            const deletes = [];
            for (const key of this.#gridDeletes) {
                if (pkByKey.has(key)) deletes.push({ pkValues: pkByKey.get(key) });
            }
            return {
                table: rs.editableTable,
                pkColumns: rs.pkColumns || [],
                updates,
                inserts,
                deletes
            };
        }

        #previewGridEditsSql() {
            const payload = this.#buildGridEditsPayload();
            if (!payload) return;
            const lit = (v) => (v === null || v === undefined)
                ? 'NULL'
                : (typeof v === 'number' ? String(v) : `'${String(v).replace(/'/g, "''")}'`);
            const stmts = ['BEGIN IMMEDIATE TRANSACTION;'];
            for (const u of payload.updates) {
                const sets = Object.entries(u.changes).map(([k, v]) => `${quoteIdent(k)} = ${lit(v)}`).join(', ');
                const wh = Object.entries(u.pkValues).map(([k, v]) => `${quoteIdent(k)} = ${lit(v)}`).join(' AND ');
                stmts.push(`UPDATE ${quoteIdent(payload.table)} SET ${sets} WHERE ${wh};`);
            }
            for (const ins of payload.inserts) {
                const entries = Object.entries(ins.values);
                if (entries.length === 0) {
                    stmts.push(`INSERT INTO ${quoteIdent(payload.table)} DEFAULT VALUES;`);
                } else {
                    stmts.push(`INSERT INTO ${quoteIdent(payload.table)} (${entries.map(([k]) => quoteIdent(k)).join(', ')}) VALUES (${entries.map(([, v]) => lit(v)).join(', ')});`);
                }
            }
            for (const d of payload.deletes) {
                const wh = Object.entries(d.pkValues).map(([k, v]) => `${quoteIdent(k)} = ${lit(v)}`).join(' AND ');
                stmts.push(`DELETE FROM ${quoteIdent(payload.table)} WHERE ${wh};`);
            }
            stmts.push('COMMIT TRANSACTION;');
            this.openSqlInNewTab(`PendingEdits_${payload.table}`, stmts.join('\n') + '\n');
        }

        async #commitGridEdits() {
            const payload = this.#buildGridEditsPayload();
            if (!payload || this.#pendingEditCount() === 0 || this.#busy) return;
            this.#busy = true;
            this.#renderTopbar();
            try {
                const res = await bridge.call('axlite.applyGridEdits', payload);
                this.#clearGridEdits();
                this.#logMessage('ok',
                    `Committed grid edits on "${payload.table}": ${res.updated} updated, ${res.inserted} inserted, ${res.deleted} deleted.`
                );
                await this.refreshSchema();
                this.#busy = false;
                await this.runActiveSql();
            } catch (err) {
                this.#busy = false;
                this.#logMessage('err', `Grid edit commit failed: ${err.message}`);
                this.#activeBottomTab = 'messages';
                this.#renderAll();
            }
        }

        #loadPersistedState() {
            try {
                const raw = window.localStorage && window.localStorage.getItem(STORAGE_KEY);
                if (!raw) return null;
                const data = JSON.parse(raw);
                if (data.darkMode === false) this.#darkMode = false;
                if (typeof data.rowLimit === 'number') this.#rowLimit = data.rowLimit;
                if (Array.isArray(data.history)) this.#history = data.history.slice(0, 30);
                return data;
            } catch (_err) {
                return null;
            }
        }

        #persistState() {
            try {
                if (!window.localStorage) return;
                const activeIdx = Math.max(0, this.#tabs.findIndex((t) => t.id === this.#activeTabId));
                const payload = {
                    darkMode: this.#darkMode,
                    rowLimit: this.#rowLimit,
                    activeTabIndex: activeIdx,
                    tabs: this.#tabs.slice(0, 12).map((t) => ({
                        title: t.title,
                        savedName: t.savedName,
                        category: t.category,
                        description: t.description,
                        sql: t.model ? t.model.getValue() : ''
                    })),
                    history: this.#history.slice(0, 30)
                };
                window.localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
            } catch (_err) {
                // Ignore storage quota / privacy restrictions
            }
        }

        #refreshParamsBar() {
            const tab = this.activeTab;
            const sql = tab && tab.model ? tab.model.getValue() : '';
            const params = extractSqlParams(sql);
            const same = params.length === this.#detectedParams.length && params.every((p, i) => p === this.#detectedParams[i]);
            if (same) return;
            this.#detectedParams = params;

            if (params.length === 0) {
                this.#paramsBarEl.hidden = true;
                this.#paramsBarEl.replaceChildren();
                return;
            }
            this.#paramsBarEl.hidden = false;
            this.#paramsBarEl.replaceChildren(
                el('span', { style: { color: 'var(--text-secondary)', fontWeight: '600' } }, 'Params:'),
                ...params.map((pName) => el('span', { class: 'ss-param-chip' },
                    el('label', {}, pName),
                    el('input', {
                        class: 'ss-input',
                        type: 'text',
                        placeholder: 'value or NULL',
                        value: this.#paramValues.get(pName) ?? '',
                        on: {
                            input: (e) => { this.#paramValues.set(pName, e.target.value); }
                        }
                    })
                ))
            );
        }

        async runDbMaintenance(kind) {
            if (!kind || this.#busy) return;
            try {
                const res = await bridge.call('axlite.dbAction', { kind });
                if (res && !res.cancelled) {
                    if (res.fileSizeBytes !== undefined) this.#dbInfo.fileSizeBytes = res.fileSizeBytes;
                    this.#logMessage(res.ok === false ? 'err' : 'ok', res.message || `${kind} completed.`);
                    this.#activeBottomTab = 'messages';
                    await this.refreshSchema();
                }
            } catch (err) {
                this.#logMessage('err', `${kind} error: ${err.message}`);
                this.#activeBottomTab = 'messages';
                this.#renderResultsPane();
            }
        }

        async exportResultsCsv() {
            const rs = this.#getActiveResultSet();
            if (!rs || !rs.columns || !rs.columns.length) return;
            const cols = rs.columns;
            const rows = this.#getSortedRows();
            const esc = (v) => {
                if (v === null || v === undefined) return '';
                const s = String(v);
                return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
            };
            const lines = [cols.map((c) => esc(c.name)).join(',')];
            for (const r of rows) {
                lines.push(r.map((cell) => esc(cell)).join(','));
            }
            const csvText = lines.join('\r\n');
            try {
                const res = await bridge.call('axlite.dbAction', {
                    kind: 'export_csv',
                    csvText,
                    suggestedName: `${(this.activeTab?.title || 'query_results').replace(/[^A-Za-z0-9_-]/g, '_')}.csv`
                });
                if (res && !res.cancelled) {
                    this.#logMessage('ok', res.message || 'Exported CSV successfully.');
                }
            } catch (err) {
                this.#logMessage('err', `CSV export failed: ${err.message}`);
                this.#activeBottomTab = 'messages';
                this.#renderResultsPane();
            }
        }

        async copyResultsJson() {
            const rs = this.#getActiveResultSet();
            if (!rs || !rs.columns) return;
            const cols = rs.columns;
            const rows = this.#getSortedRows();
            const objs = rows.map((r) => {
                const o = {};
                cols.forEach((c, idx) => { o[c.name] = r[idx]; });
                return o;
            });
            const jsonText = JSON.stringify(objs, null, 2);
            try {
                await navigator.clipboard.writeText(jsonText);
                this.#logMessage('ok', `Copied ${objs.length} row(s) as JSON to clipboard.`);
                this.#renderStatusBar(`Copied ${objs.length} row(s) as JSON`);
            } catch (_err) {
                this.openSqlInNewTab('Results.json', jsonText);
            }
        }

        // =====================================================================
        // Editor Tabs & Stored Queries
        // =====================================================================

        #createTab(title, initialSql = '', meta = {}) {
            if (this.activeTab) {
                this.activeTab.viewState = this.#editor.saveViewState();
            }
            const id = `tab_${++this.#tabSeq}`;
            const model = this.#monaco.editor.createModel(initialSql, 'sql');
            model.onDidChangeContent(() => {
                this.#renderQueryTabs();
                this.#refreshParamsBar();
                this.#persistState();
            });
            const tab = {
                id,
                title,
                savedName: meta.savedName || '',
                category: meta.category || 'General',
                description: meta.description || '',
                model,
                savedAltVer: model.getAlternativeVersionId(),
                viewState: null
            };
            this.#tabs.push(tab);
            this.#switchTab(id);
            return tab;
        }

        openSqlInNewTab(title, sqlText, meta = {}) {
            const existing = meta.savedName
                ? this.#tabs.find((t) => t.savedName && t.savedName.toLowerCase() === meta.savedName.toLowerCase())
                : null;
            if (existing) {
                this.#switchTab(existing.id);
                return existing;
            }
            return this.#createTab(title, sqlText, meta);
        }

        #switchTab(tabId) {
            const current = this.activeTab;
            if (current && current.id !== tabId) {
                current.viewState = this.#editor.saveViewState();
            }
            const next = this.#tabs.find((t) => t.id === tabId);
            if (!next) return;
            this.#activeTabId = next.id;
            this.#editor.setModel(next.model);
            if (next.viewState) this.#editor.restoreViewState(next.viewState);
            this.#editor.focus();
            this.#renderQueryTabs();
            this.#refreshParamsBar();
            this.#renderStatusBar();
            this.#persistState();
        }

        #closeTab(tabId, ev) {
            if (ev) ev.stopPropagation();
            if (this.#tabs.length <= 1) {
                this.activeTab.model.setValue('');
                this.activeTab.title = 'Query 1';
                this.activeTab.savedName = '';
                this.#renderQueryTabs();
                this.#refreshParamsBar();
                this.#persistState();
                return;
            }
            const idx = this.#tabs.findIndex((t) => t.id === tabId);
            if (idx < 0) return;
            const [removed] = this.#tabs.splice(idx, 1);
            removed.model.dispose();
            if (this.#activeTabId === tabId) {
                const fallback = this.#tabs[Math.min(idx, this.#tabs.length - 1)];
                this.#switchTab(fallback.id);
            } else {
                this.#renderQueryTabs();
                this.#persistState();
            }
        }

        #insertAtCursor(text) {
            const sel = this.#editor.getSelection();
            if (!sel) return;
            this.#editor.executeEdits('schema-insert', [{
                range: sel,
                text,
                forceMoveMarkers: true
            }]);
            this.#editor.focus();
        }

        #wireSaveModal() {
            const modal = document.getElementById('ss-save-modal');
            const nameIn = /** @type {HTMLInputElement} */ (document.getElementById('ss-q-name'));
            const catIn = /** @type {HTMLInputElement} */ (document.getElementById('ss-q-cat'));
            const descIn = /** @type {HTMLInputElement} */ (document.getElementById('ss-q-desc'));
            const btnCancel = document.getElementById('ss-q-cancel');
            const btnConfirm = document.getElementById('ss-q-confirm');

            const close = () => {
                modal.hidden = true;
                this.#editor.focus();
            };

            btnCancel.addEventListener('click', close);
            modal.addEventListener('click', (e) => { if (e.target === modal) close(); });

            btnConfirm.addEventListener('click', async () => {
                const qName = nameIn.value.trim();
                const tab = this.activeTab;
                if (!qName || !tab) {
                    nameIn.focus();
                    return;
                }
                const sqlText = tab.model.getValue().trim();
                if (!sqlText) return;
                try {
                    const res = await bridge.call('axlite.saveQuery', {
                        name: qName,
                        category: catIn.value.trim() || 'General',
                        description: descIn.value.trim(),
                        sql: sqlText
                    });
                    this.#savedQueries = res.savedQueries || [];
                    tab.title = qName;
                    tab.savedName = qName;
                    tab.category = catIn.value.trim() || 'General';
                    tab.description = descIn.value.trim();
                    tab.savedAltVer = tab.model.getAlternativeVersionId();
                    close();
                    this.#logMessage('ok', `Saved stored query "${qName}".`);
                    this.#renderAll();
                } catch (err) {
                    this.#logMessage('err', `Save query failed: ${err.message}`);
                    close();
                    this.#activeBottomTab = 'messages';
                    this.#renderResultsPane();
                }
            });
        }

        promptSaveQuery() {
            const tab = this.activeTab;
            if (!tab) return;
            const modal = document.getElementById('ss-save-modal');
            const nameIn = /** @type {HTMLInputElement} */ (document.getElementById('ss-q-name'));
            const catIn = /** @type {HTMLInputElement} */ (document.getElementById('ss-q-cat'));
            const descIn = /** @type {HTMLInputElement} */ (document.getElementById('ss-q-desc'));

            nameIn.value = tab.savedName || (tab.title.startsWith('Query ') ? '' : tab.title);
            catIn.value = tab.category || 'General';
            descIn.value = tab.description || '';
            modal.hidden = false;
            setTimeout(() => nameIn.focus(), 20);
        }

        async deleteSavedQuery(qName, ev) {
            if (ev) ev.stopPropagation();
            try {
                const res = await bridge.call('axlite.deleteQuery', { name: qName });
                this.#savedQueries = res.savedQueries || [];
                this.#logMessage('ok', `Deleted stored query "${qName}".`);
                this.#renderTree();
                this.#renderResultsPane();
            } catch (err) {
                this.#logMessage('err', `Delete query failed: ${err.message}`);
                this.#activeBottomTab = 'messages';
                this.#renderResultsPane();
            }
        }

        toggleTheme() {
            this.#darkMode = !this.#darkMode;
            document.body.classList.toggle('theme-light', !this.#darkMode);
            this.#monaco.editor.setTheme(this.#darkMode ? 'vs-dark' : 'vs');
            this.#persistState();
            this.#renderTopbar();
        }

        #wireAccessModal() {
            const modal = document.getElementById('ss-access-modal');
            if (!modal) return;
            const srcSel = /** @type {HTMLSelectElement} */ (document.getElementById('ss-acc-src'));
            const dstSq = /** @type {HTMLInputElement} */ (document.getElementById('ss-acc-dst-sq'));
            const impOv = /** @type {HTMLInputElement} */ (document.getElementById('ss-acc-imp-ov'));
            const srcSq = /** @type {HTMLInputElement} */ (document.getElementById('ss-acc-src-sq'));
            const dstAc = /** @type {HTMLInputElement} */ (document.getElementById('ss-acc-dst-ac'));
            const expOv = /** @type {HTMLInputElement} */ (document.getElementById('ss-acc-exp-ov'));
            const btnClose = document.getElementById('ss-acc-close');
            const btnImp = document.getElementById('ss-acc-do-import');
            const btnExp = document.getElementById('ss-acc-do-export');

            const close = () => { modal.hidden = true; this.#editor.focus(); };
            btnClose.addEventListener('click', close);
            modal.addEventListener('click', (e) => { if (e.target === modal) close(); });

            srcSel.addEventListener('change', () => {
                if (srcSel.value && !dstSq.value.trim()) dstSq.value = srcSel.value;
            });

            btnImp.addEventListener('click', async () => {
                const accessTable = srcSel.value;
                const targetTable = dstSq.value.trim() || accessTable;
                if (!accessTable) return;
                try {
                    const res = await bridge.call('axlite.importAccessTable', {
                        accessTable,
                        targetTable,
                        overwrite: impOv.checked
                    });
                    if (res.init) this.#applyHostState(res.init);
                    this.#logMessage('ok', `Imported Access table "${accessTable}" -> SQLite "${res.targetTable}" (${res.rowsExported} row(s)).`);
                    this.#activeBottomTab = 'messages';
                    close();
                    this.#renderAll();
                } catch (err) {
                    this.#logMessage('err', `Import from Access failed: ${err.message}`);
                    this.#activeBottomTab = 'messages';
                    close();
                    this.#renderResultsPane();
                }
            });

            btnExp.addEventListener('click', async () => {
                const sourceSqlOrTable = srcSq.value.trim();
                const targetAccessTable = dstAc.value.trim();
                if (!sourceSqlOrTable || !targetAccessTable) return;
                try {
                    const res = await bridge.call('axlite.exportToAccessTable', {
                        sourceSqlOrTable,
                        targetAccessTable,
                        overwrite: expOv.checked
                    });
                    this.#logMessage('ok', `Exported SQLite data -> Access table "${res.targetAccessTable}" (${res.rowsImported} row(s)).`);
                    this.#activeBottomTab = 'messages';
                    close();
                    this.#renderResultsPane();
                } catch (err) {
                    this.#logMessage('err', `Export to Access failed: ${err.message}`);
                    this.#activeBottomTab = 'messages';
                    close();
                    this.#renderResultsPane();
                }
            });
        }

        async promptAccessBridgeModal() {
            const modal = document.getElementById('ss-access-modal');
            if (!modal) return;
            const srcSel = /** @type {HTMLSelectElement} */ (document.getElementById('ss-acc-src'));
            const dstSq = /** @type {HTMLInputElement} */ (document.getElementById('ss-acc-dst-sq'));
            const srcSq = /** @type {HTMLInputElement} */ (document.getElementById('ss-acc-src-sq'));
            const dstAc = /** @type {HTMLInputElement} */ (document.getElementById('ss-acc-dst-ac'));

            try {
                const info = await bridge.call('axlite.listAccessTables', {});
                const tbls = info.tables || [];
                srcSel.replaceChildren(
                    ...(tbls.length
                        ? tbls.map((t) => el('option', { value: t.name }, `${t.name}${t.isLinked ? ' (linked)' : ''}${t.rowCount >= 0 ? ` [${t.rowCount}]` : ''}`))
                        : [el('option', { value: '' }, '(No local Access tables found)')])
                );
                dstSq.value = tbls.length ? tbls[0].name : '';
            } catch (err) {
                this.#logMessage('err', `Could not list Access tables: ${err.message}`);
            }

            const activeSql = this.#getSqlToExecute();
            const rs = this.#getActiveResultSet();
            srcSq.value = (rs && rs.editableTable) ? rs.editableTable : (activeSql || '');
            dstAc.value = (rs && rs.editableTable) ? `tbl_${rs.editableTable}` : 'tblAxLiteExport';
            modal.hidden = false;
        }

        #logMessage(kind, text) {
            this.#messages.unshift({
                kind,
                time: new Date().toLocaleTimeString(),
                text
            });
            if (this.#messages.length > 100) this.#messages.length = 100;
        }

        // =====================================================================
        // Rendering
        // =====================================================================

        #renderAll() {
            this.#renderTopbar();
            this.#renderTree();
            this.#renderQueryTabs();
            this.#renderResultsPane();
            this.#renderStatusBar();
        }

        #renderTopbar() {
            const limitSelect = el('select', {
                class: 'ss-select',
                title: 'Maximum SELECT rows fetched into grid',
                on: {
                    change: (e) => {
                        this.#rowLimit = Number(e.target.value);
                        this.#persistState();
                    }
                }
            },
                [200, 1000, 5000, 25000, 0].map((val) => {
                    const opt = el('option', { value: val }, val === 0 ? 'Limit: All' : `Limit: ${val}`);
                    if (val === this.#rowLimit) /** @type {HTMLOptionElement} */ (opt).selected = true;
                    return opt;
                })
            );

            const maintSelect = el('select', {
                class: 'ss-select',
                title: 'SQLite Database Maintenance Tools',
                on: {
                    change: async (e) => {
                        const action = e.target.value;
                        e.target.value = '';
                        if (action === 'attach') await this.attachDatabase();
                        else if (action) await this.runDbMaintenance(action);
                    }
                }
            },
                el('option', { value: '' }, 'DB Tools...'),
                el('option', { value: 'attach' }, 'Attach SQLite DB...'),
                el('option', { value: 'integrity_check' }, 'PRAGMA integrity_check'),
                el('option', { value: 'vacuum' }, 'VACUUM Database'),
                el('option', { value: 'backup' }, 'Online Backup to File...')
            );

            setChildren(this.#topbarEl,
                el('div', { class: 'ss-brand' },
                    el('span', { class: 'ss-brand-dot' }),
                    'AxLite'
                ),
                el('div', { class: 'ss-db-pill', title: this.#dbInfo.dbPath || ':memory:' },
                    this.#dbInfo.dbName || '(No DB)'
                ),
                el('button', { type: 'button', class: 'ss-btn', title: 'Open an existing SQLite database file', on: { click: () => this.openDatabaseDialog('open') } }, 'Open DB...'),
                el('button', { type: 'button', class: 'ss-btn', title: 'Create a new SQLite database file', on: { click: () => this.openDatabaseDialog('create') } }, 'New DB...'),
                el('button', { type: 'button', class: 'ss-btn', title: 'Open an isolated in-memory SQLite database', on: { click: () => this.openInMemoryDb() } }, ':memory:'),
                el('span', { class: 'ss-spacer' }),
                el('button', {
                    type: 'button',
                    class: 'ss-btn ss-btn-primary',
                    disabled: this.#busy,
                    title: 'Execute highlighted selection or active tab (Ctrl+Enter / F5)',
                    on: { click: () => this.runActiveSql() }
                }, this.#busy ? 'Running...' : '▶ Run SQL'),
                this.#busy ? el('button', {
                    type: 'button',
                    class: 'ss-btn ss-btn-danger',
                    title: 'Interrupt active SQLite query (sqlite3_interrupt)',
                    on: { click: () => this.cancelActiveSql() }
                }, '■ Stop') : null,
                el('button', {
                    type: 'button',
                    class: 'ss-btn',
                    disabled: this.#busy,
                    title: 'Run EXPLAIN QUERY PLAN with Index Advisor on current SQL',
                    on: { click: () => this.explainActiveSql() }
                }, 'Explain'),
                el('button', {
                    type: 'button',
                    class: 'ss-btn',
                    title: 'Import / Export tables between Access DAO and SQLite',
                    on: { click: () => this.promptAccessBridgeModal() }
                }, 'Access ↔'),
                el('button', {
                    type: 'button',
                    class: 'ss-btn',
                    title: 'Save current SQL into Stored Queries (Ctrl+S)',
                    on: { click: () => this.promptSaveQuery() }
                }, 'Save'),
                limitSelect,
                maintSelect,
                el('button', { type: 'button', class: 'ss-btn', title: 'Refresh tables, views, and stored queries', on: { click: () => this.refreshSchema() } }, '↻'),
                el('button', { type: 'button', class: 'ss-btn', title: 'Open Chromium DevTools (F12)', on: { click: () => this.openDevTools() } }, '⚙'),
                el('button', { type: 'button', class: 'ss-btn', title: 'Toggle Dark / Light Editor Theme', on: { click: () => this.toggleTheme() } }, this.#darkMode ? '☀' : '☾')
            );
        }

        #matchesFilter(name, childrenNames = []) {
            if (!this.#treeFilter) return true;
            if (String(name).toLowerCase().includes(this.#treeFilter)) return true;
            return childrenNames.some((c) => String(c).toLowerCase().includes(this.#treeFilter));
        }

        #renderTree() {
            const nodes = [];

            // 1. Stored Queries
            const visibleQueries = (this.#savedQueries || []).filter((q) =>
                this.#matchesFilter(q.name, [q.category || '', q.description || '', q.sql || ''])
            );
            nodes.push(el('div', { class: 'ss-sec-hdr' },
                el('span', {}, 'Stored Queries'),
                el('span', { class: 'ss-sec-count' }, String(visibleQueries.length))
            ));
            if (visibleQueries.length === 0) {
                nodes.push(el('div', { class: 'ss-node-row', style: { cursor: 'default', color: 'var(--text-muted)' } },
                    'No stored queries (Ctrl+S to save)'
                ));
            } else {
                for (const q of visibleQueries) {
                    nodes.push(el('div', {
                        class: 'ss-node-row',
                        title: `${q.category ? '[' + q.category + '] ' : ''}${q.description || q.sql}`,
                        on: {
                            click: () => this.openSqlInNewTab(q.name, q.sql, {
                                savedName: q.name,
                                category: q.category,
                                description: q.description
                            })
                        }
                    },
                        el('span', { class: 'ss-node-caret' }, '★'),
                        el('span', { class: 'ss-node-name' }, q.name),
                        el('span', { class: 'ss-node-actions' },
                            el('button', {
                                type: 'button',
                                class: 'ss-mini-btn',
                                title: 'Open & Execute Stored Query',
                                on: {
                                    click: (ev) => {
                                        ev.stopPropagation();
                                        this.openSqlInNewTab(q.name, q.sql, {
                                            savedName: q.name,
                                            category: q.category,
                                            description: q.description
                                        });
                                        this.runActiveSql(q.sql);
                                    }
                                }
                            }, 'Run'),
                            el('button', {
                                type: 'button',
                                class: 'ss-mini-btn',
                                title: 'Delete Stored Query',
                                on: { click: (ev) => this.deleteSavedQuery(q.name, ev) }
                            }, '×')
                        )
                    ));
                }
            }

            // 2. Tables & Columns
            const visibleTables = (this.#schema.tables || []).filter((t) =>
                this.#matchesFilter(t.name, (t.columns || []).map((c) => c.name))
            );
            nodes.push(el('div', { class: 'ss-sec-hdr', style: { marginTop: '8px' } },
                el('span', {}, 'Tables'),
                el('span', { class: 'ss-sec-count' }, String(visibleTables.length))
            ));

            for (const tbl of visibleTables) {
                const key = `tbl:${tbl.name}`;
                const expanded = this.#expandedNodes.has(key) || Boolean(this.#treeFilter);
                const fkCols = new Set((tbl.foreignKeys || []).map((fk) => String(fk.from).toLowerCase()));

                nodes.push(el('div', {
                    class: 'ss-node-row',
                    on: {
                        click: () => {
                            if (this.#expandedNodes.has(key)) this.#expandedNodes.delete(key);
                            else this.#expandedNodes.add(key);
                            this.#renderTree();
                        }
                    }
                },
                    el('span', { class: 'ss-node-caret' }, expanded ? '▾' : '▸'),
                    el('span', { class: 'ss-node-name', title: tbl.name }, tbl.name),
                    tbl.strict ? el('span', { class: 'ss-badge ss-badge-nn' }, 'STRICT') : null,
                    el('span', { class: 'ss-node-meta' }, `${tbl.rowCount ?? 0}`),
                    el('span', { class: 'ss-node-actions' },
                        el('button', {
                            type: 'button',
                            class: 'ss-mini-btn',
                            title: 'Browse Top 200 Rows',
                            on: {
                                click: (ev) => {
                                    ev.stopPropagation();
                                    const sql = `SELECT * FROM ${quoteIdent(tbl.name)} LIMIT 200;`;
                                    this.openSqlInNewTab(tbl.name, sql);
                                    this.runActiveSql(sql);
                                }
                            }
                        }, 'Rows'),
                        el('button', {
                            type: 'button',
                            class: 'ss-mini-btn',
                            title: 'Generate INSERT template',
                            on: {
                                click: (ev) => {
                                    ev.stopPropagation();
                                    const editableCols = (tbl.columns || []).filter((c) => !c.pk);
                                    const colsList = (editableCols.length ? editableCols : (tbl.columns || [])).map((c) => quoteIdent(c.name));
                                    const valsList = colsList.map((c) => `/* ${c} */ NULL`);
                                    const sql = `INSERT INTO ${quoteIdent(tbl.name)} (\n    ${colsList.join(',\n    ')}\n) VALUES (\n    ${valsList.join(',\n    ')}\n);\n`;
                                    this.openSqlInNewTab(`Insert_${tbl.name}`, sql);
                                }
                            }
                        }, 'Ins'),
                        el('button', {
                            type: 'button',
                            class: 'ss-mini-btn',
                            title: 'Inspect CREATE TABLE DDL',
                            on: {
                                click: (ev) => {
                                    ev.stopPropagation();
                                    const idxDdl = (tbl.indexes || []).filter((ix) => ix.sql).map((ix) => `${ix.sql};`).join('\n');
                                    const ddl = `-- Table DDL: ${tbl.name}\n${tbl.sql};\n${idxDdl ? '\n-- Indexes:\n' + idxDdl + '\n' : ''}`;
                                    this.openSqlInNewTab(`DDL_${tbl.name}`, ddl);
                                }
                            }
                        }, 'DDL')
                    )
                ));

                if (expanded) {
                    const colItems = (tbl.columns || []).map((col) => {
                        const isFk = fkCols.has(String(col.name).toLowerCase());
                        return el('div', {
                            class: 'ss-col-item',
                            title: `Click to insert ${col.name} into SQL editor`,
                            on: { click: () => this.#insertAtCursor(quoteIdent(col.name)) }
                        },
                            el('span', {}, col.name),
                            col.pk ? el('span', { class: 'ss-badge ss-badge-pk' }, 'PK') : null,
                            isFk ? el('span', { class: 'ss-badge ss-badge-fk' }, 'FK') : null,
                            col.notnull && !col.pk ? el('span', { class: 'ss-badge ss-badge-nn' }, 'NN') : null,
                            el('span', { class: 'ss-col-type' }, col.type || 'ANY')
                        );
                    });

                    for (const ix of tbl.indexes || []) {
                        colItems.push(el('div', {
                            class: 'ss-col-item',
                            style: { color: 'var(--text-secondary)' },
                            title: `Index: ${ix.name} (${ix.columns || ''})`
                        },
                            el('span', {}, `⌗ ${ix.name}`),
                            ix.unique ? el('span', { class: 'ss-badge ss-badge-nn' }, 'UQ') : null,
                            el('span', { class: 'ss-col-type' }, ix.columns || '')
                        ));
                    }

                    nodes.push(el('div', { class: 'ss-col-list' }, colItems));
                }
            }

            // 3. Views
            const visibleViews = (this.#schema.views || []).filter((v) =>
                this.#matchesFilter(v.name, (v.columns || []).map((c) => c.name))
            );
            nodes.push(el('div', { class: 'ss-sec-hdr', style: { marginTop: '8px' } },
                el('span', {}, 'Views'),
                el('span', { class: 'ss-sec-count' }, String(visibleViews.length))
            ));
            for (const vw of visibleViews) {
                const key = `vw:${vw.name}`;
                const expanded = this.#expandedNodes.has(key);
                nodes.push(el('div', {
                    class: 'ss-node-row',
                    on: {
                        click: () => {
                            if (this.#expandedNodes.has(key)) this.#expandedNodes.delete(key);
                            else this.#expandedNodes.add(key);
                            this.#renderTree();
                        }
                    }
                },
                    el('span', { class: 'ss-node-caret' }, expanded ? '▾' : '▸'),
                    el('span', { class: 'ss-node-name' }, vw.name),
                    el('span', { class: 'ss-node-actions' },
                        el('button', {
                            type: 'button',
                            class: 'ss-mini-btn',
                            on: {
                                click: (ev) => {
                                    ev.stopPropagation();
                                    const sql = `SELECT * FROM ${quoteIdent(vw.name)} LIMIT 200;`;
                                    this.openSqlInNewTab(vw.name, sql);
                                    this.runActiveSql(sql);
                                }
                            }
                        }, 'Rows'),
                        el('button', {
                            type: 'button',
                            class: 'ss-mini-btn',
                            on: {
                                click: (ev) => {
                                    ev.stopPropagation();
                                    this.openSqlInNewTab(`View_${vw.name}`, `${vw.sql};\n`);
                                }
                            }
                        }, 'DDL')
                    )
                ));
                if (expanded) {
                    nodes.push(el('div', { class: 'ss-col-list' },
                        (vw.columns || []).map((col) => el('div', {
                            class: 'ss-col-item',
                            on: { click: () => this.#insertAtCursor(quoteIdent(col.name)) }
                        },
                            el('span', {}, col.name),
                            el('span', { class: 'ss-col-type' }, col.type || '')
                        ))
                    ));
                }
            }

            // 4. Triggers (if any)
            const visibleTriggers = (this.#schema.triggers || []).filter((tr) => this.#matchesFilter(tr.name, [tr.tbl_name]));
            if (visibleTriggers.length > 0) {
                nodes.push(el('div', { class: 'ss-sec-hdr', style: { marginTop: '8px' } },
                    el('span', {}, 'Triggers'),
                    el('span', { class: 'ss-sec-count' }, String(visibleTriggers.length))
                ));
                for (const tr of visibleTriggers) {
                    nodes.push(el('div', {
                        class: 'ss-node-row',
                        on: { click: () => this.openSqlInNewTab(`Trigger_${tr.name}`, `${tr.sql};\n`) }
                    },
                        el('span', { class: 'ss-node-caret' }, '⚡'),
                        el('span', { class: 'ss-node-name' }, tr.name),
                        el('span', { class: 'ss-node-meta' }, tr.tbl_name)
                    ));
                }
            }

            // 5. Attached Databases (if any beyond main/temp)
            const extraDbs = (this.#schema.attachedDbs || []).filter((d) =>
                d.name && d.name.toLowerCase() !== 'main' && d.name.toLowerCase() !== 'temp'
            );
            if (extraDbs.length > 0) {
                nodes.push(el('div', { class: 'ss-sec-hdr', style: { marginTop: '8px' } },
                    el('span', {}, 'Attached DBs'),
                    el('span', { class: 'ss-sec-count' }, String(extraDbs.length))
                ));
                for (const adb of extraDbs) {
                    nodes.push(el('div', {
                        class: 'ss-node-row',
                        title: adb.file || adb.name,
                        on: {
                            click: () => {
                                const sql = `SELECT name, type FROM ${quoteIdent(adb.name)}.sqlite_master ORDER BY type, name;`;
                                this.openSqlInNewTab(`DB_${adb.name}`, sql);
                                this.runActiveSql(sql);
                            }
                        }
                    },
                        el('span', { class: 'ss-node-caret' }, '⛁'),
                        el('span', { class: 'ss-node-name' }, adb.name),
                        el('span', { class: 'ss-node-actions' },
                            el('button', {
                                type: 'button',
                                class: 'ss-mini-btn',
                                title: `DETACH DATABASE ${adb.name}`,
                                on: { click: (ev) => this.detachDatabase(adb.name, ev) }
                            }, 'Detach')
                        )
                    ));
                }
            }

            this.#treeEl.replaceChildren(...nodes);
        }

        #renderQueryTabs() {
            const tabButtons = this.#tabs.map((t) => {
                const dirty = t.model.getAlternativeVersionId() !== t.savedAltVer;
                return el('div', {
                    class: `ss-qtab${t.id === this.#activeTabId ? ' active' : ''}`,
                    on: { click: () => this.#switchTab(t.id) }
                },
                    el('span', {}, `${t.title}${dirty ? ' ●' : ''}`),
                    el('span', {
                        class: 'ss-qtab-close',
                        title: 'Close tab',
                        on: { click: (ev) => this.#closeTab(t.id, ev) }
                    }, '×')
                );
            });

            tabButtons.push(el('button', {
                type: 'button',
                class: 'ss-btn',
                style: { height: '24px', marginLeft: '4px', padding: '0 8px' },
                title: 'Open new SQL editor tab',
                on: { click: () => this.#createTab(`Query ${this.#tabSeq + 1}`, '') }
            }, '+'));

            this.#queryTabsEl.replaceChildren(...tabButtons);
        }

        #getSortedRows() {
            const rs = this.#getActiveResultSet();
            if (!rs || !rs.rows) return [];
            const rows = [...rs.rows];
            const idx = this.#sortColIdx;
            if (idx < 0) return rows;
            const dir = this.#sortAsc ? 1 : -1;
            rows.sort((a, b) => {
                const va = a[idx];
                const vb = b[idx];
                if (va === vb) return 0;
                if (va === null || va === undefined) return 1;
                if (vb === null || vb === undefined) return -1;
                if (typeof va === 'number' && typeof vb === 'number') return (va - vb) * dir;
                return String(va).localeCompare(String(vb), undefined, { numeric: true }) * dir;
            });
            return rows;
        }

        #renderResultsPane() {
            if (this.#virtualScrollCleanup) {
                this.#virtualScrollCleanup();
                this.#virtualScrollCleanup = null;
            }

            const activeRs = this.#getActiveResultSet();
            const hasRows = Boolean(activeRs && activeRs.columns && activeRs.columns.length);
            const resSummary = hasRows
                ? `${activeRs.rowCount} row(s)${activeRs.truncated ? ' (truncated at limit)' : ''} · ${Number(activeRs.elapsedMs ?? this.#lastResult?.totalElapsedMs ?? 0).toFixed(2)} ms`
                : '';

            setChildren(this.#resBarEl,
                el('button', {
                    type: 'button',
                    class: `ss-rtab${this.#activeBottomTab === 'results' ? ' active' : ''}`,
                    on: { click: () => { this.#activeBottomTab = 'results'; this.#renderResultsPane(); } }
                }, `Results${hasRows ? ` (${activeRs.rowCount})` : ''}`),
                el('button', {
                    type: 'button',
                    class: `ss-rtab${this.#activeBottomTab === 'messages' ? ' active' : ''}`,
                    on: { click: () => { this.#activeBottomTab = 'messages'; this.#renderResultsPane(); } }
                }, `Messages (${this.#messages.length})`),
                el('button', {
                    type: 'button',
                    class: `ss-rtab${this.#activeBottomTab === 'plan' ? ' active' : ''}`,
                    on: { click: () => { this.#activeBottomTab = 'plan'; this.#renderResultsPane(); } }
                }, `Query Plan${this.#planSuggestions.length ? ` ⚠` : ''}`),
                el('button', {
                    type: 'button',
                    class: `ss-rtab${this.#activeBottomTab === 'erd' ? ' active' : ''}`,
                    on: { click: () => { this.#activeBottomTab = 'erd'; this.#renderResultsPane(); } }
                }, `ERD (${(this.#schema.tables || []).length})`),
                el('button', {
                    type: 'button',
                    class: `ss-rtab${this.#activeBottomTab === 'history' ? ' active' : ''}`,
                    on: { click: () => { this.#activeBottomTab = 'history'; this.#renderResultsPane(); } }
                }, `History (${this.#history.length})`),
                el('span', { class: 'ss-spacer' }),
                resSummary ? el('span', { class: 'ss-res-meta' }, resSummary) : null,
                hasRows ? el('button', { type: 'button', class: 'ss-btn', on: { click: () => this.exportResultsCsv() } }, 'Export CSV...') : null,
                hasRows ? el('button', { type: 'button', class: 'ss-btn', on: { click: () => this.copyResultsJson() } }, 'Copy JSON') : null
            );

            // Multi-result subtabs + Inline Grid Edit bar
            const showMultiRs = this.#activeBottomTab === 'results' && this.#resultSets.length > 1;
            const isEditable = Boolean(this.#activeBottomTab === 'results' && hasRows && activeRs.editableTable && (activeRs.pkColumns || []).length > 0);
            if (showMultiRs || isEditable) {
                const subItems = [];
                if (showMultiRs) {
                    this.#resultSets.forEach((rs, idx) => {
                        subItems.push(el('button', {
                            type: 'button',
                            class: `ss-subtab-btn${idx === this.#activeResultSetIdx ? ' active' : ''}`,
                            title: rs.sqlPreview || `Result Set ${idx + 1}`,
                            on: {
                                click: () => {
                                    this.#activeResultSetIdx = idx;
                                    this.#sortColIdx = -1;
                                    this.#clearGridEdits();
                                    this.#renderResultsPane();
                                }
                            }
                        }, `Result ${idx + 1} (${rs.rowCount})`));
                    });
                }
                if (isEditable) {
                    const pending = this.#pendingEditCount();
                    subItems.push(el('span', { class: 'ss-edit-pill', title: 'Double-click any cell to edit inline' }, `Editable: ${activeRs.editableTable}`));
                    subItems.push(el('button', { type: 'button', class: 'ss-btn', style: { height: '24px', padding: '0 8px' }, on: { click: () => this.#addGridRow() } }, '+ Add Row'));
                    subItems.push(el('button', {
                        type: 'button',
                        class: 'ss-btn ss-btn-danger',
                        style: { height: '24px', padding: '0 8px' },
                        disabled: this.#selectedRowIdx < 0,
                        title: 'Click a row to select it, then click to mark/unmark for deletion',
                        on: { click: () => this.#toggleDeleteSelectedRow() }
                    }, 'Delete Row'));
                    if (pending > 0) {
                        subItems.push(el('button', { type: 'button', class: 'ss-btn', style: { height: '24px', padding: '0 8px' }, on: { click: () => this.#previewGridEditsSql() } }, 'Preview SQL'));
                        subItems.push(el('button', { type: 'button', class: 'ss-btn ss-btn-primary', style: { height: '24px', padding: '0 8px' }, on: { click: () => this.#commitGridEdits() } }, `Commit (${pending})`));
                        subItems.push(el('button', { type: 'button', class: 'ss-btn', style: { height: '24px', padding: '0 8px' }, on: { click: () => { this.#clearGridEdits(); this.#renderResultsPane(); } } }, 'Discard'));
                    }
                }
                this.#resSubBarEl.hidden = false;
                setChildren(this.#resSubBarEl, ...subItems);
            } else {
                this.#resSubBarEl.hidden = true;
                this.#resSubBarEl.replaceChildren();
            }

            if (this.#activeBottomTab === 'results') {
                if (!hasRows) {
                    this.#resBodyEl.replaceChildren(el('div', { class: 'ss-empty' },
                        'Run a SELECT, PRAGMA, EXPLAIN, or RETURNING query (Ctrl+Enter / F5) to view results here.'
                    ));
                    return;
                }
                this.#renderResultGrid(activeRs, isEditable);
            } else if (this.#activeBottomTab === 'messages') {
                if (!this.#messages.length) {
                    this.#resBodyEl.replaceChildren(el('div', { class: 'ss-empty' }, 'No execution messages yet.'));
                    return;
                }
                this.#resBodyEl.replaceChildren(el('div', { class: 'ss-msg-list' },
                    this.#messages.map((m) => el('div', {
                        class: `ss-msg-card ${m.kind === 'err' ? 'err' : 'ok'}`,
                        style: { whiteSpace: 'pre-wrap' }
                    }, `[${m.time}] ${m.text}`))
                ));
            } else if (this.#activeBottomTab === 'plan') {
                if (!this.#planNodes.length) {
                    this.#resBodyEl.replaceChildren(el('div', { class: 'ss-empty' },
                        'Click "Explain" in the toolbar to inspect SQLite\'s EXPLAIN QUERY PLAN tree and Index Advisor.'
                    ));
                    return;
                }
                this.#resBodyEl.replaceChildren(el('div', { class: 'ss-msg-list' },
                    this.#planNodes.map((n) => el('div', {
                        class: `ss-msg-card${n.isFullScan ? ' ss-plan-warn' : ''}`
                    },
                        el('div', {}, `${n.isFullScan ? '⚠ FULL SCAN · ' : ''}[id=${n.id}, parent=${n.parent}]  ${n.detail}`),
                        n.suggestion ? el('div', { class: 'ss-plan-hint' },
                            el('span', {}, n.suggestion),
                            el('button', {
                                type: 'button',
                                class: 'ss-mini-btn',
                                on: {
                                    click: () => {
                                        const idxIdx = n.suggestion.indexOf('CREATE INDEX');
                                        const ddl = idxIdx >= 0 ? n.suggestion.slice(idxIdx) : n.suggestion;
                                        this.openSqlInNewTab('IndexHint', `-- Suggested index from EXPLAIN QUERY PLAN\n${ddl}\n`);
                                    }
                                }
                            }, 'Open Hint')
                        ) : null
                    ))
                ));
            } else if (this.#activeBottomTab === 'erd') {
                this.#renderErdDiagram();
            } else if (this.#activeBottomTab === 'history') {
                if (!this.#history.length) {
                    this.#resBodyEl.replaceChildren(el('div', { class: 'ss-empty' }, 'No SQL statements executed in this session yet.'));
                    return;
                }
                this.#resBodyEl.replaceChildren(el('div', { class: 'ss-msg-list' },
                    this.#history.map((hItem, idx) => el('div', {
                        class: `ss-msg-card ${hItem.ok ? 'ok' : 'err'}`,
                        style: { cursor: 'pointer' },
                        title: 'Click to open this SQL statement in a new editor tab',
                        on: { click: () => this.openSqlInNewTab(`History_${idx + 1}`, hItem.sql) }
                    },
                        `[${hItem.time}] ${hItem.summary}${hItem.elapsedMs ? ` (${Number(hItem.elapsedMs).toFixed(2)} ms)` : ''}\n${hItem.sql}`
                    ))
                ));
            }
        }

        #renderResultGrid(activeRs, isEditable) {
            const cols = activeRs.columns;
            const rows = this.#getSortedRows();
            const pkSet = new Set((activeRs.pkColumns || []).map((p) => String(p).toLowerCase()));

            const thead = el('thead', {}, el('tr', {},
                el('th', { class: 'ss-row-num' }, '#'),
                cols.map((col, idx) => {
                    const arrow = this.#sortColIdx === idx ? (this.#sortAsc ? ' ▲' : ' ▼') : '';
                    return el('th', {
                        title: 'Click to sort column',
                        on: {
                            click: () => {
                                if (this.#sortColIdx === idx) this.#sortAsc = !this.#sortAsc;
                                else { this.#sortColIdx = idx; this.#sortAsc = true; }
                                this.#renderResultsPane();
                            }
                        }
                    },
                        `${col.name}${arrow}`,
                        col.declType ? el('span', { class: 'ss-th-type' }, col.declType) : null
                    );
                })
            ));

            const buildDataRow = (r, rIdx) => {
                const rowKey = isEditable ? this.#makeRowPkKey(activeRs, r) : String(rIdx);
                const pendingMap = isEditable ? (this.#gridUpdates.get(rowKey) || null) : null;
                const isDeleted = isEditable && this.#gridDeletes.has(rowKey);
                const rowClass = `${isDeleted ? 'ss-row-deleted' : ''}${this.#selectedRowIdx === rIdx ? ' ss-row-selected' : ''}`.trim();

                return el('tr', {
                    class: rowClass,
                    on: {
                        click: () => {
                            if (isEditable && this.#selectedRowIdx !== rIdx) {
                                this.#selectedRowIdx = rIdx;
                                this.#renderResultsPane();
                            }
                        }
                    }
                },
                    el('td', { class: 'ss-row-num' }, String(rIdx + 1)),
                    cols.map((col, cIdx) => {
                        const hasDirty = pendingMap && Object.prototype.hasOwnProperty.call(pendingMap, col.name);
                        const val = hasDirty ? pendingMap[col.name] : r[cIdx];
                        const canEditCell = isEditable && !isDeleted && !pkSet.has(String(col.name).toLowerCase());
                        const cls = [
                            typeof val === 'number' ? 'ss-num' : '',
                            canEditCell ? 'ss-cell-editable' : '',
                            hasDirty ? 'ss-cell-dirty' : ''
                        ].filter(Boolean).join(' ');

                        const td = el('td', {
                            class: cls,
                            title: canEditCell ? 'Double-click to edit cell' : (val !== null && val !== undefined && String(val).length > 60 ? String(val) : ''),
                            on: canEditCell ? {
                                dblclick: (ev) => {
                                    ev.stopPropagation();
                                    this.#beginInlineCellEdit(td, val, (parsedVal) => {
                                        const map = this.#gridUpdates.get(rowKey) || {};
                                        if (parsedVal === r[cIdx]) delete map[col.name];
                                        else map[col.name] = parsedVal;
                                        if (Object.keys(map).length === 0) this.#gridUpdates.delete(rowKey);
                                        else this.#gridUpdates.set(rowKey, map);
                                        this.#renderResultsPane();
                                    });
                                }
                            } : {}
                        },
                            (val === null || val === undefined)
                                ? el('span', { class: 'ss-null' }, 'NULL')
                                : String(val)
                        );
                        return td;
                    })
                );
            };

            const buildNewRow = (newObj, nIdx) => el('tr', { class: 'ss-row-new' },
                el('td', { class: 'ss-row-num', title: 'New row pending commit' }, `+${nIdx + 1}`),
                cols.map((col) => {
                    const val = newObj[col.name];
                    const td = el('td', {
                        class: 'ss-cell-editable',
                        title: 'Double-click to set value for new row',
                        on: {
                            dblclick: (ev) => {
                                ev.stopPropagation();
                                this.#beginInlineCellEdit(td, val, (parsedVal) => {
                                    newObj[col.name] = parsedVal;
                                    this.#renderResultsPane();
                                });
                            }
                        }
                    },
                        (val === null || val === undefined)
                            ? el('span', { class: 'ss-null' }, 'NULL')
                            : String(val)
                    );
                    return td;
                })
            );

            // Virtualized windowed rendering for large grids (> 400 rows)
            const VIRTUAL_THRESHOLD = 400;
            const ROW_HEIGHT = 27;
            if (rows.length <= VIRTUAL_THRESHOLD) {
                const tbody = el('tbody', {},
                    ...this.#gridInserts.map((nObj, nIdx) => buildNewRow(nObj, nIdx)),
                    ...rows.map((r, rIdx) => buildDataRow(r, rIdx))
                );
                this.#resBodyEl.replaceChildren(el('table', { class: 'ss-grid' }, thead, tbody));
                return;
            }

            const tbody = el('tbody');
            const table = el('table', { class: 'ss-grid' }, thead, tbody);
            this.#resBodyEl.replaceChildren(table);

            const renderWindow = () => {
                const scrollTop = this.#resBodyEl.scrollTop;
                const viewH = this.#resBodyEl.clientHeight || 320;
                const start = Math.max(0, Math.floor(scrollTop / ROW_HEIGHT) - 15);
                const visible = Math.ceil(viewH / ROW_HEIGHT) + 30;
                const end = Math.min(rows.length, start + visible);

                const frag = [];
                if (start === 0) {
                    this.#gridInserts.forEach((nObj, nIdx) => frag.push(buildNewRow(nObj, nIdx)));
                }
                if (start > 0) {
                    frag.push(el('tr', { style: { height: `${start * ROW_HEIGHT}px` } },
                        el('td', { colspan: String(cols.length + 1), style: { padding: '0', border: 'none' } })
                    ));
                }
                for (let i = start; i < end; i++) {
                    frag.push(buildDataRow(rows[i], i));
                }
                if (end < rows.length) {
                    frag.push(el('tr', { style: { height: `${(rows.length - end) * ROW_HEIGHT}px` } },
                        el('td', { colspan: String(cols.length + 1), style: { padding: '0', border: 'none' } })
                    ));
                }
                tbody.replaceChildren(...frag);
            };

            renderWindow();
            const onScroll = () => renderWindow();
            this.#resBodyEl.addEventListener('scroll', onScroll);
            this.#virtualScrollCleanup = () => this.#resBodyEl.removeEventListener('scroll', onScroll);
        }

        #beginInlineCellEdit(td, currentVal, onCommit) {
            const input = /** @type {HTMLInputElement} */ (el('input', {
                class: 'ss-cell-input',
                type: 'text',
                value: (currentVal === null || currentVal === undefined) ? '' : String(currentVal)
            }));
            let done = false;
            const finish = (save) => {
                if (done) return;
                done = true;
                if (!save) {
                    this.#renderResultsPane();
                    return;
                }
                const raw = input.value;
                let parsed = raw;
                if (raw.toUpperCase() === 'NULL') {
                    parsed = null;
                } else if (typeof currentVal === 'number' && raw.trim() !== '' && !Number.isNaN(Number(raw))) {
                    parsed = Number(raw);
                }
                onCommit(parsed);
            };
            input.addEventListener('keydown', (ev) => {
                if (ev.key === 'Enter') { ev.preventDefault(); finish(true); }
                else if (ev.key === 'Escape') { ev.preventDefault(); finish(false); }
            });
            input.addEventListener('blur', () => finish(true));
            td.replaceChildren(input);
            input.focus();
            input.select();
        }

        #renderErdDiagram() {
            const tables = (this.#schema.tables || []).filter((t) => !String(t.name).startsWith('_axlite_'));
            if (!tables.length) {
                this.#resBodyEl.replaceChildren(el('div', { class: 'ss-empty' }, 'No tables in database to diagram.'));
                return;
            }
            const SVG_NS = 'http://www.w3.org/2000/svg';
            const svgEl = (tag, attrs = {}, text = '') => {
                const n = document.createElementNS(SVG_NS, tag);
                for (const [k, v] of Object.entries(attrs)) n.setAttribute(k, String(v));
                if (text) n.textContent = text;
                return n;
            };

            const boxW = 230;
            const rowH = 20;
            const hdrH = 28;
            const gapX = 64;
            const gapY = 40;
            const perRow = Math.max(2, Math.min(4, Math.ceil(Math.sqrt(tables.length))));

            const layout = new Map();
            let maxW = 600;
            let curY = 24;
            let rowMaxH = 0;

            tables.forEach((tbl, idx) => {
                const colIdx = idx % perRow;
                if (colIdx === 0 && idx > 0) {
                    curY += rowMaxH + gapY;
                    rowMaxH = 0;
                }
                const x = 24 + colIdx * (boxW + gapX);
                const cols = tbl.columns || [];
                const h = hdrH + Math.max(1, cols.length) * rowH + 10;
                layout.set(tbl.name.toLowerCase(), { tbl, x, y: curY, w: boxW, h });
                rowMaxH = Math.max(rowMaxH, h);
                maxW = Math.max(maxW, x + boxW + 40);
            });
            const totalH = Math.max(280, curY + rowMaxH + 40);

            const svg = svgEl('svg', { class: 'ss-erd-svg', width: maxW, height: totalH, viewBox: `0 0 ${maxW} ${totalH}` });
            const defs = svgEl('defs');
            const marker = svgEl('marker', { id: 'erd-arrow', viewBox: '0 0 10 10', refX: 9, refY: 5, markerWidth: 7, markerHeight: 7, orient: 'auto-start-reverse' });
            marker.appendChild(svgEl('path', { d: 'M 0 1 L 10 5 L 0 9 z', fill: '#38bdf8' }));
            defs.appendChild(marker);
            svg.appendChild(defs);

            // Draw FK edges first
            for (const item of layout.values()) {
                for (const fk of item.tbl.foreignKeys || []) {
                    const target = layout.get(String(fk.table || '').toLowerCase());
                    if (!target) continue;
                    const x1 = item.x + item.w;
                    const y1 = item.y + hdrH + 14;
                    const x2 = target.x;
                    const y2 = target.y + hdrH + 14;
                    const mx = (x1 + x2) / 2;
                    svg.appendChild(svgEl('path', {
                        d: `M ${x1} ${y1} C ${mx} ${y1}, ${mx} ${y2}, ${x2} ${y2}`,
                        fill: 'none',
                        stroke: '#38bdf8',
                        'stroke-width': 1.8,
                        'marker-end': 'url(#erd-arrow)'
                    }));
                }
            }

            // Draw table boxes
            for (const item of layout.values()) {
                const g = svgEl('g', { style: 'cursor:pointer' });
                g.addEventListener('click', () => {
                    const sql = `SELECT * FROM ${quoteIdent(item.tbl.name)} LIMIT 200;`;
                    this.openSqlInNewTab(item.tbl.name, sql);
                    this.runActiveSql(sql);
                });
                g.appendChild(svgEl('rect', {
                    x: item.x, y: item.y, width: item.w, height: item.h, rx: 6,
                    fill: 'var(--bg-panel)', stroke: 'var(--border-color)', 'stroke-width': 1.2
                }));
                g.appendChild(svgEl('rect', {
                    x: item.x, y: item.y, width: item.w, height: hdrH, rx: 6,
                    fill: 'rgba(56, 189, 248, 0.16)'
                }));
                g.appendChild(svgEl('text', {
                    x: item.x + 10, y: item.y + 18,
                    fill: 'var(--text-primary)', 'font-size': 12.5, 'font-weight': '700'
                }, `${item.tbl.name} (${item.tbl.rowCount ?? 0})`));

                const fkCols = new Set((item.tbl.foreignKeys || []).map((fk) => String(fk.from).toLowerCase()));
                (item.tbl.columns || []).forEach((col, cIdx) => {
                    const cy = item.y + hdrH + 16 + cIdx * rowH;
                    const tag = col.pk ? 'PK ' : (fkCols.has(String(col.name).toLowerCase()) ? 'FK ' : '');
                    g.appendChild(svgEl('text', {
                        x: item.x + 10, y: cy,
                        fill: col.pk ? '#f59e0b' : (tag === 'FK ' ? '#38bdf8' : 'var(--text-primary)'),
                        'font-size': 11.5, 'font-family': 'Consolas, monospace'
                    }, `${tag}${col.name}`));
                    g.appendChild(svgEl('text', {
                        x: item.x + item.w - 8, y: cy, 'text-anchor': 'end',
                        fill: 'var(--text-secondary)', 'font-size': 10.5, 'font-family': 'Consolas, monospace'
                    }, col.type || 'ANY'));
                });
                svg.appendChild(g);
            }

            this.#resBodyEl.replaceChildren(el('div', { class: 'ss-erd-wrap' }, svg));
        }

        #renderStatusBar(flashNote = '') {
            const pos = this.#editor ? this.#editor.getPosition() : null;
            setChildren(this.#statusEl,
                el('span', { class: 'ss-status-ok' },
                    this.#dbInfo.engineVersion ? `SQLite ${this.#dbInfo.engineVersion}` : 'Connecting...'
                ),
                this.#dbInfo.journalMode ? el('span', {}, `journal_mode: ${this.#dbInfo.journalMode.toUpperCase()}`) : null,
                el('span', {}, `FK: ${this.#dbInfo.foreignKeys ? 'ON' : 'OFF'}`),
                el('span', {}, `Size: ${formatBytes(this.#dbInfo.fileSizeBytes)}`),
                this.#dbInfo.inTransaction ? el('span', { class: 'ss-status-tx' }, '● TRANSACTION OPEN') : null,
                el('span', { class: 'ss-spacer' }),
                flashNote ? el('span', { class: 'ss-status-ok' }, flashNote) : null,
                pos ? el('span', {}, `Ln ${pos.lineNumber}, Col ${pos.column}`) : null,
                el('span', {}, 'Ctrl+Enter / F5: Run · Ctrl+S: Save Stored Query')
            );
        }
    }

    async function boot() {
        const root = document.getElementById('ss-app');
        try {
            const monaco = await loadMonaco();
            AxLite.app = new AxLiteApp(root, monaco);
        } catch (err) {
            root.replaceChildren(el('div', { class: 'ss-msg-list' },
                el('div', { class: 'ss-msg-card err' }, `Failed to initialize AxLite: ${err.message || err}`)
            ));
        }
    }

    boot();
})(window.AxLite = window.AxLite || {});
