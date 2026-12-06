// @ts-check
/**
 * AxLite — JS <-> Access WebView2 / Edge Bridge
 * Primary transport (AccessWebview):
 *   - Uses native window.chrome.webview.hostObjects.axlite.DispatchJson(json)
 *     for zero-polling, full-UTF16, unlimited-size async RPC calls
 *   - Listens on window.chrome.webview 'message' events for VBA -> JS pushes
 * Legacy fallback (Access Edge Browser Control):
 *   - OutboxTransport + chunked receivePart pattern if hostObjects.axlite is absent
 */
(function (AxLite) {
    'use strict';

    class BridgeError extends Error {
        /** @param {string} code @param {string} message */
        constructor(code, message) {
            super(message);
            this.name = 'BridgeError';
            this.code = code;
        }
    }

    class EventBus {
        #handlers = new Map();

        on(name, handler) {
            if (!this.#handlers.has(name)) this.#handlers.set(name, new Set());
            this.#handlers.get(name).add(handler);
            return () => this.#handlers.get(name)?.delete(handler);
        }

        emit(name, data) {
            for (const fn of this.#handlers.get(name) || []) {
                try { fn(data); } catch (err) { console.error(`Event "${name}" handler error:`, err); }
            }
        }
    }

    class OutboxTransport {
        #items = [];
        #seq = 0;

        send(envelope) {
            this.#items.push({ seq: ++this.#seq, env: envelope });
        }

        peek() {
            return this.#items.length ? encodeURIComponent(JSON.stringify(this.#items)) : '';
        }

        ack(seq) {
            this.#items = this.#items.filter((item) => item.seq > seq);
        }

        get pending() {
            return this.#items.length;
        }
    }

    class WebView2HostTransport {
        #host;
        #onReceive;
        #pendingCount = 0;
        #chain = Promise.resolve();

        /**
         * @param {any} hostProxy
         * @param {(msg: any) => void} onReceive
         */
        constructor(hostProxy, onReceive) {
            this.#host = hostProxy;
            this.#onReceive = onReceive;

            if (typeof hostProxy.onMessage === 'function') {
                hostProxy.onMessage((payload) => {
                    if (payload && typeof payload === 'object') {
                        this.#onReceive(payload);
                    }
                });
            } else {
                const webview = window.chrome && window.chrome.webview;
                if (webview && typeof webview.addEventListener === 'function') {
                    webview.addEventListener('message', (ev) => {
                        try {
                            const payload = (typeof ev.data === 'string') ? JSON.parse(ev.data) : ev.data;
                            if (payload && typeof payload === 'object') {
                                this.#onReceive(payload);
                            }
                        } catch (err) {
                            console.error('WebView2 message parse error:', err);
                        }
                    });
                }
            }
        }

        send(envelope) {
            this.#pendingCount++;
            const rawReq = JSON.stringify(envelope);
            this.#chain = this.#chain
                .then(async () => {
                    const replyJson = await this.#host.DispatchJson(rawReq);
                    const replyObj = (typeof replyJson === 'string') ? JSON.parse(replyJson) : replyJson;
                    this.#onReceive(replyObj);
                })
                .catch((err) => {
                    this.#onReceive({
                        id: envelope.id,
                        ok: false,
                        error: {
                            code: 'BridgeError',
                            message: (err && err.message) ? err.message : String(err || 'WebView2 host call failed.')
                        }
                    });
                })
                .finally(() => {
                    this.#pendingCount = Math.max(0, this.#pendingCount - 1);
                });
        }

        peek() {
            return '';
        }

        ack(_seq) {
            // No-op for direct WebView2 hostObjects RPC
        }

        get pending() {
            return this.#pendingCount;
        }
    }

    class Bridge {
        static TIMEOUT_MS = 45000;

        #transport;
        #events;
        #nextId = 1;
        #pending = new Map();
        #parts = new Map();

        connected = false;
        lastTrace = null;
        transportMode = 'outbox';

        constructor(transport, events, mode = 'outbox') {
            this.#transport = transport;
            this.#events = events;
            this.transportMode = mode;
        }

        /**
         * @param {string} action
         * @param {Record<string, any>} [payload]
         * @param {{ timeoutMs?: number }} [options]
         * @returns {Promise<any>}
         */
        call(action, payload = {}, options = {}) {
            const timeoutMs = options.timeoutMs ?? Bridge.TIMEOUT_MS;
            return new Promise((resolve, reject) => {
                const id = this.#nextId++;
                const timer = setTimeout(() => {
                    this.#pending.delete(id);
                    reject(new BridgeError('Timeout', `No reply from Access VBA host for "${action}".`));
                }, timeoutMs);
                this.#pending.set(id, { resolve, reject, timer, action });
                this.#transport.send({ id, action, payload });
            });
        }

        peek() {
            return this.#transport.peek();
        }

        ack(seq) {
            this.#transport.ack(seq);
        }

        receivePart(key, index, count, text) {
            const k = String(key);
            const parts = this.#parts.get(k) ?? new Array(count);
            parts[index] = text;
            this.#parts.set(k, parts);
            for (let i = 0; i < count; i++) {
                if (parts[i] === undefined) return;
            }
            this.#parts.delete(k);
            this.receive(JSON.parse(parts.join('')));
        }

        receive(message) {
            if (!message || typeof message !== 'object') return;
            if (!this.connected) {
                this.connected = true;
                this.#events.emit('bridge.connected', true);
            }
            if (message.event) {
                this.#events.emit(message.event, message.data);
                return;
            }
            const entry = this.#pending.get(message.id);
            if (!entry) return;
            this.#pending.delete(message.id);
            clearTimeout(entry.timer);
            if (message.ok) {
                entry.resolve(message.data);
            } else {
                const code = (message.error && message.error.code) ? message.error.code : 'SQLiteError';
                const msg = (message.error && message.error.message) ? message.error.message : 'Operation failed.';
                entry.reject(new BridgeError(code, msg));
            }
        }
    }

    // Suppress harmless Monaco ResizeObserver frame deferral notices; display genuine boot errors
    window.addEventListener('error', (e) => {
        if (String(e.message || '').startsWith('ResizeObserver loop')) {
            e.stopImmediatePropagation();
            return;
        }
        if (!AxLite.app) {
            const root = document.getElementById('ss-app');
            if (root) root.textContent = `Boot Error: ${e.message} (${e.filename || ''}:${e.lineno || 0})`;
        }
    });
    window.addEventListener('unhandledrejection', (e) => {
        if (!AxLite.app) {
            const root = document.getElementById('ss-app');
            if (root) root.textContent = `Unhandled Boot Promise: ${e.reason?.message || e.reason}`;
        }
    });

    const events = new EventBus();
    const wv2Host = (/** @type {any} */ (window).axlite?.isAccess
        ? /** @type {any} */ (window).axlite
        : (window.chrome && window.chrome.webview && window.chrome.webview.hostObjects
            ? window.chrome.webview.hostObjects.axlite
            : null));

    let bridge;
    if (wv2Host) {
        const transport = new WebView2HostTransport(wv2Host, (msg) => bridge.receive(msg));
        bridge = new Bridge(transport, events, 'webview2');
    } else {
        const transport = new OutboxTransport();
        bridge = new Bridge(transport, events, 'outbox');
    }

    AxLite.events = events;
    AxLite.bridge = bridge;
    AxLite.BridgeError = BridgeError;
})(window.AxLite = window.AxLite || {});
