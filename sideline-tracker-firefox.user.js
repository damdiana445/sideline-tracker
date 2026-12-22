// ==UserScript==
// @name         Workbench Sideline Reason Tracker (Firefox)
// @namespace    https://workbench.cors.amazon.dev/
// @version      7.3.7-ff1
// @author       Diana Damian (damdiana)
// @description  Intercepts sideline button, forces reason selection, logs to SharePoint via a hidden background tab.
// @match        https://workbench.cors.amazon.dev/*
// @match        https://amazoneur.sharepoint.com/sites/SidelineReasons*
// @updateURL    https://gist.githubusercontent.com/damdiana445/325a9e7009c44d54481e8f32acbfa7b9/raw/sideline-tracker-firefox.user.js
// @downloadURL  https://gist.githubusercontent.com/damdiana445/325a9e7009c44d54481e8f32acbfa7b9/raw/sideline-tracker-firefox.user.js
// @grant        none
// @sandbox      raw
// @run-at       document-idle
// ==/UserScript==

(function () {
    'use strict';

    const SHAREPOINT_SITE  = 'https://amazoneur.sharepoint.com/sites/SidelineReasons';
    const LIST_NAME        = 'SidelineReasons';
    const WORKBENCH_ORIGIN = 'https://workbench.cors.amazon.dev';
    // Script version — logged to SharePoint (ScriptVersion column) on every record.
    const SCRIPT_VERSION   = '7.3.7-ff1';
    // Published raw script URL used by the auto update check.
    const UPDATE_URL       = 'https://gist.githubusercontent.com/damdiana445/325a9e7009c44d54481e8f32acbfa7b9/raw/sideline-tracker-firefox.user.js';

    // Holds the ASIN of the most recently submitted sideline so that
    // attachSummaryListener() can mark the right record as audited even
    // after the DOM has moved on and getASIN() returns ''.
    let _lastSidelinedAsin = '';
    // ═══════════════════════════════════════════════════════════════
    // SHAREPOINT TAB — AUTH REFRESH + SYNC WORKER
    // Ported from the Chrome extension's content.js (v7.5+). SharePoint's
    // FedAuth/rtFa cookies are SameSite-restricted and are NOT reliably
    // attached to requests made via GM_xmlhttpRequest from the Workbench
    // tab (cross-site, from SharePoint's point of view). Instead, every
    // sideline action now opens/reuses a small background SharePoint tab
    // and this SAME userscript (it matches the SharePoint URL too) runs
    // inside that real, same-origin page to perform the actual write —
    // cookies attach normally there. Results relay back via postMessage
    // (the Tampermonkey equivalent of the extension's chrome.runtime
    // background-worker relay).
    // ═══════════════════════════════════════════════════════════════
    if (window.location.hostname.includes('amazoneur.sharepoint.com')) {
        const params = new URLSearchParams(window.location.search);

        // Manual re-auth tab — just refreshes the login cookie, then closes.
        if (params.get('sl-auth') === '1') {
            window.addEventListener('load', function () {
                setTimeout(function () {
                    if (window.location.hostname.includes('amazoneur.sharepoint.com')) {
                        window.close();
                    }
                }, 2500);
            });
            return;
        }

        // Background sync-worker tab — performs the real SharePoint writes.
        if (params.get('sl-sync') === '1') {
            const SITE = window.location.origin + '/sites/SidelineReasons';
            const LIST = LIST_NAME;
            // Firefox: run SharePoint requests in the page context so auth/origin match.
            const pageFetch = (typeof content !== 'undefined' && content.fetch)
                ? content.fetch.bind(content)
                : window.fetch.bind(window);

            function getDigest() {
                return pageFetch(SITE + '/_api/contextinfo', {
                    method : 'POST',
                    headers: {
                        'Accept'      : 'application/json;odata=verbose',
                        'Content-Type': 'application/json;odata=verbose',
                    },
                }).then(function (res) {
                    return res.text().then(function (text) {
                        if (!text || !text.trim()) {
                            return Promise.reject({ code: res.status === 403 ? 'ACCESS_BLOCKED' : 'AUTH_EXPIRED', status: res.status });
                        }
                        const json = JSON.parse(text);
                        return json.d.GetContextWebInformation.FormDigestValue;
                    });
                });
            }

            function postItem(record, digest) {
                const body = JSON.stringify({
                    __metadata  : { type: 'SP.Data.' + LIST + 'ListItem' },
                    Title       : record.Title        || '',
                    Reason      : record.Reason       || '',
                    Auditor     : record.Auditor      || '',
                    CaseID      : record.CaseID       || '',
                    ASIN        : record.ASIN         || '',
                    SimURL      : record.SimURL       || '',
                    CaseNumber  : record.CaseNumber   || '',
                    Timestamp   : record.Timestamp    || '',
                    Others      : record.Other        || '',
                    QbuzzAiId   : record.QbuzzAiId    || '',
                    OnsiteReason: record.OnsiteReason || '',
                    Audited     : !!record.Audited,
                    ScriptVersion: record.ScriptVersion || SCRIPT_VERSION,
                });
                return pageFetch(SITE + "/_api/web/lists/getbytitle('" + LIST + "')/items", {
                    method : 'POST',
                    headers: {
                        'Accept'         : 'application/json;odata=verbose',
                        'Content-Type'   : 'application/json;odata=verbose',
                        'X-RequestDigest': digest,
                    },
                    body: body,
                }).then(function (res) {
                    if (res.status >= 200 && res.status < 300) {
                        return res.json().then(function (json) {
                            return { ok: true, spId: json && json.d && json.d.Id };
                        });
                    }
                    return res.text().then(function (text) {
                        return Promise.reject({ code: 'HTTP_' + res.status, status: res.status, body: text });
                    });
                });
            }

            // Re-fetches the item just created and compares it against what
            // was actually sent — catches partial writes / field-mapping drift.
            function verifyItem(spId, record) {
                return pageFetch(SITE + "/_api/web/lists/getbytitle('" + LIST + "')/items(" + spId + ")?$select=ASIN,Auditor,CaseID,Reason,Title", {
                    method : 'GET',
                    headers: { 'Accept': 'application/json;odata=verbose' },
                }).then(function (res) {
                    if (!res.ok) return { verified: false, reason: 'HTTP_' + res.status };
                    return res.json().then(function (json) {
                        const d = json && json.d;
                        if (!d) return { verified: false, reason: 'NO_DATA_RETURNED' };
                        const mismatches = [];
                        ['ASIN', 'Auditor', 'CaseID', 'Reason', 'Title'].forEach(function (field) {
                            if ((d[field] || '') !== (record[field] || '')) mismatches.push(field);
                        });
                        return { verified: mismatches.length === 0, mismatches: mismatches };
                    });
                }).catch(function (e) {
                    return { verified: false, reason: (e && e.message) || 'FETCH_ERROR' };
                });
            }

            // Updates fields on an existing SharePoint item via MERGE
            // (used only for the immediate in-tab repair-on-mismatch path
            // and the legacy verify-failed repair sweep — NOT for Audited
            // status, which uses the append-only POST model, see below).
            function updateItem(spId, fields, digest) {
                const body = JSON.stringify(Object.assign(
                    { __metadata: { type: 'SP.Data.' + LIST + 'ListItem' } },
                    fields
                ));
                return pageFetch(SITE + "/_api/web/lists/getbytitle('" + LIST + "')/items(" + spId + ")", {
                    method : 'POST',
                    headers: {
                        'Accept'         : 'application/json;odata=verbose',
                        'Content-Type'   : 'application/json;odata=verbose',
                        'X-RequestDigest': digest,
                        'X-HTTP-Method'  : 'MERGE',
                        'IF-MATCH'       : '*',
                    },
                    body: body,
                }).then(function (res) {
                    if (res.status >= 200 && res.status < 300) return { ok: true };
                    return res.text().then(function (text) {
                        return Promise.reject({ code: 'HTTP_' + res.status, status: res.status, body: text });
                    });
                });
            }

            function handleSyncRequest(record) {
                let createdSpId = null;
                return getDigest()
                    .then(function (digest) {
                        return postItem(record, digest).then(function (result) {
                            createdSpId = result.spId;
                            return verifyItem(result.spId, record).then(function (verify) {
                                if (verify.verified) return verify;
                                const repairFields = {
                                    Title  : record.Title   || '',
                                    Reason : record.Reason  || '',
                                    Auditor: record.Auditor || '',
                                    CaseID : record.CaseID  || '',
                                    ASIN   : record.ASIN    || '',
                                };
                                return updateItem(createdSpId, repairFields, digest)
                                    .then(function () { return verifyItem(createdSpId, record); })
                                    .then(function (reverify) {
                                        reverify.repairAttempted = true;
                                        reverify.repaired = reverify.verified;
                                        return reverify;
                                    })
                                    .catch(function () {
                                        return Object.assign({}, verify, { repairAttempted: true, repaired: false });
                                    });
                            });
                        });
                    })
                    .then(function (verify) {
                        return { ok: true, spId: createdSpId, verify: verify };
                    })
                    .catch(function (err) {
                        return { ok: false, error: (err && (err.code || err.message)) || 'Unknown sync error' };
                    });
            }

            function handleUpdateRequest(spId, fields) {
                return getDigest()
                    .then(function (digest) { return updateItem(spId, fields, digest); })
                    .then(function ()      { return { ok: true }; })
                    .catch(function (err) {
                        return { ok: false, error: (err && (err.code || err.message)) || 'Unknown update error' };
                    });
            }

            window.addEventListener('message', function (event) {
                if (event.origin !== WORKBENCH_ORIGIN) return;
                const msg = event.data;
                if (!msg || !msg.type) return;

                if (msg.type === 'SL_SYNC_REQUEST') {
                    handleSyncRequest(msg.record).then(function (result) {
                        event.source.postMessage(
                            Object.assign({ type: 'SL_SYNC_RESPONSE', requestId: msg.requestId }, result),
                            WORKBENCH_ORIGIN
                        );
                    });
                } else if (msg.type === 'SL_SYNC_UPDATE_REQUEST') {
                    handleUpdateRequest(msg.spId, msg.fields).then(function (result) {
                        event.source.postMessage(
                            Object.assign({ type: 'SL_SYNC_UPDATE_RESPONSE', requestId: msg.requestId }, result),
                            WORKBENCH_ORIGIN
                        );
                    });
                }
            });

            // Tell the opener (Workbench tab) this sync worker's listener is live.
            if (window.opener) {
                window.opener.postMessage({ type: 'SL_SYNC_TAB_READY' }, WORKBENCH_ORIGIN);
            }
        }

        return;
    }

    // ═══════════════════════════════════════════════════════════════
    // CONFIG
    // ═══════════════════════════════════════════════════════════════
    const CONFIG = {
        SHAREPOINT_SITE    : SHAREPOINT_SITE,
        LIST_NAME          : LIST_NAME,
        ANDURIL_URL        : 'https://anduril.cors.amazon.dev/v5/task',
        STORAGE_KEY        : 'sidelineTrackerRecords',
        DATE_KEY           : 'sidelineTrackerDate',
        VERSION_KEY        : 'sidelineTrackerVersion',
        CURRENT_VERSION    : SCRIPT_VERSION,
        TPH_MAX_PER_ASIN   : 3,
        MIN_REASON_CHARS   : 7,
        MAX_RETRIES        : 2,
        RETRY_BASE_DELAY   : 2000,
        STORAGE_WARN_BYTES : 4 * 1024 * 1024,
        TAB_READY_TIMEOUT_MS: 15000,
        TAB_IDLE_CLOSE_MS   : 10000,
        SYNC_REQUEST_TIMEOUT_MS: 15000,
        REAUTH_COOLDOWN_MS  : 60000,
    };

    // ── Genuine vs non-genuine grouping (drives the two boxes) ────
    const GENUINE_REASONS     = ['QBuzz', 'Stockroom', 'ASIN already in QBuzz', 'ASIN already in Stockroom', 'Tool Issue'];
    const NON_GENUINE_REASONS = ['Onsite Support', 'Sideline due to TPH achievement', 'Others'];
    const REASONS             = GENUINE_REASONS.concat(NON_GENUINE_REASONS);
    const ANDURIL_REASONS     = ['QBuzz', 'Stockroom'];
    const CASE_NUMBER_REASONS = ['QBuzz', 'Stockroom', 'ASIN already in QBuzz', 'ASIN already in Stockroom'];
    const SIM_REASONS         = ['Tool Issue'];
    const ONSITE_REASONS      = ['Onsite Support'];
    const TPH_REASONS         = ['Sideline due to TPH achievement'];
    const OTHER_REASONS       = ['Others'];
    const FREE_TEXT_REASONS   = ['Onsite Support', 'Others'];

    // Maps a "duplicate-flag" reason to the original genuine escalation
    // reason it refers to. Used only for local Case Number auto-fill and
    // History-modal display merging — SharePoint sync is unaffected.
    const DUPLICATE_PAIR_REASON = {
        'ASIN already in QBuzz'    : 'QBuzz',
        'ASIN already in Stockroom': 'Stockroom',
    };

    const REASON_COLORS = {
        'QBuzz'                          : '#FF9900',
        'Stockroom'                      : '#1d8348',
        'ASIN already in QBuzz'          : '#e67e22',
        'ASIN already in Stockroom'      : '#27ae60',
        'Onsite Support'                 : '#8e44ad',
        'Tool Issue'                     : '#c0392b',
        'Sideline due to TPH achievement': '#16a085',
        'Others'                         : '#5d6d7e',
    };

    const REASON_ICONS = {
        'QBuzz'                          : '📦',
        'Stockroom'                      : '🏪',
        'ASIN already in QBuzz'          : '🔁',
        'ASIN already in Stockroom'      : '🔁',
        'Onsite Support'                 : '🤝',
        'Tool Issue'                     : '🔧',
        'Sideline due to TPH achievement': '🎯',
        'Others'                         : '✏️',
    };

    // ═══════════════════════════════════════════════════════════════
    // STORAGE
    // ═══════════════════════════════════════════════════════════════
    function pad2(n) { return String(n).padStart(2, '0'); }

    function getToday() {
        const d = new Date();
        return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate());
    }

    function getLocalTimestamp() {
        const d = new Date();
        return getToday() + 'T' + pad2(d.getHours()) + ':' + pad2(d.getMinutes()) + ':' + pad2(d.getSeconds());
    }

    function getRecords() {
        try { return JSON.parse(localStorage.getItem(CONFIG.STORAGE_KEY) || '[]'); }
        catch (e) { return []; }
    }

    function getSidelineRecords() {
        return getRecords().filter(function (r) { return r.Reason !== 'Morning Check-in'; });
    }

    // Finds today's most recent record for the same ASIN carrying the
    // paired genuine reason (QBuzz/Stockroom), so a later "ASIN already
    // in X" sideline can auto-inherit its Case Number instead of the
    // auditor retyping it. Local-only lookup — does not touch SharePoint.
    function findPairedRecordForAsin(asin, reason) {
        const target = (asin || '').trim();
        if (!target || !reason) return null;
        const records = getSidelineRecords();
        for (let i = records.length - 1; i >= 0; i--) {
            const r = records[i];
            if (r.Reason === reason && (r.ASIN || '').trim() === target) return r;
        }
        return null;
    }

    // Counts distinct non-empty ASINs across NOT-YET-AUDITED sideline records.
    // An ASIN marked audited (via "GO TO SUMMARY") no longer counts here.
    function getUniqueAsinCount() {
        const seen = {};
        getSidelineRecords().forEach(function (r) {
            const asin = (r.ASIN || '').trim();
            if (asin && !r._audited) seen[asin] = true;
        });
        return Object.keys(seen).length;
    }

    function getTphCountForAsin(asin) {
        const target = (asin || '').trim();
        if (!target) return 0;
        return getSidelineRecords().filter(function (r) {
            return r.Reason === 'Sideline due to TPH achievement' &&
                   (r.ASIN || '').trim() === target;
        }).length;
    }

    function validateReasonText(value) {
        const v = (value || '').trim();
        if (v.length < CONFIG.MIN_REASON_CHARS) {
            return 'Please enter at least ' + CONFIG.MIN_REASON_CHARS + ' characters.';
        }
        const letters = (v.match(/[A-Za-z]/g) || []).length;
        if (letters < 4) {
            return 'Please enter a meaningful reason (real words, not just symbols/numbers).';
        }
        if (/^(.)\1+$/.test(v)) {
            return 'Please enter a real reason — repeated characters are not accepted.';
        }
        const blocked = ['na', 'n/a', 'n.a', 'n.a.', 'none', 'nil', 'null', 'test', 'asdf', 'qwerty'];
        if (blocked.indexOf(v.toLowerCase()) !== -1) {
            return 'Please enter a real reason — placeholders like "NA" are not accepted.';
        }
        return null;
    }

    function setRecords(records) {
        try {
            const data = JSON.stringify(records);
            if (new Blob([data]).size > CONFIG.STORAGE_WARN_BYTES) {
                showToast('⚠️ Sideline History approaching storage limit. Download and clear soon.', 'warn', 6000);
            }
            localStorage.setItem(CONFIG.STORAGE_KEY, data);
        } catch (e) {
            if (e.name === 'QuotaExceededError') {
                showToast('⚠️ Storage full! Download and clear history to continue.', 'error', 8000);
            }
            console.warn('[SidelineTracker] localStorage write failed:', e);
        }
    }

    function saveRecord(record, synced) {
        const randomPart = Array.from(crypto.getRandomValues(new Uint8Array(4)))
            .map(function (b) { return b.toString(16).padStart(2, '0'); })
            .join('');
        const id = Date.now() + '-' + randomPart;
        try {
            const records = getRecords();
            records.push(Object.assign({}, record, { _synced: synced, _id: id }));
            setRecords(records);
            updateHistoryButton();
            console.log('[SidelineTracker] Record saved locally. Total:', records.length);
        } catch (e) {
            console.warn('[SidelineTracker] Local save failed:', e);
        }
        return id;
    }

    function markRecordSynced(id, spId, verifyFailed) {
        try {
            const records = getRecords();
            const idx = records.findIndex(function (r) { return r._id === id; });
            if (idx !== -1) {
                records[idx]._synced = true;
                if (spId) records[idx]._spId = spId;
                records[idx]._verifyFailed = !!verifyFailed;
                setRecords(records);
            }
        } catch (e) {
            console.warn('[SidelineTracker] markRecordSynced failed:', e);
        }
    }

    function dailyReset() {
        const stored = localStorage.getItem(CONFIG.DATE_KEY);
        const today  = getToday();
        if (stored !== today) {
            localStorage.removeItem(CONFIG.STORAGE_KEY);
            localStorage.setItem(CONFIG.DATE_KEY, today);
            console.log('[SidelineTracker] Daily reset — previous history cleared.');
        }
    }

    function updateHistoryButton() {
        const btn = document.getElementById('sl-history-btn');
        if (btn) {
            btn.textContent = '📋 Sideline History (' + getUniqueAsinCount() + ')';
        }
    }

    // ═══════════════════════════════════════════════════════════════
    // TOAST
    // ═══════════════════════════════════════════════════════════════
    function showToast(message, type, duration) {
        const colours = { info: '#0972d3', success: '#1d8348', warn: '#d68910', error: '#c0392b' };
        const toast = document.createElement('div');
        toast.style.cssText =
            'position:fixed;bottom:24px;right:24px;max-width:340px;padding:12px 18px;' +
            'border-radius:8px;background:' + (colours[type] || colours.info) + ';color:#fff;' +
            'font-size:13px;font-family:Amazon Ember,Arial,sans-serif;z-index:2147483647;' +
            'box-shadow:0 4px 12px rgba(0,0,0,0.3);line-height:1.5;transition:opacity 0.3s;opacity:1;';
        toast.textContent = message;
        document.body.appendChild(toast);
        setTimeout(function () {
            toast.style.opacity = '0';
            setTimeout(function () { toast.remove(); }, 350);
        }, duration || 3500);
    }

    // ═══════════════════════════════════════════════════════════════
    // VERSION CHECK
    // ═══════════════════════════════════════════════════════════════
    function checkVersionUpdate() {
        const prev = localStorage.getItem(CONFIG.VERSION_KEY);
        if (prev && prev !== CONFIG.CURRENT_VERSION) {
            showToast('✅ Sideline Tracker updated to v' + CONFIG.CURRENT_VERSION, 'success', 5000);
        }
        localStorage.setItem(CONFIG.VERSION_KEY, CONFIG.CURRENT_VERSION);
    }

    // ═══════════════════════════════════════════════════════════════
    // WORKBENCH-SIDE SYNC TAB MANAGER
    // Opens/reuses a small background SharePoint tab (positioned off-
    // screen) and relays sync requests to it via postMessage, awaiting
    // the matching response. This is the Tampermonkey analog of the
    // extension's background.js relay (chrome.tabs.create + sendMessage).
    // ═══════════════════════════════════════════════════════════════
    let syncWin        = null;
    let tabReadyPromise = null;
    let idleCloseTimer  = null;
    let pendingRequests  = {};   // requestId -> { resolve, reject, timeoutHandle }
    let reqCounter       = 0;

    function clearIdleTimer() {
        if (idleCloseTimer) { clearTimeout(idleCloseTimer); idleCloseTimer = null; }
    }

    function scheduleIdleClose() {
        clearIdleTimer();
        idleCloseTimer = setTimeout(function () {
            if (syncWin && !syncWin.closed) syncWin.close();
            syncWin = null;
            tabReadyPromise = null;
        }, CONFIG.TAB_IDLE_CLOSE_MS);
    }

    function ensureSyncTab() {
        if (syncWin && !syncWin.closed && tabReadyPromise) {
            return tabReadyPromise;
        }
        syncWin = null;
        tabReadyPromise = new Promise(function (resolve, reject) {
            const timeoutHandle = setTimeout(function () {
                reject(new Error('Timed out waiting for SharePoint sync tab to become ready'));
            }, CONFIG.TAB_READY_TIMEOUT_MS);

            function onReady(event) {
                if (event.origin !== 'https://amazoneur.sharepoint.com') return;
                if (event.data && event.data.type === 'SL_SYNC_TAB_READY' && event.source === syncWin) {
                    clearTimeout(timeoutHandle);
                    window.removeEventListener('message', onReady);
                    resolve(syncWin);
                }
            }
            window.addEventListener('message', onReady);

            // Small, off-screen window — as close to "background" as a
            // userscript (no privileged tabs API) can get; mirrors the
            // extension's active:false background tab. Browsers don't let
            // a script force a new window to open behind the current one
            // (a deliberate anti-clickjacking restriction — there's no
            // moveToBack() equivalent), so this is the best available
            // combination: off-screen position + immediate blur/refocus
            // below to make any flash imperceptible rather than eliminated.
            syncWin = window.open(
                CONFIG.SHAREPOINT_SITE + '?sl-sync=1',
                'sl_sync_window',
                'width=50,height=50,left=-3000,top=-3000'
            );
            if (syncWin) {
                try { syncWin.blur(); } catch (e) {}
                try { window.focus(); } catch (e) {}
            } else {
                clearTimeout(timeoutHandle);
                reject(new Error('Popup blocked — could not open SharePoint sync tab'));
            }
        });
        return tabReadyPromise;
    }

    // Global listener for sync/update responses coming back from the tab.
    window.addEventListener('message', function (event) {
        if (event.origin !== 'https://amazoneur.sharepoint.com') return;
        const msg = event.data;
        if (!msg || !msg.requestId) return;
        const pending = pendingRequests[msg.requestId];
        if (!pending) return;
        clearTimeout(pending.timeoutHandle);
        delete pendingRequests[msg.requestId];
        pending.resolve(msg);
    });

    function sendSyncMessage(payload) {
        return new Promise(function (resolve, reject) {
            ensureSyncTab().then(function (win) {
                clearIdleTimer();
                const requestId = 'req-' + Date.now() + '-' + (++reqCounter);
                const timeoutHandle = setTimeout(function () {
                    delete pendingRequests[requestId];
                    reject(new Error('Sync request timed out'));
                }, CONFIG.SYNC_REQUEST_TIMEOUT_MS);
                pendingRequests[requestId] = { resolve: resolve, reject: reject, timeoutHandle: timeoutHandle };
                win.postMessage(Object.assign({ requestId: requestId }, payload), 'https://amazoneur.sharepoint.com');
            }).catch(function (e) {
                syncWin = null;
                tabReadyPromise = null;
                reject(e);
            }).finally(function () {
                scheduleIdleClose();
            });
        });
    }

    // ═══════════════════════════════════════════════════════════════
    // SHAREPOINT — WORKBENCH-SIDE ENTRY POINTS
    // ═══════════════════════════════════════════════════════════════
    let reauthInProgress = false;
    let lastReauthTime    = 0;
    function triggerReauth() {
        const now = Date.now();
        if (reauthInProgress || (now - lastReauthTime) < CONFIG.REAUTH_COOLDOWN_MS) return;
        reauthInProgress = true;
        lastReauthTime   = now;
        showToast('⚠️ SharePoint session expired — reopening login to refresh...', 'warn', 6000);
        window.open(CONFIG.SHAREPOINT_SITE + '?sl-auth=1', '_blank');
        setTimeout(function () { reauthInProgress = false; }, CONFIG.REAUTH_COOLDOWN_MS);
    }

    function postToSharePoint(record, callback, attempt) {
        attempt = attempt || 1;
        sendSyncMessage({ type: 'SL_SYNC_REQUEST', record: record }).then(function (resp) {
            if (resp.ok) {
                let verifyFailed = false;
                if (resp.verify && !resp.verify.verified) {
                    verifyFailed = true;
                    console.warn('[SidelineTracker] Verification mismatch after sync (ASIN ' +
                        (record.ASIN || '?') + ') - repair attempted: ' + !!resp.verify.repairAttempted +
                        ', repaired: ' + !!resp.verify.repaired + '. Details:',
                        resp.verify.mismatches || resp.verify.reason);
                    if (resp.verify.repaired) {
                        verifyFailed = false;
                        showToast('✅ Mismatch detected and auto-repaired in SharePoint.', 'success', 4000);
                    } else {
                        showToast('⚠ Saved, but local data doesn\u2019t match SharePoint — will keep retrying.', 'warn', 6000);
                    }
                }
                callback(null, resp.spId, verifyFailed);
                return;
            }
            if (resp.error === 'AUTH_EXPIRED') {
                triggerReauth();
            } else if (resp.error === 'ACCESS_BLOCKED') {
                console.warn('[SidelineTracker] SharePoint blocked the write (403) — permissions/policy issue, not a login issue.');
            }
            if (attempt <= CONFIG.MAX_RETRIES && resp.error !== 'ACCESS_BLOCKED') {
                setTimeout(function () {
                    postToSharePoint(record, callback, attempt + 1);
                }, CONFIG.RETRY_BASE_DELAY * Math.pow(2, attempt - 1));
            } else {
                callback(resp.error || 'Sync failed');
            }
        }).catch(function (e) {
            if (attempt <= CONFIG.MAX_RETRIES) {
                setTimeout(function () {
                    postToSharePoint(record, callback, attempt + 1);
                }, CONFIG.RETRY_BASE_DELAY * Math.pow(2, attempt - 1));
            } else {
                callback((e && e.message) || 'Sync tab error');
            }
        });
    }

    function syncToSharePointBackground(record, recordId) {
        postToSharePoint(record, function (err, spId, verifyFailed) {
            if (err) {
                console.warn('[SidelineTracker] SharePoint save failed:', err);
                showToast('⚠ SharePoint save failed — kept in local history.', 'warn', 5000);
            } else {
                markRecordSynced(recordId, spId, verifyFailed);
                if (!verifyFailed) showToast('✅ Saved to SharePoint.', 'success');
            }
        });
    }

    // ═══════════════════════════════════════════════════════════════
    // RETRY UNSYNCED RECORDS ON PAGE LOAD
    // ═══════════════════════════════════════════════════════════════
    function retryUnsyncedRecords() {
        const unsynced = getRecords().filter(function (r) { return !r._synced; });
        if (unsynced.length === 0) return;
        console.log('[SidelineTracker] Retrying ' + unsynced.length + ' unsynced record(s)...');
        showToast('🔁 Retrying ' + unsynced.length + ' unsynced record(s)...', 'info', 4000);
        unsynced.forEach(function (record, i) {
            setTimeout(function () {
                postToSharePoint(record, function (err, spId, verifyFailed) {
                    if (!err) {
                        markRecordSynced(record._id, spId, verifyFailed);
                        console.log('[SidelineTracker] Retry synced:', record._id);
                        // If this record was already audited locally (GO TO
                        // SUMMARY pressed while the original POST was still
                        // failing), push the Audited event now that sync works.
                        if (record._audited && !record._auditedSynced) {
                            var recs  = getRecords();
                            var fresh = null;
                            for (var j = 0; j < recs.length; j++) {
                                if (recs[j]._id === record._id) { fresh = recs[j]; break; }
                            }
                            if (fresh) {
                                console.log('[SidelineTracker] Record already audited locally — pushing Audited event to SharePoint now:', record._id);
                                syncAuditedStatusToSharePoint(fresh);
                            }
                        }
                    } else {
                        console.warn('[SidelineTracker] Retry failed:', record._id, err);
                    }
                });
            }, i * 3000);
        });
    }

    // Records that made it to SharePoint (_synced) but whose data didn't
    // match on verification, even after the immediate in-tab repair
    // attempt, get flagged _verifyFailed. Re-push identity fields via
    // MERGE (not a new POST) until the data lines up.
    function retryVerifyFailedRecords() {
        const records = getRecords();
        const failed = records.filter(function (r) { return r._verifyFailed && r._spId; });
        if (failed.length === 0) return;
        console.log('[SidelineTracker] Retrying ' + failed.length + ' verify-failed record(s)...');
        failed.forEach(function (record, i) {
            setTimeout(function () {
                sendSyncMessage({
                    type  : 'SL_SYNC_UPDATE_REQUEST',
                    spId  : record._spId,
                    fields: {
                        Title  : record.Title   || '',
                        Reason : record.Reason  || '',
                        Auditor: record.Auditor || '',
                        CaseID : record.CaseID  || '',
                        ASIN   : record.ASIN    || '',
                    },
                }).then(function (resp) {
                    if (resp && resp.ok) {
                        const recs = getRecords();
                        const idx = recs.findIndex(function (r) { return r._id === record._id; });
                        if (idx !== -1) { recs[idx]._verifyFailed = false; setRecords(recs); }
                        console.log('[SidelineTracker] Verify-failed record repaired:', record._id);
                    } else {
                        console.warn('[SidelineTracker] Verify-failed repair retry failed:', record._id, resp && resp.error);
                    }
                }).catch(function (e) {
                    console.warn('[SidelineTracker] Verify-failed repair retry error:', record._id, e);
                });
            }, i * 3000);
        });
    }

    // ═══════════════════════════════════════════════════════════════
    // AUDITED ASIN → SHAREPOINT (append-only event model, v7.10 parity)
    // When "GO TO SUMMARY" is pressed for an ASIN that has an open
    // (not-yet-audited) sideline record, mark it audited locally AND
    // POST a brand-new, self-contained "Audited" event row to SharePoint
    // — same reason column ('Audited'), same ASIN/Auditor/CaseID/Title
    // as the original sideline, Timestamp = now, Audited = true.
    // No MERGE, no _spId dependency — matches the extension's fix for
    // the cold-sync-tab-reopen 403 issue.
    // ═══════════════════════════════════════════════════════════════
    function markAsinAudited(asin) {
        const target = (asin || '').trim();
        if (!target) return;
        try {
            const records = getRecords();
            let changed = false;
            let auditedRecord = null;
            for (let i = records.length - 1; i >= 0; i--) {
                const r = records[i];
                if (r.Reason !== 'Morning Check-in' && r.Reason !== 'Audited' &&
                    (r.ASIN || '').trim() === target && !r._audited) {
                    r._audited        = true;
                    r.AuditedTimestamp = getLocalTimestamp();
                    changed = true;
                    if (!auditedRecord) auditedRecord = r;
                }
            }
            if (changed) {
                setRecords(records);
                updateHistoryButton();
                showToast('✅ ASIN ' + target + ' marked as audited.', 'success', 3000);
                console.log('[SidelineTracker] ASIN marked audited:', target);
                syncAuditedStatusToSharePoint(auditedRecord);
            }
        } catch (e) {
            console.warn('[SidelineTracker] markAsinAudited failed:', e);
        }
    }

    function syncAuditedStatusToSharePoint(record) {
        if (!record) return;
        const ts = record.AuditedTimestamp || getLocalTimestamp();
        const auditedRecord = {
            Title       : (record.Auditor || 'unknown') + ' — Audited — ' + ts,
            Auditor     : record.Auditor  || '',
            CaseID      : record.CaseID   || '',
            ASIN        : record.ASIN     || '',
            Reason      : 'Audited',
            CaseNumber  : '',
            SimURL      : '',
            Other       : '',
            QbuzzAiId   : '',
            OnsiteReason: '',
            Timestamp   : ts,
            Audited     : true,
            ScriptVersion: SCRIPT_VERSION,
        };
        postToSharePoint(auditedRecord, function (err, spId) {
            if (err) {
                console.warn('[SidelineTracker] Failed to post Audited event to SharePoint:', err);
                showToast('Audited locally, but SharePoint post failed — will retry on next load.', 'warn', 5000);
                // Persist as unsynced so the page-load retry sweep picks it up.
                saveRecord(auditedRecord, false);
                // Mark the original sideline record so we don't double-post
                // the Audited event once retryUnsyncedRecords picks THIS up.
                if (record._id) {
                    const recs = getRecords();
                    const idx = recs.findIndex(function (r) { return r._id === record._id; });
                    if (idx !== -1) { recs[idx]._auditedSynced = false; setRecords(recs); }
                }
            } else {
                console.log('[SidelineTracker] Audited event posted to SharePoint for ASIN:', record.ASIN, 'spId:', spId);
                if (record._id) {
                    const recs = getRecords();
                    const idx = recs.findIndex(function (r) { return r._id === record._id; });
                    if (idx !== -1) { recs[idx]._auditedSynced = true; setRecords(recs); }
                }
            }
        });
    }

    // ═══════════════════════════════════════════════════════════════
    // PAGE DATA EXTRACTION
    // ═══════════════════════════════════════════════════════════════
    function getAuditorAlias() {
        const img = document.querySelector('img[src*="badgephotos.corp.amazon.com"]');
        if (img) {
            const match = img.src.match(/[?&]login=([^&]+)/);
            if (match) return match[1];
        }
        return 'unknown';
    }

    function getCaseID() {
        const paragraphs = document.querySelectorAll('p');
        for (let i = 0; i < paragraphs.length; i++) {
            const text = paragraphs[i].textContent;
            if (text.includes('Case ID:')) {
                return text.replace('Case ID:', '').trim();
            }
        }
        const match = window.location.href.match(/[?&#](?:case[Ii][dD]|caseId)=([A-Za-z0-9\-_]+)/);
        if (match) return match[1];
        return '';
    }

    function getASIN() {
        const el = document.querySelector('[data-asin]');
        if (el) return el.getAttribute('data-asin');
        return '';
    }

    // ═══════════════════════════════════════════════════════════════
    // CASE ID PRE-CAPTURE QUEUE — captures the Case ID as soon as an
    // ASIN loads, BEFORE classification starts, so we always use the
    // value that was actually on the page when the item first appeared
    // — not whatever (if anything) is left by the time Sideline gets
    // clicked, which can lag/blank out in some Workbench flows.
    //
    // Lifecycle:
    //   ASIN loads          -> captureCaseIdForCurrentAsin() queues it
    //   Sidelined            -> queued Case ID is read into the record,
    //                           then discarded (job done)
    //   SUBMIT & NEXT/EXIT   -> item was cleared, not sidelined; discard
    //                           the queued entry (nothing to log)
    // In-memory only (not localStorage) — this is a short-lived, per-
    // session working queue, not part of the persisted sideline history.
    // ═══════════════════════════════════════════════════════════════
    const caseIdQueue = {};       // { [asin]: { caseId, capturedAt } }
    let caseIdQueueOrder = [];    // FIFO eviction order
    const CASE_QUEUE_MAX = 20;    // safety cap — this should rarely exceed 1-2

    function queueCaseId(asin, caseId) {
        if (!asin) return;
        if (!(asin in caseIdQueue)) {
            caseIdQueueOrder.push(asin);
            if (caseIdQueueOrder.length > CASE_QUEUE_MAX) {
                const evict = caseIdQueueOrder.shift();
                delete caseIdQueue[evict];
            }
        }
        caseIdQueue[asin] = { caseId: caseId, capturedAt: getLocalTimestamp() };
    }

    function getQueuedCaseId(asin) {
        const entry = caseIdQueue[(asin || '').trim()];
        return entry ? entry.caseId : '';
    }

    function discardQueuedCaseId(asin) {
        const target = (asin || '').trim();
        if (target && (target in caseIdQueue)) {
            delete caseIdQueue[target];
            caseIdQueueOrder = caseIdQueueOrder.filter(function (a) { return a !== target; });
            console.log('[SidelineTracker] Discarded queued Case ID for ASIN:', target);
        }
    }

    function captureCaseIdForCurrentAsin() {
        const asin = (getASIN() || '').trim();
        if (!asin || (asin in caseIdQueue)) return; // no ASIN yet, or already captured
        const caseId = (getCaseID() || '').trim();
        if (caseId) {
            queueCaseId(asin, caseId);
            console.log('[SidelineTracker] Case ID pre-captured for ASIN', asin, ':', caseId);
        }
    }

    // Matches the classification-submit buttons ("SUBMIT & NEXT",
    // "SUBMIT & EXIT") — these mean the item was cleared normally, so its
    // pre-captured Case ID should be dropped from the queue.
    function getSubmitButtons() {
        const buttons = document.querySelectorAll('button:not([data-sl-submit-ignore])');
        const matches = [];
        for (let i = 0; i < buttons.length; i++) {
            const text = buttons[i].textContent.trim();
            if (/^submit\s*&\s*next$/i.test(text) || /^submit\s*&\s*exit$/i.test(text)) {
                matches.push(buttons[i]);
            }
        }
        return matches;
    }

    function attachSubmitListeners() {
        const buttons = getSubmitButtons();
        buttons.forEach(function (btn) {
            if (btn.dataset.slSubmitTracked === '1') return;
            btn.dataset.slSubmitTracked = '1';
            btn.addEventListener('click', function () {
                const asin = (getASIN() || '').trim();
                if (asin) discardQueuedCaseId(asin);
            });
        });
        if (buttons.length) {
            console.log('[SidelineTracker] Submit button(s) tracked for Case ID queue cleanup.');
        }
        return buttons.length > 0;
    }

    // ═══════════════════════════════════════════════════════════════
    // FIRE REACT CLICK
    // ═══════════════════════════════════════════════════════════════
    function fireReactClick(element) {
        if (!element) return;

        const propsKey = Object.keys(element).find(function (k) {
            return k.startsWith('__reactProps');
        });
        if (propsKey) {
            const rProps = element[propsKey];
            if (rProps && typeof rProps.onClick === 'function') {
                rProps.onClick({
                    type                    : 'click',
                    target                  : element,
                    currentTarget           : element,
                    bubbles                 : true,
                    cancelable              : true,
                    defaultPrevented        : false,
                    preventDefault          : function () {},
                    stopPropagation         : function () {},
                    stopImmediatePropagation: function () {},
                    nativeEvent             : new MouseEvent('click', { bubbles: true, cancelable: true }),
                });
                console.log('[SidelineTracker] Sideline fired via React props.');
                return;
            }
        }

        const fiberKey = Object.keys(element).find(function (k) {
            return k.startsWith('__reactFiber') || k.startsWith('__reactInternalInstance');
        });
        if (fiberKey) {
            let fiber = element[fiberKey];
            while (fiber) {
                const p      = fiber.pendingProps || fiber.memoizedProps || {};
                const handle = p.onClick;
                if (typeof handle === 'function') {
                    handle({
                        type            : 'click',
                        target          : element,
                        currentTarget   : element,
                        bubbles         : true,
                        cancelable      : true,
                        defaultPrevented: false,
                        preventDefault  : function () {},
                        stopPropagation : function () {},
                    });
                    console.log('[SidelineTracker] Sideline fired via React fiber.');
                    return;
                }
                fiber = fiber.return;
            }
        }

        console.warn('[SidelineTracker] React props not found — falling back to dispatchEvent.');
        element.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, view: window }));
    }

    // ═══════════════════════════════════════════════════════════════
    // FIND SIDELINE BUTTON
    // ═══════════════════════════════════════════════════════════════
    function getSidelineButton() {
        const icon = document.querySelector('[class*="awsui_name-angle-right-double"]');
        if (icon) {
            let el = icon;
            while (el && el.tagName !== 'BUTTON') el = el.parentElement;
            if (el && !el.dataset.slIgnore) return el;
        }
        const byAria = document.querySelector('button[aria-label*="ideline"]:not([data-sl-ignore])');
        if (byAria) return byAria;
        const byTitle = document.querySelector('button[title*="ideline"]:not([data-sl-ignore])');
        if (byTitle) return byTitle;
        const byData = document.querySelector('[data-testid*="sideline"]:not([data-sl-ignore])');
        if (byData) {
            if (byData.tagName === 'BUTTON') return byData;
            let el = byData;
            while (el && el.tagName !== 'BUTTON') el = el.parentElement;
            if (el) return el;
        }
        const buttons = document.querySelectorAll('button:not([data-sl-ignore])');
        for (let i = 0; i < buttons.length; i++) {
            const text = buttons[i].textContent.trim();
            if (/^sideline$/i.test(text) || /^sideline\s*[⏩»>]+$/i.test(text)) {
                return buttons[i];
            }
        }
        return null;
    }

    // ═══════════════════════════════════════════════════════════════
    // FIND "GO TO SUMMARY" BUTTON — drives Audited sync (v7.10 parity)
    // ═══════════════════════════════════════════════════════════════
    function getSummaryButton() {
        const buttons = document.querySelectorAll('button:not([data-sl-summary-ignore])');
        for (let i = 0; i < buttons.length; i++) {
            const text = buttons[i].textContent.trim();
            if (/^go to summary$/i.test(text)) return buttons[i];
        }
        return null;
    }

    function attachSummaryListener() {
        const btn = getSummaryButton();
        if (!btn) return false;
        if (btn.dataset.slSummaryTracked === '1') return true;
        btn.dataset.slSummaryTracked = '1';
        btn.addEventListener('click', function () {
            // DOM-first: getASIN() is preferred because it reflects the ASIN
            // actually on screen when GO TO SUMMARY is clicked. Only fall back
            // to _lastSidelinedAsin when the DOM has already cleared (i.e.
            // getASIN() returns ''). Always clear _lastSidelinedAsin after
            // consuming it so it cannot bleed into future GO TO SUMMARY clicks
            // on non-sidelined ASINs.
            const asin = (getASIN() || _lastSidelinedAsin || '').trim();
            _lastSidelinedAsin = '';
            if (asin) markAsinAudited(asin);
        });
        console.log('[SidelineTracker] "GO TO SUMMARY" button tracked for audit-marking.');
        return true;
    }

    // ═══════════════════════════════════════════════════════════════
    // MUTATION OBSERVER
    // ═══════════════════════════════════════════════════════════════
    let observer = null;

    function pauseObserver()  { if (observer) observer.disconnect(); }
    function resumeObserver() {
        if (observer) observer.observe(document.body, { childList: true, subtree: true });
    }

    // ═══════════════════════════════════════════════════════════════
    // INTERCEPTOR
    // ═══════════════════════════════════════════════════════════════
    function sidelineInterceptor(e) {
        e.preventDefault();
        e.stopImmediatePropagation();
        buildModal(this);
    }

    function attachInterceptor() {
        const btn = getSidelineButton();
        if (!btn) return false;
        if (btn.dataset.slTracked === '1') return true;
        btn.dataset.slTracked = '1';
        btn.addEventListener('click', sidelineInterceptor);
        console.log('[SidelineTracker] Sideline button intercepted.');
        return true;
    }

    // ═══════════════════════════════════════════════════════════════
    // SIDELINE REASON MODAL
    // ═══════════════════════════════════════════════════════════════
    function buildModal(originalBtn) {
        pauseObserver();

        const overlay = document.createElement('div');
        overlay.id = 'sl-modal-overlay';
        overlay.style.cssText =
            'position:fixed;top:0;left:0;width:100%;height:100%;' +
            'background:rgba(0,0,0,0.6);z-index:2147483640;' +
            'display:flex;align-items:center;justify-content:center;';

        const modal = document.createElement('div');
        modal.setAttribute('role', 'dialog');
        modal.setAttribute('aria-modal', 'true');
        modal.setAttribute('aria-labelledby', 'sl-modal-title');
        modal.style.cssText =
            'background:#fff;border-radius:12px;overflow:hidden;' +
            'width:460px;max-width:95vw;max-height:90vh;overflow-y:auto;' +
            'box-shadow:0 12px 40px rgba(0,0,0,0.35);' +
            'font-family:Amazon Ember,Arial,sans-serif;position:relative;';

        const headerBar = document.createElement('div');
        headerBar.style.cssText =
            'background:linear-gradient(135deg,#0972d3 0%,#044f99 100%);' +
            'padding:20px 28px;color:#fff;';

        const headerTop = document.createElement('div');
        headerTop.style.cssText = 'display:flex;align-items:center;gap:10px;';

        const headerIcon = document.createElement('span');
        headerIcon.textContent = '⏩';
        headerIcon.style.fontSize = '22px';

        const headerTitle = document.createElement('h2');
        headerTitle.id = 'sl-modal-title';
        headerTitle.textContent = 'Sideline Reason';
        headerTitle.style.cssText = 'margin:0;font-size:19px;font-weight:700;color:#fff;';

        headerTop.appendChild(headerIcon);
        headerTop.appendChild(headerTitle);

        const headerSub = document.createElement('p');
        headerSub.textContent = 'Select a reason before sidelining this item.';
        headerSub.style.cssText = 'margin:6px 0 0 0;font-size:13px;color:rgba(255,255,255,0.82);';

        headerBar.appendChild(headerTop);
        headerBar.appendChild(headerSub);
        modal.appendChild(headerBar);

        const body = document.createElement('div');
        body.style.cssText = 'padding:22px 28px 24px;';

        const radiogroupWrap = document.createElement('div');
        radiogroupWrap.setAttribute('role', 'radiogroup');
        radiogroupWrap.setAttribute('aria-label', 'Sideline reasons');
        radiogroupWrap.style.cssText = 'margin-bottom:18px;';

        const genuineBox = document.createElement('div');
        genuineBox.style.cssText =
            'border:2px solid #a9dfbf;background:#f2fbf6;border-radius:10px;' +
            'padding:12px 14px;margin-bottom:14px;';
        const genuineTitle = document.createElement('div');
        genuineTitle.textContent = '✅ Genuine reasons';
        genuineTitle.style.cssText =
            'font-size:12px;font-weight:700;color:#145a32;' +
            'text-transform:uppercase;letter-spacing:0.04em;margin-bottom:10px;';
        const genuineList = document.createElement('div');
        genuineList.style.cssText = 'display:flex;flex-direction:column;gap:9px;';
        genuineBox.appendChild(genuineTitle);
        genuineBox.appendChild(genuineList);

        const nonGenuineBox = document.createElement('div');
        nonGenuineBox.style.cssText =
            'border:2px solid #f5b7b1;background:#fdf3f2;border-radius:10px;padding:12px 14px;';
        const nonGenuineTitle = document.createElement('div');
        nonGenuineTitle.textContent = '⚠️ Non-genuine reasons';
        nonGenuineTitle.style.cssText =
            'font-size:12px;font-weight:700;color:#922b21;' +
            'text-transform:uppercase;letter-spacing:0.04em;margin-bottom:10px;';
        const nonGenuineList = document.createElement('div');
        nonGenuineList.style.cssText = 'display:flex;flex-direction:column;gap:9px;';
        nonGenuineBox.appendChild(nonGenuineTitle);
        nonGenuineBox.appendChild(nonGenuineList);

        radiogroupWrap.appendChild(genuineBox);
        radiogroupWrap.appendChild(nonGenuineBox);

        let selectedReason = null;
        let tphBlocked     = false;
        const radioItems   = [];

        REASONS.forEach(function (reason, idx) {
            const color = REASON_COLORS[reason] || '#0972d3';
            const icon  = REASON_ICONS[reason]  || '•';

            const item = document.createElement('div');
            item.setAttribute('role', 'radio');
            item.setAttribute('aria-checked', 'false');
            item.setAttribute('tabindex', idx === 0 ? '0' : '-1');
            item.style.cssText =
                'display:flex;align-items:center;gap:12px;padding:11px 14px;' +
                'border-radius:8px;border:2px solid #e8e8e8;cursor:pointer;' +
                'font-size:14px;color:#0f1111;user-select:none;background:#fff;' +
                'border-left:4px solid ' + color + ';' +
                'transition:border-color 0.15s,background 0.15s,box-shadow 0.15s;';

            const iconSpan = document.createElement('span');
            iconSpan.textContent = icon;
            iconSpan.style.cssText = 'font-size:18px;flex-shrink:0;';

            const lbl = document.createElement('span');
            lbl.textContent = reason;
            lbl.style.cssText = 'flex:1;font-weight:500;';

            const dot = document.createElement('span');
            dot.style.cssText =
                'width:15px;height:15px;border-radius:50%;border:2px solid #ccc;' +
                'display:inline-block;flex-shrink:0;margin-left:auto;' +
                'transition:border-color 0.15s,background 0.15s;';

            item.appendChild(iconSpan);
            item.appendChild(lbl);
            item.appendChild(dot);
            (GENUINE_REASONS.includes(reason) ? genuineList : nonGenuineList).appendChild(item);
            radioItems.push(item);

            function select() {
                radioItems.forEach(function (r, ri) {
                    const c = REASON_COLORS[REASONS[ri]] || '#0972d3';
                    r.setAttribute('aria-checked', 'false');
                    r.setAttribute('tabindex', '-1');
                    r.style.background      = '#fff';
                    r.style.borderColor     = '#e8e8e8';
                    r.style.borderLeftColor = c;
                    r.style.boxShadow       = 'none';
                    r.children[2].style.borderColor = '#ccc';
                    r.children[2].style.background  = '';
                });
                item.setAttribute('aria-checked', 'true');
                item.setAttribute('tabindex', '0');
                item.style.background      = color + '14';
                item.style.borderColor     = color;
                item.style.borderLeftColor = color;
                item.style.boxShadow       = '0 2px 8px ' + color + '33';
                dot.style.borderColor      = color;
                dot.style.background       = color;
                selectedReason = reason;

                generalError.style.display  = 'none';
                caseGroup.style.display     = CASE_NUMBER_REASONS.includes(reason) ? 'block' : 'none';
                simGroup.style.display      = SIM_REASONS.includes(reason)         ? 'block' : 'none';
                onsiteGroup.style.display   = ONSITE_REASONS.includes(reason)      ? 'block' : 'none';
                tphGroup.style.display      = TPH_REASONS.includes(reason)         ? 'block' : 'none';
                otherGroup.style.display    = OTHER_REASONS.includes(reason)       ? 'block' : 'none';
                // For a "duplicate-flag" reason, immediately show the Case
                // Number already on file for this ASIN's genuine QBuzz/
                // Stockroom record today, so the auditor sees it filled in
                // right away instead of only after clicking Confirm.
                caseInput.value = DUPLICATE_PAIR_REASON[reason]
                    ? ((findPairedRecordForAsin(getASIN(), DUPLICATE_PAIR_REASON[reason]) || {}).CaseNumber || '')
                    : '';
                simInput.value          = '';
                otherInput.value        = '';
                qbuzzAiInput.value      = '';
                onsiteReasonInput.value = '';
                caseError.style.display         = 'none';
                simError.style.display          = 'none';
                otherError.style.display        = 'none';
                qbuzzAiError.style.display      = 'none';
                onsiteReasonError.style.display = 'none';
                tphBlocked = false;

                if (TPH_REASONS.includes(reason)) {
                    const asinNow = (getASIN() || '').trim();
                    const used    = getTphCountForAsin(asinNow);
                    if (!asinNow) {
                        tphMsg.style.cssText = 'font-size:13px;padding:10px 12px;border-radius:6px;line-height:1.5;background:#fef5e7;color:#7e5109;border:1px solid #f5cba7;';
                        tphMsg.textContent = '⚠ No ASIN detected on this page, so the per-ASIN TPH limit cannot be verified. Proceed only if appropriate.';
                    } else if (used >= CONFIG.TPH_MAX_PER_ASIN) {
                        tphMsg.style.cssText = 'font-size:13px;padding:10px 12px;border-radius:6px;line-height:1.5;background:#fdf0ef;color:#c0392b;border:1px solid #f1948a;';
                        tphMsg.textContent = '⛔ Sideline limit reached for ASIN ' + asinNow + ' (' + used + '/' + CONFIG.TPH_MAX_PER_ASIN + ' today). Action needs to be taken on this ASIN — it cannot be sidelined for TPH achievement again today.';
                        tphBlocked = true;
                    } else {
                        tphMsg.style.cssText = 'font-size:13px;padding:10px 12px;border-radius:6px;line-height:1.5;background:#eafaf1;color:#145a32;border:1px solid #a9dfbf;';
                        tphMsg.textContent = '🎯 ASIN ' + asinNow + ' has been TPH-sidelined ' + used + '/' + CONFIG.TPH_MAX_PER_ASIN + ' times today. ' + (CONFIG.TPH_MAX_PER_ASIN - used) + ' remaining.';
                    }
                }

                if (ANDURIL_REASONS.includes(reason)) {
                    window.open(CONFIG.ANDURIL_URL, '_blank');
                }
            }

            item.addEventListener('click', select);
            item.addEventListener('keydown', function (e) {
                if (e.key === ' ' || e.key === 'Enter') {
                    e.preventDefault(); select();
                } else if (e.key === 'ArrowDown') {
                    e.preventDefault();
                    (radioItems[idx + 1] || radioItems[0]).focus();
                } else if (e.key === 'ArrowUp') {
                    e.preventDefault();
                    (radioItems[idx - 1] || radioItems[radioItems.length - 1]).focus();
                }
            });
        });

        body.appendChild(radiogroupWrap);

        const caseGroup = document.createElement('div');
        caseGroup.style.cssText = 'display:none;margin-bottom:14px;';
        const caseLbl = document.createElement('label');
        caseLbl.textContent = 'Case ID Number';
        caseLbl.setAttribute('for', 'sl-case-input');
        caseLbl.style.cssText = 'display:block;font-size:13px;font-weight:600;margin-bottom:5px;color:#0f1111;';
        const caseInput = document.createElement('input');
        caseInput.type        = 'text';
        caseInput.id          = 'sl-case-input';
        caseInput.placeholder = 'Enter case ID number';
        caseInput.setAttribute('aria-required', 'true');
        caseInput.style.cssText =
            'width:100%;box-sizing:border-box;padding:9px 11px;' +
            'border:2px solid #d5d9d9;border-radius:7px;font-size:13px;' +
            'font-family:Amazon Ember,Arial,sans-serif;outline:none;transition:border-color 0.15s;';
        caseInput.addEventListener('focus', function () { this.style.borderColor = '#0972d3'; });
        caseInput.addEventListener('blur',  function () { this.style.borderColor = '#d5d9d9'; });
        const caseError = document.createElement('div');
        caseError.style.cssText = 'color:#c0392b;font-size:12px;margin-top:4px;display:none;';
        caseError.textContent   = 'Please enter a case ID number.';
        caseGroup.appendChild(caseLbl);
        caseGroup.appendChild(caseInput);
        caseGroup.appendChild(caseError);
        body.appendChild(caseGroup);

        const simGroup = document.createElement('div');
        simGroup.style.cssText = 'display:none;margin-bottom:14px;';
        const simLbl = document.createElement('label');
        simLbl.textContent = 'SIM Ticket URL';
        simLbl.setAttribute('for', 'sl-sim-input');
        simLbl.style.cssText = 'display:block;font-size:13px;font-weight:600;margin-bottom:5px;color:#0f1111;';
        const simInput = document.createElement('input');
        simInput.type        = 'text';
        simInput.id          = 'sl-sim-input';
        simInput.placeholder = 'Paste your SIM ticket URL here';
        simInput.setAttribute('aria-required', 'true');
        simInput.style.cssText =
            'width:100%;box-sizing:border-box;padding:9px 11px;' +
            'border:2px solid #d5d9d9;border-radius:7px;font-size:13px;' +
            'font-family:Amazon Ember,Arial,sans-serif;outline:none;transition:border-color 0.15s;';
        simInput.addEventListener('focus', function () { this.style.borderColor = '#c0392b'; });
        simInput.addEventListener('blur',  function () { this.style.borderColor = '#d5d9d9'; });
        const simError = document.createElement('div');
        simError.style.cssText = 'color:#c0392b;font-size:12px;margin-top:4px;display:none;';
        simError.textContent   = 'Please enter a SIM ticket URL.';
        simGroup.appendChild(simLbl);
        simGroup.appendChild(simInput);
        simGroup.appendChild(simError);
        body.appendChild(simGroup);

        const otherGroup = document.createElement('div');
        otherGroup.style.cssText = 'display:none;margin-bottom:14px;';
        const otherLbl = document.createElement('label');
        otherLbl.textContent = 'Describe the reason';
        otherLbl.setAttribute('for', 'sl-other-input');
        otherLbl.style.cssText = 'display:block;font-size:13px;font-weight:600;margin-bottom:5px;color:#0f1111;';
        const otherInput = document.createElement('textarea');
        otherInput.id          = 'sl-other-input';
        otherInput.placeholder = 'Briefly describe why this item is being sidelined (min ' + CONFIG.MIN_REASON_CHARS + ' characters)';
        otherInput.rows        = 3;
        otherInput.setAttribute('aria-required', 'true');
        otherInput.style.cssText =
            'width:100%;box-sizing:border-box;padding:9px 11px;' +
            'border:2px solid #d5d9d9;border-radius:7px;font-size:13px;' +
            'font-family:Amazon Ember,Arial,sans-serif;outline:none;transition:border-color 0.15s;resize:vertical;min-height:72px;';
        otherInput.addEventListener('focus', function () { this.style.borderColor = '#5d6d7e'; });
        otherInput.addEventListener('blur',  function () { this.style.borderColor = '#d5d9d9'; });
        const otherError = document.createElement('div');
        otherError.style.cssText = 'color:#c0392b;font-size:12px;margin-top:4px;display:none;';
        otherError.textContent   = 'Please describe the reason before continuing.';
        otherGroup.appendChild(otherLbl);
        otherGroup.appendChild(otherInput);
        otherGroup.appendChild(otherError);
        body.appendChild(otherGroup);

        const onsiteGroup = document.createElement('div');
        onsiteGroup.style.cssText = 'display:none;margin-bottom:14px;';
        const onsiteNote = document.createElement('div');
        onsiteNote.style.cssText =
            'font-size:12px;padding:9px 12px;margin-bottom:12px;' +
            'background:#f4ecf7;border-left:3px solid #8e44ad;border-radius:6px;color:#5b2c6f;line-height:1.5;';
        onsiteNote.textContent =
            'Please try QBuzz AI first. If you still need onsite support, enter the QBuzz AI ID you used and explain why QBuzz AI did not resolve the issue.';
        onsiteGroup.appendChild(onsiteNote);
        const qbuzzAiLbl = document.createElement('label');
        qbuzzAiLbl.textContent = 'QBuzz AI ID';
        qbuzzAiLbl.setAttribute('for', 'sl-qbuzzai-input');
        qbuzzAiLbl.style.cssText = 'display:block;font-size:13px;font-weight:600;margin-bottom:5px;color:#0f1111;';
        const qbuzzAiInput = document.createElement('input');
        qbuzzAiInput.type        = 'text';
        qbuzzAiInput.id          = 'sl-qbuzzai-input';
        qbuzzAiInput.placeholder = 'Enter the QBuzz AI ID you used';
        qbuzzAiInput.setAttribute('aria-required', 'true');
        qbuzzAiInput.style.cssText =
            'width:100%;box-sizing:border-box;padding:9px 11px;' +
            'border:2px solid #d5d9d9;border-radius:7px;font-size:13px;' +
            'font-family:Amazon Ember,Arial,sans-serif;outline:none;transition:border-color 0.15s;margin-bottom:12px;';
        qbuzzAiInput.addEventListener('focus', function () { this.style.borderColor = '#8e44ad'; });
        qbuzzAiInput.addEventListener('blur',  function () { this.style.borderColor = '#d5d9d9'; });
        const qbuzzAiError = document.createElement('div');
        qbuzzAiError.style.cssText = 'color:#c0392b;font-size:12px;margin:-8px 0 12px;display:none;';
        qbuzzAiError.textContent   = 'Please enter the QBuzz AI ID.';
        const onsiteReasonLbl = document.createElement('label');
        onsiteReasonLbl.textContent = 'Why onsite support instead of QBuzz AI?';
        onsiteReasonLbl.setAttribute('for', 'sl-onsite-reason-input');
        onsiteReasonLbl.style.cssText = 'display:block;font-size:13px;font-weight:600;margin-bottom:5px;color:#0f1111;';
        const onsiteReasonInput = document.createElement('textarea');
        onsiteReasonInput.id          = 'sl-onsite-reason-input';
        onsiteReasonInput.placeholder = 'Explain why QBuzz AI did not resolve it (min ' + CONFIG.MIN_REASON_CHARS + ' characters)';
        onsiteReasonInput.rows        = 3;
        onsiteReasonInput.setAttribute('aria-required', 'true');
        onsiteReasonInput.style.cssText =
            'width:100%;box-sizing:border-box;padding:9px 11px;' +
            'border:2px solid #d5d9d9;border-radius:7px;font-size:13px;' +
            'font-family:Amazon Ember,Arial,sans-serif;outline:none;transition:border-color 0.15s;resize:vertical;min-height:72px;';
        onsiteReasonInput.addEventListener('focus', function () { this.style.borderColor = '#8e44ad'; });
        onsiteReasonInput.addEventListener('blur',  function () { this.style.borderColor = '#d5d9d9'; });
        const onsiteReasonError = document.createElement('div');
        onsiteReasonError.style.cssText = 'color:#c0392b;font-size:12px;margin-top:4px;display:none;';
        onsiteReasonError.textContent   = 'Please describe the reason.';
        onsiteGroup.appendChild(qbuzzAiLbl);
        onsiteGroup.appendChild(qbuzzAiInput);
        onsiteGroup.appendChild(qbuzzAiError);
        onsiteGroup.appendChild(onsiteReasonLbl);
        onsiteGroup.appendChild(onsiteReasonInput);
        onsiteGroup.appendChild(onsiteReasonError);
        body.appendChild(onsiteGroup);

        const tphGroup = document.createElement('div');
        tphGroup.style.cssText = 'display:none;margin-bottom:14px;';
        const tphMsg = document.createElement('div');
        tphMsg.style.cssText = 'font-size:13px;padding:10px 12px;border-radius:6px;line-height:1.5;';
        tphGroup.appendChild(tphMsg);
        body.appendChild(tphGroup);

        const generalError = document.createElement('div');
        generalError.style.cssText =
            'color:#c0392b;font-size:13px;margin-bottom:12px;display:none;' +
            'padding:8px 12px;background:#fdf0ef;border-radius:6px;border-left:3px solid #c0392b;';
        generalError.textContent = '⚠ Please select a reason before continuing.';
        body.appendChild(generalError);

        const btnRow = document.createElement('div');
        btnRow.style.cssText = 'display:flex;gap:10px;justify-content:flex-end;margin-top:4px;';

        const cancelBtn = document.createElement('button');
        cancelBtn.textContent = 'Cancel';
        cancelBtn.setAttribute('data-sl-ignore', '1');
        cancelBtn.style.cssText =
            'padding:9px 22px;border-radius:7px;border:2px solid #d5d9d9;' +
            'background:#fff;color:#555;font-size:14px;cursor:pointer;' +
            'font-family:Amazon Ember,Arial,sans-serif;font-weight:500;transition:background 0.15s,border-color 0.15s;';
        cancelBtn.addEventListener('mouseover', function () { this.style.background = '#f5f5f5'; this.style.borderColor = '#aaa'; });
        cancelBtn.addEventListener('mouseout', function () { this.style.background = '#fff'; this.style.borderColor = '#d5d9d9'; });

        const confirmBtn = document.createElement('button');
        confirmBtn.textContent = 'Sideline ⏩';
        confirmBtn.setAttribute('data-sl-ignore', '1');
        confirmBtn.style.cssText =
            'padding:9px 22px;border-radius:7px;border:none;' +
            'background:linear-gradient(135deg,#0972d3 0%,#044f99 100%);' +
            'color:#fff;font-size:14px;cursor:pointer;font-weight:600;' +
            'font-family:Amazon Ember,Arial,sans-serif;box-shadow:0 2px 8px rgba(9,114,211,0.4);transition:opacity 0.15s,box-shadow 0.15s;';
        confirmBtn.addEventListener('mouseover', function () {
            if (!this.disabled) { this.style.opacity = '0.9'; this.style.boxShadow = '0 4px 14px rgba(9,114,211,0.5)'; }
        });
        confirmBtn.addEventListener('mouseout', function () {
            this.style.opacity = '1'; this.style.boxShadow = '0 2px 8px rgba(9,114,211,0.4)';
        });

        btnRow.appendChild(cancelBtn);
        btnRow.appendChild(confirmBtn);
        body.appendChild(btnRow);
        modal.appendChild(body);
        overlay.appendChild(modal);
        document.body.appendChild(overlay);

        let modalClosed = false;
        function closeModal() {
            if (modalClosed) return;
            modalClosed = true;
            document.removeEventListener('keydown', escHandler);
            overlay.remove();
            resumeObserver();
        }

        cancelBtn.addEventListener('click', function () { closeModal(); });
        overlay.addEventListener('click', function (e) { if (e.target === overlay) closeModal(); });
        function escHandler(e) { if (e.key === 'Escape') closeModal(); }
        document.addEventListener('keydown', escHandler);

        confirmBtn.addEventListener('click', function () {
            generalError.style.display      = 'none';
            caseError.style.display         = 'none';
            simError.style.display          = 'none';
            otherError.style.display        = 'none';
            qbuzzAiError.style.display      = 'none';
            onsiteReasonError.style.display = 'none';

            if (!selectedReason) {
                generalError.textContent   = '⚠ Please select a reason before continuing.';
                generalError.style.display = 'block';
                return;
            }

            // If this is a "duplicate-flag" reason, look up today's paired
            // genuine-escalation record for the same ASIN and auto-fill the
            // Case Number so the auditor doesn't have to retype it. Only a
            // reference id is kept locally for History-modal display
            // merging — SharePoint still receives both records separately.
            let pairedRecord = null;
            if (DUPLICATE_PAIR_REASON[selectedReason]) {
                pairedRecord = findPairedRecordForAsin(getASIN(), DUPLICATE_PAIR_REASON[selectedReason]);
                if (pairedRecord && !caseInput.value.trim()) {
                    caseInput.value = pairedRecord.CaseNumber || '';
                }
            }
            if (TPH_REASONS.includes(selectedReason) && tphBlocked) {
                generalError.textContent   = '⛔ TPH sideline limit reached for this ASIN today. Action must be taken on the ASIN before it can be sidelined again.';
                generalError.style.display = 'block';
                return;
            }
            if (CASE_NUMBER_REASONS.includes(selectedReason) && !caseInput.value.trim()) {
                caseError.style.display = 'block';
                caseInput.focus();
                return;
            }
            if (SIM_REASONS.includes(selectedReason) && !simInput.value.trim()) {
                simError.style.display = 'block';
                simInput.focus();
                return;
            }
            if (ONSITE_REASONS.includes(selectedReason)) {
                if (!qbuzzAiInput.value.trim()) {
                    qbuzzAiError.style.display = 'block';
                    qbuzzAiInput.focus();
                    return;
                }
                const onsiteErr = validateReasonText(onsiteReasonInput.value);
                if (onsiteErr) {
                    onsiteReasonError.textContent   = onsiteErr;
                    onsiteReasonError.style.display = 'block';
                    onsiteReasonInput.focus();
                    return;
                }
            }
            if (OTHER_REASONS.includes(selectedReason)) {
                const otherErr = validateReasonText(otherInput.value);
                if (otherErr) {
                    otherError.textContent   = otherErr;
                    otherError.style.display = 'block';
                    otherInput.focus();
                    return;
                }
            }

            const now     = getLocalTimestamp();
            const auditor = getAuditorAlias();
            const record  = {
                Title       : auditor + ' – ' + now,
                Auditor     : auditor,
                CaseID      : getQueuedCaseId((getASIN() || '').trim()) || getCaseID(),
                ASIN        : getASIN(),
                Reason      : selectedReason,
                CaseNumber  : CASE_NUMBER_REASONS.includes(selectedReason) ? caseInput.value.trim()         : '',
                SimURL      : SIM_REASONS.includes(selectedReason)         ? simInput.value.trim()          : '',
                Other       : OTHER_REASONS.includes(selectedReason)       ? otherInput.value.trim()        : '',
                QbuzzAiId   : ONSITE_REASONS.includes(selectedReason)      ? qbuzzAiInput.value.trim()      : '',
                OnsiteReason: ONSITE_REASONS.includes(selectedReason)      ? onsiteReasonInput.value.trim() : '',
                Timestamp   : now,
                ScriptVersion: SCRIPT_VERSION,
                // Local-only link to the paired genuine record (if any).
                // Never sent to SharePoint — postItem() only serializes
                // the named fields above, so this is dropped automatically.
                _pairedId   : pairedRecord ? pairedRecord._id : null,
            };

            const recordId = saveRecord(record, false);
            discardQueuedCaseId(record.ASIN); // job done — no longer pending
            // Store the ASIN so attachSummaryListener can find it even after
            // the DOM has changed and getASIN() returns ''.
            _lastSidelinedAsin = (record.ASIN || '').trim();

            closeModal();
            if (originalBtn) {
                originalBtn.removeEventListener('click', sidelineInterceptor);
                delete originalBtn.dataset.slTracked;
                fireReactClick(originalBtn);
            }

            // Every sideline action now opens/reuses the hidden SharePoint
            // sync tab immediately — this is the "trigger SharePoint in the
            // background on every sideline" behaviour requested.
            syncToSharePointBackground(record, recordId);
        });

        radioItems[0].focus();
    }

    // ═══════════════════════════════════════════════════════════════
    // HISTORY MODAL
    // NOTE: the sync-status (✔/✘) column is now the FIRST column in
    // the table — no more scrolling right to check if an entry made
    // it to SharePoint. Audited status is shown as its own column too.
    // ═══════════════════════════════════════════════════════════════
    function buildHistoryModal() {
        const records = getSidelineRecords();

        // Merge display only: a "duplicate-flag" record (e.g. "ASIN
        // already in QBuzz") that is paired (_pairedId) to a genuine
        // record already in this list is folded into that genuine
        // record's row instead of shown separately. Underlying storage
        // and SharePoint sync are both untouched — this only changes
        // what gets rendered in this modal.
        const recordsById = {};
        records.forEach(function (r) { recordsById[r._id] = r; });
        const pairedCounts = {};
        const consumedIds  = {};
        records.forEach(function (r) {
            if (r._pairedId && recordsById[r._pairedId]) {
                pairedCounts[r._pairedId] = (pairedCounts[r._pairedId] || 0) + 1;
                consumedIds[r._id] = true;
            }
        });

        // Also collapse repeat "Sideline due to TPH achievement" entries
        // on the same ASIN into a single row with the same repeat badge
        // treatment as the QBuzz/Stockroom pairing above — display only,
        // underlying storage and SharePoint sync are both untouched.
        const tphGroups = {};
        records.forEach(function (r) {
            if (!TPH_REASONS.includes(r.Reason)) return;
            const asin = (r.ASIN || '').trim();
            if (!asin) return;
            if (!tphGroups[asin]) tphGroups[asin] = [];
            tphGroups[asin].push(r);
        });
        Object.keys(tphGroups).forEach(function (asin) {
            const group = tphGroups[asin];
            if (group.length <= 1) return;
            const primary = group[0]; // keep the earliest occurrence visible
            pairedCounts[primary._id] = (pairedCounts[primary._id] || 0) + (group.length - 1);
            for (let i = 1; i < group.length; i++) consumedIds[group[i]._id] = true;
        });
        const displayRows = records
            .filter(function (r) { return !consumedIds[r._id]; })
            .map(function (r) { return { record: r, pairedCount: pairedCounts[r._id] || 0 }; });

        const overlay = document.createElement('div');
        overlay.style.cssText =
            'position:fixed;top:0;left:0;width:100%;height:100%;' +
            'background:rgba(0,0,0,0.6);z-index:2147483640;' +
            'display:flex;align-items:center;justify-content:center;';

        const modal = document.createElement('div');
        modal.style.cssText =
            'background:#fff;border-radius:12px;overflow:hidden;' +
            'width:780px;max-width:96vw;max-height:85vh;' +
            'box-shadow:0 12px 40px rgba(0,0,0,0.35);' +
            'font-family:Amazon Ember,Arial,sans-serif;display:flex;flex-direction:column;';

        const headerBar = document.createElement('div');
        headerBar.style.cssText =
            'background:linear-gradient(135deg,#0972d3 0%,#044f99 100%);' +
            'padding:18px 28px;color:#fff;display:flex;align-items:center;justify-content:space-between;flex-shrink:0;';

        const headerLeft = document.createElement('div');
        headerLeft.style.cssText = 'display:flex;align-items:center;gap:10px;';
        const headerIcon = document.createElement('span');
        headerIcon.textContent    = '📋';
        headerIcon.style.fontSize = '20px';
        const headerTitle = document.createElement('h2');
        headerTitle.textContent   = 'Sideline History';
        headerTitle.style.cssText = 'margin:0;font-size:18px;font-weight:700;color:#fff;';
        headerLeft.appendChild(headerIcon);
        headerLeft.appendChild(headerTitle);

        const headerDate = document.createElement('span');
        headerDate.textContent   = getToday();
        headerDate.style.cssText = 'font-size:12px;color:rgba(255,255,255,0.75);';

        headerBar.appendChild(headerLeft);
        headerBar.appendChild(headerDate);
        modal.appendChild(headerBar);

        const content = document.createElement('div');
        content.style.cssText = 'overflow-y:auto;flex:1;padding:20px 28px;';

        if (records.length === 0) {
            const empty = document.createElement('div');
            empty.style.cssText = 'text-align:center;padding:40px 0;color:#888;font-size:14px;';
            const emptyIcon = document.createElement('div');
            emptyIcon.style.cssText = 'font-size:36px;margin-bottom:10px;';
            emptyIcon.textContent   = '📭';
            const emptyText = document.createTextNode('No sideline records for today.');
            empty.appendChild(emptyIcon);
            empty.appendChild(emptyText);
            content.appendChild(empty);
        } else {
            const badges = document.createElement('div');
            badges.style.cssText = 'display:flex;gap:8px;flex-wrap:wrap;margin-bottom:16px;';
            const counts = {};
            records.forEach(function (r) { counts[r.Reason] = (counts[r.Reason] || 0) + 1; });
            Object.keys(counts).forEach(function (reason) {
                const color = REASON_COLORS[reason] || '#0972d3';
                const badge = document.createElement('span');
                badge.style.cssText =
                    'padding:4px 10px;border-radius:20px;font-size:12px;font-weight:600;' +
                    'background:' + color + '18;color:' + color + ';border:1px solid ' + color + '44;';
                badge.textContent = (REASON_ICONS[reason] || '') + ' ' + reason + ' × ' + counts[reason];
                badges.appendChild(badge);
            });
            content.appendChild(badges);

            const table = document.createElement('table');
            table.style.cssText = 'width:100%;border-collapse:collapse;font-size:13px;';

            const thead     = document.createElement('thead');
            const headerRow = document.createElement('tr');
            headerRow.style.background = '#f5f7fa';

            // ── Column order: sync-status FIRST (was last in v6.9) ──
            ['✔', '#', 'Time', 'Auditor', 'Case ID', 'ASIN', 'Reason', 'Details', 'Audited'].forEach(function (col) {
                const th = document.createElement('th');
                th.textContent = col;
                th.style.cssText =
                    'text-align:left;padding:9px 11px;border-bottom:2px solid #e0e0e0;' +
                    'color:#444;font-weight:600;white-space:nowrap;font-size:12px;' +
                    'text-transform:uppercase;letter-spacing:0.03em;';
                if (col === '✔') th.style.textAlign = 'center';
                headerRow.appendChild(th);
            });
            thead.appendChild(headerRow);
            table.appendChild(thead);

            const tbody = document.createElement('tbody');
            displayRows.forEach(function (entry, i) {
                const r           = entry.record;
                const pairedCount = entry.pairedCount;
                const tr = document.createElement('tr');
                tr.style.background = i % 2 === 0 ? '#fff' : '#fafbfc';

                const time    = r.Timestamp ? r.Timestamp.replace('T', ' ').slice(0, 19) : '—';
                const details = r.CaseNumber || r.SimURL || r.Other ||
                    ((r.QbuzzAiId || r.OnsiteReason)
                        ? ('QBuzz AI: ' + (r.QbuzzAiId || '—') + (r.OnsiteReason ? ' — ' + r.OnsiteReason : ''))
                        : '') || '—';
                const color   = REASON_COLORS[r.Reason] || '#0972d3';
                const icon    = REASON_ICONS[r.Reason]  || '';

                // When a genuine record (QBuzz/Stockroom) has one or more
                // paired "ASIN already in X" duplicate-flag records folded
                // into it, show a small repeat badge so it's clear this
                // ASIN kept getting re-sidelined for the same reason —
                // without splitting it into extra rows.
                const reasonText = icon + ' ' + (r.Reason || '—') +
                    (pairedCount > 0 ? '  🔁×' + (pairedCount + 1) : '');
                const reasonTitle = pairedCount > 0
                    ? (CASE_NUMBER_REASONS.includes(r.Reason)
                        ? 'Also sidelined as "' + r.Reason + '" duplicate ' + pairedCount +
                          ' more time(s) today — Case Number shared across all entries.'
                        : 'ASIN sidelined for "' + r.Reason + '" ' + pairedCount +
                          ' additional time(s) today (' + (pairedCount + 1) + ' total).')
                    : '';

                // ── Sync-status cell first, everything else follows ──
                const cells = [
                    { isStatus: r._synced ? 'synced' : 'unsynced' },
                    { text: String(i + 1),                  style: 'color:#888;' },
                    { text: time,                            style: 'color:#555;font-size:12px;white-space:nowrap;' },
                    { text: r.Auditor  || '—',              style: 'font-weight:500;' },
                    { text: r.CaseID   || '—',              style: 'font-weight:500;color:#0972d3;' },
                    { text: r.ASIN     || '—',              style: 'font-family:monospace;font-size:12px;' },
                    { text: reasonText,                      style: 'color:' + color + ';font-weight:600;', title: reasonTitle },
                    { text: details,                         style: 'font-size:12px;word-break:break-all;max-width:140px;' },
                    { text: r._audited ? '✅ Audited' : '—', style: r._audited ? 'color:#1d8348;font-weight:600;' : 'color:#aaa;' },
                ];

                cells.forEach(function (cell) {
                    const td = document.createElement('td');
                    td.style.cssText =
                        'padding:9px 11px;border-bottom:1px solid #ebebeb;vertical-align:middle;' + (cell.style || '');
                    if (cell.title) td.title = cell.title;

                    if (cell.isStatus) {
                        td.style.textAlign = 'center';
                        const span = document.createElement('span');
                        span.textContent   = cell.isStatus === 'synced' ? '✔' : '✘';
                        span.title         = cell.isStatus === 'synced' ? 'Synced to SharePoint' : 'Not yet synced';
                        span.style.cssText = 'font-size:16px;font-weight:700;color:' +
                            (cell.isStatus === 'synced' ? '#1d8348' : '#c0392b') + ';';
                        td.appendChild(span);
                    } else {
                        td.textContent = cell.text;
                    }
                    tr.appendChild(td);
                });
                tbody.appendChild(tr);
            });
            table.appendChild(tbody);
            content.appendChild(table);
        }

        modal.appendChild(content);

        const footer = document.createElement('div');
        footer.style.cssText =
            'padding:14px 28px;border-top:1px solid #e8e8e8;' +
            'display:flex;gap:10px;justify-content:flex-end;background:#fafbfc;flex-shrink:0;';

        function makeFooterBtn(label, bg, handler) {
            const btn = document.createElement('button');
            btn.textContent = label;
            btn.setAttribute('data-sl-ignore', '1');
            btn.style.cssText =
                'padding:8px 18px;border-radius:7px;border:none;background:' + bg + ';' +
                'color:#fff;font-size:13px;cursor:pointer;font-weight:600;' +
                'font-family:Amazon Ember,Arial,sans-serif;box-shadow:0 2px 6px rgba(0,0,0,0.15);transition:opacity 0.15s;';
            btn.addEventListener('mouseover', function () { this.style.opacity = '0.88'; });
            btn.addEventListener('mouseout',  function () { this.style.opacity = '1'; });
            btn.addEventListener('click', handler);
            return btn;
        }

        function closeHistory() { overlay.remove(); }

        footer.appendChild(makeFooterBtn('⬇ Download CSV', '#0972d3', downloadCSV));
        footer.appendChild(makeFooterBtn('Close', '#6c757d', closeHistory));
        modal.appendChild(footer);
        overlay.appendChild(modal);
        document.body.appendChild(overlay);

        overlay.addEventListener('click', function (e) { if (e.target === overlay) closeHistory(); });
        document.addEventListener('keydown', function escH(e) {
            if (e.key === 'Escape') { document.removeEventListener('keydown', escH); closeHistory(); }
        });
    }

    // ═══════════════════════════════════════════════════════════════
    // CSV DOWNLOAD
    // ═══════════════════════════════════════════════════════════════
    function downloadCSV() {
        const records = getSidelineRecords();
        if (records.length === 0) { showToast('No records to download.', 'info'); return; }
        const cols = ['_synced', 'Title', 'Auditor', 'CaseID', 'ASIN', 'Reason',
                      'CaseNumber', 'SimURL', 'Other', 'QbuzzAiId', 'OnsiteReason',
                      'Timestamp', '_audited', 'AuditedTimestamp'];
        const csv = [cols.join(',')]
            .concat(records.map(function (r) {
                return cols.map(function (c) {
                    return '"' + String(r[c] || '').replace(/"/g, '""') + '"';
                }).join(',');
            }))
            .join('\n');
        const a    = document.createElement('a');
        a.href     = URL.createObjectURL(new Blob([csv], { type: 'text/csv' }));
        a.download = 'sideline-history-' + getToday() + '.csv';
        a.click();
    }

    // ═══════════════════════════════════════════════════════════════
    // OBSERVER SETUP (leading-edge debounce, 150ms throttle)
    // Fires attachInterceptor() immediately on first mutation, then
    // throttles subsequent checks for 150ms. Prevents the trailing-
    // edge starvation bug where continuous React mutations kept
    // resetting the old 500ms timer indefinitely.
    // ═══════════════════════════════════════════════════════════════
    function setupObserver() {
        let throttleTimer = null;
        observer = new MutationObserver(function () {
            captureCaseIdForCurrentAsin();
            if (throttleTimer) return;
            if (!document.getElementById('sl-modal-overlay')) {
                attachInterceptor();
                attachSummaryListener();
                attachSubmitListeners();
            }
            throttleTimer = setTimeout(function () {
                throttleTimer = null;
            }, 150);
        });
        observer.observe(document.body, { childList: true, subtree: true });
    }

    // ═══════════════════════════════════════════════════════════════
    // NAVIGATION LISTENER
    // ═══════════════════════════════════════════════════════════════
    function setupNavigationListener() {
        function onSPANavigation() {
            setTimeout(attachInterceptor, 500);
            setTimeout(attachInterceptor, 1500);
            setTimeout(attachInterceptor, 3000);
            setTimeout(attachSummaryListener, 500);
            setTimeout(attachSummaryListener, 1500);
            setTimeout(attachSummaryListener, 3000);
            setTimeout(attachSubmitListeners, 500);
            setTimeout(attachSubmitListeners, 1500);
            setTimeout(attachSubmitListeners, 3000);
            setTimeout(captureCaseIdForCurrentAsin, 500);
            setTimeout(captureCaseIdForCurrentAsin, 1500);
            setTimeout(captureCaseIdForCurrentAsin, 3000);
        }

        const _pushState = history.pushState.bind(history);
        history.pushState = function () {
            _pushState.apply(history, arguments);
            onSPANavigation();
        };

        const _replaceState = history.replaceState.bind(history);
        history.replaceState = function () {
            _replaceState.apply(history, arguments);
            onSPANavigation();
        };

        window.addEventListener('popstate', onSPANavigation);
    }

    // ═══════════════════════════════════════════════════════════════
    // FALLBACK INTERVAL
    // ═══════════════════════════════════════════════════════════════
    function setupFallbackInterval() {
        setInterval(function () {
            if (!document.getElementById('sl-modal-overlay')) {
                const btn = getSidelineButton();
                if (btn && btn.dataset.slTracked !== '1') {
                    attachInterceptor();
                    console.log('[SidelineTracker] Fallback interval re-attached interceptor.');
                }
                attachSummaryListener();
                attachSubmitListeners();
                captureCaseIdForCurrentAsin();
            }
        }, 3000);
    }

    // ═══════════════════════════════════════════════════════════════
    // CONTROL BAR — Start Shift / Morning Check-in intentionally
    // removed (matches Chrome extension v7.4+, which dropped it as
    // obsolete once the per-write hidden-tab sync architecture landed).
    // ═══════════════════════════════════════════════════════════════
    function buildControlBar() {
        const bar = document.createElement('div');
        bar.style.cssText =
            'position:fixed;bottom:16px;left:50%;transform:translateX(-50%);' +
            'z-index:2147483630;display:flex;align-items:center;gap:8px;';

        const histBtn = document.createElement('button');
        histBtn.id = 'sl-history-btn';
        histBtn.setAttribute('data-sl-ignore', '1');
        histBtn.textContent = '📋 Sideline History (0)';
        histBtn.style.cssText =
            'padding:8px 16px;border-radius:20px;border:none;' +
            'background:linear-gradient(135deg,#0972d3 0%,#044f99 100%);' +
            'color:#fff;font-size:12px;cursor:pointer;font-weight:600;' +
            'font-family:Amazon Ember,Arial,sans-serif;box-shadow:0 3px 10px rgba(9,114,211,0.4);' +
            'transition:opacity 0.15s,box-shadow 0.15s;';
        histBtn.addEventListener('mouseover', function () {
            this.style.opacity   = '0.9';
            this.style.boxShadow = '0 4px 14px rgba(9,114,211,0.55)';
        });
        histBtn.addEventListener('mouseout', function () {
            this.style.opacity   = '1';
            this.style.boxShadow = '0 3px 10px rgba(9,114,211,0.4)';
        });
        histBtn.addEventListener('click', buildHistoryModal);

        bar.appendChild(histBtn);
        document.body.appendChild(bar);
        updateHistoryButton();
    }

    // ═══════════════════════════════════════════════════════════════
    // AUTO UPDATE CHECK — reads @version from the published script on
    // GitHub (on load + every few hours) and shows a banner when a newer
    // version exists. The script can't replace itself: "Update now"
    // opens the file so Tampermonkey shows its install/update page.
    // ═══════════════════════════════════════════════════════════════
    const UPDATE_CHECK_EVERY_MS = 3 * 60 * 60 * 1000; // 3 hours
    const UPDATE_DISMISS_KEY    = 'sidelineTrackerUpdateDismissed';

    function parseVersion(v) {
        const m = String(v || '').trim().match(/^(\d+(?:\.\d+)*)(?:-ff(\d+))?/);
        if (!m) return null;
        return { parts: m[1].split('.').map(Number), ff: m[2] ? Number(m[2]) : 0 };
    }

    function isNewerVersion(remote, local) {
        const a = parseVersion(remote), b = parseVersion(local);
        if (!a || !b) return false;
        const len = Math.max(a.parts.length, b.parts.length);
        for (let i = 0; i < len; i++) {
            const x = a.parts[i] || 0, y = b.parts[i] || 0;
            if (x !== y) return x > y;
        }
        return a.ff > b.ff;
    }

    function showUpdateBanner(remoteVersion) {
        if (document.getElementById('sl-update-banner')) return;
        if (localStorage.getItem(UPDATE_DISMISS_KEY) === remoteVersion) return;

        const banner = document.createElement('div');
        banner.id = 'sl-update-banner';
        banner.setAttribute('data-sl-ignore', '1');
        banner.style.cssText =
            'position:fixed;top:16px;left:50%;transform:translateX(-50%);z-index:2147483646;' +
            'display:flex;align-items:center;gap:10px;padding:10px 16px;border-radius:8px;' +
            'background:#d68910;color:#fff;font-size:13px;font-family:Amazon Ember,Arial,sans-serif;' +
            'box-shadow:0 4px 12px rgba(0,0,0,0.3);';

        const text = document.createElement('span');
        text.textContent = '⬆️ Sideline Tracker v' + remoteVersion + ' is available (you have v' + SCRIPT_VERSION + ').';

        const btnStyle = 'padding:5px 12px;border-radius:14px;border:none;cursor:pointer;font-weight:600;font-size:12px;';
        const updateBtn = document.createElement('button');
        updateBtn.setAttribute('data-sl-ignore', '1');
        updateBtn.textContent = 'Update now';
        updateBtn.style.cssText = btnStyle + 'background:#fff;color:#d68910;';
        updateBtn.addEventListener('click', function () {
            window.open(UPDATE_URL, '_blank');
            showToast('Click "Update" in Tampermonkey, then reload Workbench.', 'info', 8000);
        });

        const laterBtn = document.createElement('button');
        laterBtn.setAttribute('data-sl-ignore', '1');
        laterBtn.textContent = 'Later';
        laterBtn.style.cssText = btnStyle + 'background:transparent;color:#fff;border:1px solid #fff;';
        laterBtn.addEventListener('click', function () {
            localStorage.setItem(UPDATE_DISMISS_KEY, remoteVersion);
            banner.remove();
        });

        banner.appendChild(text);
        banner.appendChild(updateBtn);
        banner.appendChild(laterBtn);
        document.body.appendChild(banner);
    }

    function checkForUpdate() {
        if (!UPDATE_URL) return; // no published URL configured for this build
        fetch(UPDATE_URL + '?t=' + Date.now(), { cache: 'no-store' })
            .then(function (res) { return res.ok ? res.text() : Promise.reject('HTTP_' + res.status); })
            .then(function (text) {
                const m = text.match(/@version\s+(\S+)/);
                if (!m) return;
                const remote = m[1];
                if (isNewerVersion(remote, SCRIPT_VERSION)) {
                    console.log('[SidelineTracker] Update available:', remote, '(current', SCRIPT_VERSION + ')');
                    showUpdateBanner(remote);
                } else {
                    console.log('[SidelineTracker] Up to date (v' + SCRIPT_VERSION + ').');
                }
            })
            .catch(function (e) {
                console.warn('[SidelineTracker] Update check failed:', e);
            });
    }

    function setupAutoUpdateCheck() {
        setTimeout(checkForUpdate, 10000);
        setInterval(checkForUpdate, UPDATE_CHECK_EVERY_MS);
    }

    // ═══════════════════════════════════════════════════════════════
    // INIT
    // ═══════════════════════════════════════════════════════════════
    function init() {
        dailyReset();
        checkVersionUpdate();
        buildControlBar();
        setupObserver();
        setupNavigationListener();
        setupFallbackInterval();
        attachInterceptor();
        attachSummaryListener();
        attachSubmitListeners();
        captureCaseIdForCurrentAsin();
        setTimeout(captureCaseIdForCurrentAsin, 1500);
        setTimeout(captureCaseIdForCurrentAsin, 4000);
        setupAutoUpdateCheck();
        setTimeout(retryUnsyncedRecords, 5000);
        setTimeout(retryVerifyFailedRecords, 8000);
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init);
    } else {
        init();
    }

})();
