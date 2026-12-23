(() => {
    'use strict';

    const STATE_KEY = '_studyTimer';
    const DISPLAY_KEY = '_studyTimerDisplay';
    const SPEECH_DIAGNOSTICS_KEY = '_studyTimerSpeechDiagnostics';
    const AUDIO_MIX_KEY = '_studyTimerAudioMix';
    const LOCK_NAME = 'study-timer-state';
    const MARGIN = 12;
    const REMINDER_GRACE = 1000;
    const HIDDEN_REMINDER_DELAY = 500;
    const REFRESH_INTERVAL = 250;
    const MAX_SPEECH_DIAGNOSTICS = 80;
    const isAppleMobile = /iPad|iPhone|iPod/.test(navigator.userAgent) ||
        (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
    let lastRefreshAt = 0;
    let observedSince = Date.now();
    const timerUtterances = new Set();
    let speechInitializationAttempted = false;
    let speechDiagnostics = [];
    let speechDiagnosticsStorageAvailable = true;
    let audioMixEnabled = readAudioMixPreference();
    let originalAudioSessionType = null;

    function initialState() {
        return {
            items: [],
            enabled: false,
            status: 'idle',
            currentId: null,
            endAt: 0,
            remaining: 0,
            announce: false,
            reminderProgress: {}
        };
    }

    let state = initialState();
    let storedState = null;
    let needsStateMigration = false;

    function readState() {
        try {
            const raw = localStorage.getItem(STATE_KEY);
            if (raw !== storedState) {
                const saved = raw ? JSON.parse(raw) : null;
                state = saved && Array.isArray(saved.items) ? saved : initialState();
                state.reminderProgress ??= {};
                if (state.status === 'complete' && state.currentId === null) {
                    state.currentId = state.items[state.items.length - 1]?.id ?? null;
                }
                needsStateMigration = typeof state.enabled !== 'boolean' ||
                    (state.enabled === false && state.status !== 'idle');
                state.enabled = state.enabled === true;
                if (!state.enabled && needsStateMigration) resetTimer(state, Date.now());
                storedState = raw;
            }
        } catch (error) {
            console.warn('無法讀取排程計時器', error);
        }
        return state;
    }

    function writeState(next) {
        state = next;
        try {
            const raw = JSON.stringify(next);
            localStorage.setItem(STATE_KEY, raw);
            storedState = raw;
            needsStateMigration = false;
        } catch (error) {
            console.warn('無法儲存排程計時器', error);
        }
    }

    function readDisplay() {
        try {
            const saved = JSON.parse(localStorage.getItem(DISPLAY_KEY));
            if (saved && Number.isFinite(saved.x) && Number.isFinite(saved.y)) {
                return { x: saved.x, y: saved.y, expanded: Boolean(saved.expanded) };
            }
        } catch (error) {
            console.warn('無法讀取計時器位置', error);
        }
        return { x: 0, y: 1, expanded: false };
    }

    let display = readDisplay();

    function saveDisplay() {
        try {
            localStorage.setItem(DISPLAY_KEY, JSON.stringify(display));
        } catch (error) {
            console.warn('無法儲存計時器位置', error);
        }
    }

    function currentIndex(timer) {
        return timer.items.findIndex(item => item.id === timer.currentId);
    }

    function remainingTime(timer, now = Date.now()) {
        return timer.status === 'running'
            ? Math.max(0, timer.endAt - now)
            : Math.max(0, timer.remaining);
    }

    function formatTime(milliseconds) {
        const seconds = Math.ceil(milliseconds / 1000);
        const minutes = Math.floor(seconds / 60);
        return String(minutes).padStart(2, '0') + ':' + String(seconds % 60).padStart(2, '0');
    }

    function selectItem(timer, index, startAt, status) {
        const item = timer.items[index];
        timer.currentId = item.id;
        timer.status = status;
        timer.remaining = item.duration;
        timer.endAt = status === 'running' ? startAt + item.duration : 0;
        timer.announce = status === 'running' || status === 'paused';
        timer.reminderProgress = {};
    }

    function complete(timer) {
        timer.status = 'complete';
        timer.endAt = 0;
        timer.remaining = 0;
        timer.announce = true;
    }

    function clearSelection(timer) {
        Object.assign(timer, initialState(), { items: timer.items, enabled: timer.enabled });
    }

    function resetTimer(timer, now) {
        const index = currentIndex(timer);
        if (index < 0) clearSelection(timer);
        else selectItem(timer, index, now, 'idle');
    }

    // 以原本的截止時間接續下一項，背景分頁或關閉後重新開啟也不會累積誤差。
    function advanceElapsed(timer, now) {
        if (!timer.enabled || timer.status !== 'running' || timer.endAt > now) return false;

        let index = currentIndex(timer);
        while (timer.status === 'running' && timer.endAt <= now) {
            index++;
            if (index >= timer.items.length) {
                complete(timer);
            } else {
                selectItem(timer, index, timer.endAt, 'running');
            }
        }
        return true;
    }

    function readSpeechDiagnostics() {
        if (!speechDiagnosticsStorageAvailable) return speechDiagnostics;
        try {
            const saved = JSON.parse(localStorage.getItem(SPEECH_DIAGNOSTICS_KEY));
            if (Array.isArray(saved)) speechDiagnostics = saved;
        } catch (error) {
            // 無法讀取本機儲存空間時，仍可查看本頁紀錄。
            speechDiagnosticsStorageAvailable = false;
        }
        return speechDiagnostics;
    }

    function recordSpeechDiagnostic(message) {
        speechDiagnostics = [...readSpeechDiagnostics(),
            `${new Date().toISOString()} ${location.pathname} ${message}`].slice(-MAX_SPEECH_DIAGNOSTICS);
        try {
            if (speechDiagnosticsStorageAvailable) {
                localStorage.setItem(SPEECH_DIAGNOSTICS_KEY, JSON.stringify(speechDiagnostics));
            }
        } catch (error) {
            // 紀錄失敗不可影響計時與發音。
            speechDiagnosticsStorageAvailable = false;
        }
        renderSpeechDiagnostics();
    }

    function readAudioMixPreference() {
        try {
            return localStorage.getItem(AUDIO_MIX_KEY) === 'true';
        } catch (error) {
            return false;
        }
    }

    function audioSessionStatus() {
        const session = navigator.audioSession;
        return session ? `audioSession=${session.type}/${session.state}` : 'audioSession=unsupported';
    }

    function applyAudioMix(timerEnabled) {
        const session = navigator.audioSession;
        if (!session) return;
        const shouldMix = timerEnabled && audioMixEnabled;
        if (shouldMix === (originalAudioSessionType !== null)) return;
        try {
            if (shouldMix) {
                const previousType = session.type;
                session.type = 'ambient';
                if (session.type !== 'ambient') throw new Error('無法設定 ambient');
                originalAudioSessionType = previousType;
            } else {
                if (session.type === 'ambient') session.type = originalAudioSessionType;
                originalAudioSessionType = null;
            }
            recordSpeechDiagnostic(`混音模式 ${shouldMix ? '開啟' : '關閉'} ${audioSessionStatus()}`);
        } catch (error) {
            recordSpeechDiagnostic(`混音模式設定失敗 ${error.message} ${audioSessionStatus()}`);
        }
    }

    function speechStatus(synthesis) {
        return `active=${navigator.userActivation?.isActive ?? 'unknown'} hidden=${document.hidden} ` +
            `speaking=${synthesis.speaking} pending=${synthesis.pending} paused=${synthesis.paused} ${audioSessionStatus()}`;
    }

    function speak(text, initialize = false) {
        const synthesis = window.speechSynthesis || window.webkitSpeechSynthesis;
        const Utterance = window.SpeechSynthesisUtterance || window.webkitSpeechSynthesisUtterance;
        if (!text && !initialize) return;
        const label = initialize ? '初始化' : '排程播報';
        if (!synthesis || !Utterance) {
            recordSpeechDiagnostic(`${label} 語音 API 不支援`);
            return;
        }

        const utterance = new Utterance(text);
        utterance.lang = /[\u3400-\u9fff]/.test(text) ? 'zh-TW' : 'en-US';
        if (initialize) utterance.volume = 0;
        const description = `${label} ${utterance.lang} (${text.length} 字)`;
        timerUtterances.add(utterance);
        const timeout = setTimeout(() => {
            recordSpeechDiagnostic(`${description} 4 秒內未開始 ${speechStatus(synthesis)}`);
            if (!synthesis.speaking && !synthesis.pending) timerUtterances.delete(utterance);
        }, 4000);
        const forget = () => {
            clearTimeout(timeout);
            timerUtterances.delete(utterance);
        };
        utterance.addEventListener('start', () => {
            clearTimeout(timeout);
            recordSpeechDiagnostic(`${description} start ${audioSessionStatus()}`);
        }, { once: true });
        utterance.addEventListener('end', () => {
            forget();
            recordSpeechDiagnostic(`${description} end ${audioSessionStatus()}`);
        }, { once: true });
        utterance.addEventListener('error', event => {
            forget();
            recordSpeechDiagnostic(`${description} error=${event.error ?? 'unknown'}`);
        }, { once: true });
        try {
            recordSpeechDiagnostic(`${description} speak() ${speechStatus(synthesis)}`);
            synthesis.speak(utterance);
        } catch (error) {
            forget();
            recordSpeechDiagnostic(`${description} exception=${error.name}: ${error.message}`);
        }
    }

    function initializeSpeech(event) {
        if (!isAppleMobile || speechInitializationAttempted || !event.isTrusted || !readState().enabled) return;
        // iPad 的首次 speak() 必須在使用者點擊時同步呼叫，早於非同步的排程鎖定。
        speechInitializationAttempted = true;
        speak('', true);
    }

    function stopTimerSpeech() {
        if (!timerUtterances.size) return;
        timerUtterances.clear();
        const synthesis = window.speechSynthesis || window.webkitSpeechSynthesis;
        synthesis?.cancel();
    }

    function currentReminders(timer) {
        return timer.items[currentIndex(timer)]?.reminders ?? [];
    }

    function dueReminder(timer, reminder, remaining) {
        const progress = timer.reminderProgress[reminder.id];
        if (reminder.type === 'interval') {
            // 以已計時的長度計算最近一個間隔，暫停期間不影響觸發時間。
            const duration = timer.items[currentIndex(timer)].duration;
            const occurrence = Math.floor((duration - remaining) / reminder.at);
            const elapsed = occurrence * reminder.at;
            if (!Number.isFinite(occurrence) || occurrence < 1 || elapsed >= duration ||
                (progress?.interval === reminder.at && progress.occurrence >= occurrence)) return null;
            return {
                remaining: duration - elapsed,
                progress: { interval: reminder.at, occurrence }
            };
        }
        if (progress === true || progress === reminder.at || reminder.at < remaining) return null;
        return { remaining: reminder.at, progress: reminder.at };
    }

    // 暫停或編輯提醒時，只記錄已經經過的提醒時間點。
    function skipPassedReminders(timer, remaining) {
        for (const reminder of currentReminders(timer)) {
            const due = dueReminder(timer, reminder, remaining);
            if (due) timer.reminderProgress[reminder.id] = due.progress;
        }
    }

    function reminderAction(timer, reminder, now) {
        const due = dueReminder(timer, reminder, remainingTime(timer, now));
        if (!due) return null;
        const dueAt = timer.endAt - due.remaining;
        const lateBy = now - dueAt;
        if (lateBy < 0) return null;
        if (lateBy > REMINDER_GRACE) return { action: 'skip', dueAt, progress: due.progress };
        // 新開啟或重新喚醒的頁面不補播已經錯過的提醒。
        // 短暫等待其他仍持續計時的分頁接手播報。
        if (dueAt < observedSince || now - lastRefreshAt > REMINDER_GRACE + 2 * REFRESH_INTERVAL ||
            (document.hidden && lateBy < HIDDEN_REMINDER_DELAY)) return null;
        return {
            action: 'speak',
            dueAt,
            progress: reminder.type === 'interval' ? due.progress : true
        };
    }

    function processReminders(timer, now, announcements) {
        if (!timer.enabled || timer.status !== 'running') return false;
        const actions = currentReminders(timer)
            .map(reminder => ({ reminder, due: reminderAction(timer, reminder, now) }))
            .filter(({ due }) => due !== null)
            .sort((a, b) => a.due.dueAt - b.due.dueAt);
        for (const { reminder, due } of actions) {
            timer.reminderProgress[reminder.id] = due.progress;
            if (due.action === 'speak') announcements.push(reminder.text);
        }
        return actions.length > 0;
    }

    // 只在狀態轉換時寫入 localStorage；支援 Web Locks 的瀏覽器會跨分頁序列化轉換。
    function updateState(change = () => false) {
        const update = () => {
            const latest = readState();
            const next = { ...latest, items: [...latest.items], reminderProgress: { ...latest.reminderProgress } };
            const now = Date.now();
            const elapsed = advanceElapsed(next, now);
            const changed = change(next, now);

            const announcements = [];
            const announce = next.enabled && next.announce && (next.status === 'running' || next.status === 'complete');
            if (announce) {
                if (next.status === 'complete') {
                    announcements.push('排程已完成');
                } else {
                    const item = next.items[currentIndex(next)];
                    if (item?.speakTitle !== false && item?.title) announcements.push(item.title);
                }
                next.announce = false;
            }

            const remindersChanged = processReminders(next, now, announcements);
            if (needsStateMigration || elapsed || changed || remindersChanged || announce) writeState(next);
            render();
            for (const announcement of announcements) speak(announcement);
            return changed;
        };

        if (navigator.locks?.request) {
            return navigator.locks.request(LOCK_NAME, update);
        }
        return Promise.resolve(update());
    }

    const icons = {
        play: '<path d="M7 4v16l13-8z" fill="currentColor" stroke="none"/>',
        pause: '<path d="M6 4h4v16H6zM14 4h4v16h-4z" fill="currentColor" stroke="none"/>',
        stop: '<rect x="5" y="5" width="14" height="14" rx="1.5" fill="currentColor" stroke="none"/>',
        edit: '<path d="M4 20l4.5-1 12-12-4-4-12 12L4 20zM14.5 5.5l4 4"/>',
        remove: '<path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13M10 11v5M14 11v5"/>',
        close: '<path d="m6 6 12 12M18 6 6 18"/>',
        copy: '<rect x="8" y="8" width="12" height="12" rx="2"/><path d="M16 8V6a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h2"/>',
        speaker: '<path d="M3 9h4l5-4v14l-5-4H3zM16 8a6 6 0 0 1 0 8"/>',
        speakerMuted: '<path d="M3 9h4l5-4v14l-5-4H3zM16 9l5 6M21 9l-5 6"/>',
        grip: '<path d="M9 5h.01M15 5h.01M9 12h.01M15 12h.01M9 19h.01M15 19h.01" stroke-width="3.5"/>',
        expand: '<path d="m6 15 6-6 6 6"/>',
        collapse: '<path d="m6 9 6 6 6-6"/>'
    };

    function icon(name) {
        return `<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" focusable="false">${icons[name]}</svg>`;
    }

    const host = document.createElement('div');
    host.id = 'study-timer';
    host.hidden = true;
    const root = host.attachShadow({ mode: 'open' });
    root.innerHTML = `
        <style>
            :host {
                position: fixed;
                z-index: 10050;
                display: block;
                font: 24px/1.4 system-ui, sans-serif;
                color: #f1f3ff;
                color-scheme: dark;
                max-width: var(--available-width, calc(100vw - 24px));
            }
            :host([hidden]) { display: none !important; }
            *, *::before, *::after { box-sizing: border-box; }
            [hidden] { display: none !important; }
            button, input, textarea, select { font: inherit; }
            button {
                display: inline-flex;
                align-items: center;
                justify-content: center;
                color: inherit;
                background: #41415b;
                border: 1px solid #555570;
                border-radius: 7px;
                padding: 7px 10px;
                min-height: 36px;
                cursor: pointer;
            }
            button:hover:not(:disabled) { background: #525270; }
            button:disabled { opacity: .42; cursor: default; }
            button:focus-visible, input:focus-visible, textarea:focus-visible, select:focus-visible {
                outline: 2px solid #b8c3ff;
                outline-offset: 2px;
            }
            .timer {
                width: 500px;
                max-width: 100%;
                max-height: calc(100vh - 24px);
                max-height: calc(100dvh - 24px);
                max-height: var(--available-height, calc(100dvh - 24px));
                display: flex;
                flex-direction: column;
                overflow: hidden;
                background: #2d2d45;
                border: 1px solid #666c9c;
                border-radius: 13px;
                box-shadow: 0 5px 18px #0006;
            }
            .timer.expanded { width: 520px; }
            .header { display: flex; align-items: center; flex: none; gap: 8px; padding: 8px; }
            .grip {
                display: grid;
                place-items: center;
                flex: none;
                align-self: stretch;
                width: 24px;
                padding: 0;
                border: none;
                border-radius: 7px;
                background: #35354d;
                color: #b9bcd2;
                cursor: grab;
                touch-action: none;
                user-select: none;
            }
            .grip:active { cursor: grabbing; }
            .summary {
                display: flex;
                align-items: center;
                justify-content: space-between;
                flex: 1;
                min-width: 0;
                gap: 8px;
            }
            .title {
                flex: 1;
                min-width: 0;
                overflow: hidden;
                text-overflow: ellipsis;
                white-space: nowrap;
                font-size: 34px;
                font-weight: 700;
            }
            .time { font-size: 34px; line-height: 1.2; font-weight: 700; font-variant-numeric: tabular-nums; white-space: nowrap; }
            .timer[data-status="running"] .time { color: #b5c3ff; }
            .timer[data-status="complete"] .time { color: #a5e3b4; }
            .controls { flex: none; display: flex; gap: 16px; align-items: center; }
            .icon-button { width: 44px; min-height: 44px; padding: 0; flex: none; }
            .icon-button svg, .grip svg { display: block; flex: none; pointer-events: none; }
            .controls .icon-button svg { width: 24px; height: 24px; }
            .toggle { border-color: transparent; background: transparent; color: #c1c5e4; }
            .panel { overflow-y: auto; overscroll-behavior: contain; padding: 8px; border-top: 1px solid #555570; }
            .primary { background: #5967c8; border-color: #7785ec; font-weight: 600; }
            .primary:hover:not(:disabled) { background: #6878d8; }
            .section { display: grid; grid-template-columns: 1fr 1fr auto; gap: 8px; margin-top: 8px; }
            .section button { padding: 5px 9px; min-height: 44px; }
            .section .add { width: 44px; padding: 0; }
            .items { list-style: none; padding: 0; margin: 0; display: grid; gap: 5px; }
            .empty { color: #b9bcd2; padding: 12px 0; margin: 0; text-align: center; }
            .item {
                display: grid;
                grid-template-columns: 24px minmax(0, 1fr) auto;
                align-items: center;
                gap: 8px;
                border: 1px solid #51516c;
                border-radius: 8px;
                padding: 4px;
                cursor: pointer;
            }
            .item:hover { border-color: #72779d; }
            .item.current { border-color: #8e9bf5; background: #3b4168; }
            .item.drop-target { outline: 2px solid #b8c3ff; }
            .item-select {
                display: flex;
                align-items: center;
                justify-content: space-between;
                gap: 5px;
                min-width: 0;
                background: transparent;
                border: 0;
                padding: 3px 1px;
                text-align: left;
            }
            .item-select:hover:not(:disabled) { background: transparent; }
            .item-title { min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
            .duration { color: #d1d4e7; font-variant-numeric: tabular-nums; white-space: nowrap; }
            .item-actions { display: flex; gap: 8px; }
            .item .icon-button { color: #d3d6ec; }
            .item .icon-button svg { width: 22px; height: 22px; }
            .item .row-grip { touch-action: none; cursor: grab; width: 24px; background: transparent; border-color: transparent; }
            .row-grip:active { cursor: grabbing; }
            .editor {
                position: fixed;
                inset: auto;
                left: var(--editor-center-x, 50vw);
                top: var(--editor-center-y, 50vh);
                transform: translate(-50%, -50%);
                width: min(680px, var(--available-width, calc(100vw - 24px)));
                max-width: none;
                max-height: var(--available-height, calc(100vh - 24px));
                margin: 0;
                padding: 16px;
                overflow: auto;
                overscroll-behavior: contain;
                color: inherit;
                background: #35354d;
                border: 1px solid #666c9c;
                border-radius: 13px;
                box-shadow: 0 5px 18px #0006;
            }
            .editor::backdrop { background: #0008; }
            .editor-title { font-size: 28px; margin: 0 0 12px; }
            .form {
                display: grid;
                gap: 12px;
                margin: 0;
            }
            input, textarea, select {
                color: #fff;
                border: 1px solid #666680;
                background: #222236;
                border-radius: 6px;
                padding: 8px;
                min-width: 0;
                width: 100%;
            }
            textarea { resize: vertical; }
            .schedule-fields {
                display: grid;
                grid-template-columns: minmax(0, 1fr) auto;
                align-items: center;
                gap: 8px;
            }
            .title-field { display: flex; align-items: center; gap: 8px; min-width: 0; }
            .title-speech[aria-pressed="true"] { color: #b5c3ff; }
            .title-speech[aria-pressed="false"] { color: #b9bcd2; }
            .duration-inputs {
                display: grid;
                grid-template-columns: 104px auto 72px;
                align-items: center;
                gap: 4px;
            }
            .duration-inputs input {
                padding-inline: 4px;
                text-align: center;
                font-variant-numeric: tabular-nums;
            }
            .duration-inputs input::-webkit-inner-spin-button { opacity: 1; }
            .duration-inputs.touch-steppers {
                grid-template-columns: minmax(0, 140px) auto minmax(0, 108px);
            }
            .number-stepper { display: flex; min-width: 0; align-items: stretch; }
            .number-stepper input {
                appearance: textfield;
                -moz-appearance: textfield;
                border-radius: 6px 0 0 6px;
            }
            .number-stepper input::-webkit-inner-spin-button,
            .number-stepper input::-webkit-outer-spin-button { -webkit-appearance: none; margin: 0; }
            .stepper-buttons { flex: none; display: grid; }
            .stepper-buttons button {
                width: 40px;
                min-height: 34px;
                padding: 0;
                font-size: 18px;
                line-height: 1;
                border-radius: 0 6px 0 0;
            }
            .stepper-buttons button + button { border-radius: 0 0 6px 0; }
            .form-actions { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }
            .reminder-section { min-width: 0; padding: 8px 0 0; margin: 4px 0 0; border: 0; border-top: 1px solid #666680; }
            .reminder-section legend { font-weight: 600; padding-right: 8px; }
            .reminders { display: grid; gap: 8px; }
            .reminder-row {
                display: grid;
                grid-template-columns: 124px auto minmax(0, 1fr) auto;
                align-items: center;
                gap: 8px;
                padding: 8px;
                border: 1px solid #666680;
                border-radius: 7px;
            }
            .reminder-type { padding-inline: 4px; }
            .reminder-row textarea { resize: none; white-space: pre; overflow: hidden; }
            .reminder-add {
                width: 36px;
                min-height: 36px;
                padding: 0;
                margin-left: 6px;
                vertical-align: middle;
            }
            @media (max-width: 640px) {
                .reminder-row { grid-template-columns: minmax(0, 1fr) auto auto; }
                .reminder-row .duration-inputs { grid-column: 2 / -1; }
                .reminder-row textarea { grid-column: 1 / 3; }
            }
            @media (max-width: 440px) {
                .reminder-row { grid-template-columns: minmax(0, 1fr) auto; }
                .reminder-type, .reminder-row .duration-inputs { grid-column: 1 / -1; }
                .reminder-row textarea { grid-column: 1; }
            }
            @media (max-width: 524px) {
                .header { display: grid; grid-template-columns: 24px minmax(0, 1fr) auto; }
                .grip { grid-row: span 2; }
                .summary { display: contents; }
                .title { grid-column: 2 / -1; }
                .time { grid-column: 2; }
                .controls { gap: 8px; }
                .item-select { flex-direction: column; align-items: flex-start; gap: 0; }
                .item-title { max-width: 100%; }
                .schedule-fields { grid-template-columns: minmax(0, 1fr); }
            }
            @media (max-width: 380px) {
                .header { grid-template-columns: 24px minmax(0, 1fr); }
                .grip { grid-row: span 3; }
                .controls { grid-column: 2; justify-content: flex-end; }
                .item-actions { grid-column: 2 / -1; justify-content: flex-end; }
                .panel { padding: 4px; }
                .editor, .reminder-row { padding: 8px; }
            }
            .speech-diagnostics { display: grid; gap: 8px; margin-top: 8px; font-size: 18px; }
            .speech-diagnostics textarea { font: 14px/1.4 ui-monospace, monospace; }
            .speech-diagnostics-status { margin: 0; color: #d1d4e7; }
            .error { color: #ffc2c2; font-size: 20px; margin: 0; }
        </style>
        <section class="timer" aria-label="排程計時器">
            <div class="header">
                <div class="grip" title="拖曳計時器位置" aria-hidden="true">${icon('grip')}</div>
                <div class="summary">
                    <span class="title">未選取排程</span>
                    <span class="time">00:00</span>
                </div>
                <div class="controls">
                    <button type="button" class="primary icon-button" data-action="toggle" title="播放" aria-label="播放">${icon('play')}</button>
                    <button type="button" class="icon-button" data-action="stop" title="停止" aria-label="停止">${icon('stop')}</button>
                    <button class="toggle icon-button" type="button" aria-label="展開排程清單" title="展開排程清單" aria-expanded="false" aria-controls="timer-panel">${icon('expand')}</button>
                </div>
            </div>
            <div class="panel" id="timer-panel" hidden>
                <ol class="items" aria-label="排程清單"></ol>
                <p class="empty">尚未新增排程</p>
                <div class="section">
                    <button type="button" class="close-timer">關閉</button>
                    <button type="button" class="speech-diagnostics-toggle" aria-label="語音診斷" aria-expanded="false" aria-controls="speech-diagnostics">診斷</button>
                    <button type="button" class="add" aria-label="新增排程" title="新增排程">＋</button>
                </div>
                <div class="speech-diagnostics" id="speech-diagnostics" hidden>
                    <textarea class="speech-diagnostics-log" aria-label="語音診斷紀錄" rows="8" readonly spellcheck="false"></textarea>
                    <button type="button" class="speech-diagnostics-copy">複製紀錄</button>
                    <p class="speech-diagnostics-status" role="status"></p>
                </div>
            </div>
        </section>
        <dialog class="editor" aria-labelledby="editor-title">
            <h2 class="editor-title" id="editor-title">新增排程</h2>
            <form class="form">
                <div class="schedule-fields">
                    <div class="title-field">
                        <input name="title" type="text" required maxlength="120" aria-label="排程標題" placeholder="排程標題">
                        <button type="button" class="title-speech icon-button" aria-label="朗讀排程標題" aria-pressed="true">${icon('speaker')}</button>
                    </div>
                    <div class="duration-inputs">
                        <input name="minutes" type="number" min="0" max="9999" step="1" inputmode="numeric" aria-label="排程分鐘" required value="05">
                        <span aria-hidden="true">:</span>
                        <input name="seconds" type="number" min="0" max="59" step="1" inputmode="numeric" aria-label="排程秒數" required value="00">
                    </div>
                </div>
                <fieldset class="reminder-section">
                    <legend>語音提醒<button type="button" class="reminder-add" aria-label="新增提醒" title="新增提醒">＋</button></legend>
                    <div class="reminders"></div>
                </fieldset>
                <p class="error" role="alert" hidden></p>
                <div class="form-actions">
                    <button class="primary" type="submit">儲存</button>
                    <button type="button" class="cancel">取消</button>
                </div>
            </form>
        </dialog>
    `;
    document.body.appendChild(host);

    const timer = root.querySelector('.timer');
    const panel = root.querySelector('.panel');
    const toggle = root.querySelector('.toggle');
    const title = root.querySelector('.title');
    const time = root.querySelector('.time');
    const items = root.querySelector('.items');
    const editor = root.querySelector('.editor');
    const editorTitle = root.querySelector('.editor-title');
    const form = root.querySelector('.form');
    const titleSpeech = root.querySelector('.title-speech');
    const homeToggle = document.getElementById('studyTimerToggle');
    const homeMixCheckbox = document.getElementById('studyTimerAudioMix');
    const homeMixLabel = document.getElementById('studyTimerAudioMixLabel');
    const reminderRows = root.querySelector('.reminders');
    const error = root.querySelector('.error');
    const add = root.querySelector('.add');
    const diagnosticsToggle = root.querySelector('.speech-diagnostics-toggle');
    const diagnosticsPanel = root.querySelector('.speech-diagnostics');
    const diagnosticsLog = root.querySelector('.speech-diagnostics-log');
    const diagnosticsStatus = root.querySelector('.speech-diagnostics-status');
    const actions = Object.fromEntries(Array.from(root.querySelectorAll('[data-action]'),
        button => [button.dataset.action, button]));
    let renderedState;
    let renderedItems;
    let editingId = null;

    function renderAudioMixSetting() {
        if (!homeMixCheckbox) return;
        const session = navigator.audioSession;
        homeMixCheckbox.disabled = !session;
        homeMixCheckbox.checked = audioMixEnabled;
        homeMixLabel.textContent = !session ? '混音（瀏覽器不支援）' :
            audioMixEnabled && readState().enabled && session.type !== 'ambient'
                ? '混音（設定失敗）' : '混音';
    }

    function renderSpeechDiagnostics() {
        if (diagnosticsPanel.hidden) return;
        const synthesis = window.speechSynthesis || window.webkitSpeechSynthesis;
        const voices = synthesis?.getVoices?.() ?? [];
        diagnosticsLog.value = [
            navigator.userAgent,
            `Apple mobile=${isAppleMobile} Web Locks=${Boolean(navigator.locks)} voices=${voices.length}`,
            `mix=${audioMixEnabled} ${audioSessionStatus()}`,
            ...readSpeechDiagnostics()
        ].join('\n');
    }

    function positionBounds() {
        const viewport = window.visualViewport;
        const left = (viewport?.offsetLeft ?? 0) + MARGIN;
        const top = (viewport?.offsetTop ?? 0) + MARGIN;
        return {
            left,
            top,
            width: Math.max(0, (viewport?.width ?? window.innerWidth) - host.offsetWidth - 2 * MARGIN),
            height: Math.max(0, (viewport?.height ?? window.innerHeight) - host.offsetHeight - 2 * MARGIN)
        };
    }

    function clamp(value, min, max) {
        return Math.max(min, Math.min(max, value));
    }

    function position() {
        const viewport = window.visualViewport;
        const width = viewport?.width ?? window.innerWidth;
        const height = viewport?.height ?? window.innerHeight;
        host.style.setProperty('--available-width', Math.max(0, width - 2 * MARGIN) + 'px');
        host.style.setProperty('--available-height', Math.max(0, height - 2 * MARGIN) + 'px');
        host.style.setProperty('--editor-center-x', ((viewport?.offsetLeft ?? 0) + width / 2) + 'px');
        host.style.setProperty('--editor-center-y', ((viewport?.offsetTop ?? 0) + height / 2) + 'px');
        const bounds = positionBounds();
        host.style.left = (bounds.left + clamp(display.x, 0, 1) * bounds.width) + 'px';
        host.style.top = (bounds.top + clamp(display.y, 0, 1) * bounds.height) + 'px';

        const active = root.activeElement;
        if (editor.open && active && form.contains(active)) {
            const editorBounds = editor.getBoundingClientRect();
            const inputBounds = active.getBoundingClientRect();
            if (inputBounds.bottom > editorBounds.bottom - MARGIN) {
                editor.scrollTop += inputBounds.bottom - editorBounds.bottom + MARGIN;
            } else if (inputBounds.top < editorBounds.top + MARGIN) {
                editor.scrollTop += inputBounds.top - editorBounds.top - MARGIN;
            }
        }
    }

    function renderDisplay() {
        timer.classList.toggle('expanded', display.expanded);
        toggle.setAttribute('aria-expanded', String(display.expanded));
        setIcon(toggle, display.expanded ? 'collapse' : 'expand', display.expanded ? '收合排程清單' : '展開排程清單');
        panel.hidden = !display.expanded;
        position();
    }

    function setIcon(button, name, label) {
        button.innerHTML = icon(name);
        button.title = label;
        button.setAttribute('aria-label', label);
    }

    function setTitleSpeech(enabled) {
        setIcon(titleSpeech, enabled ? 'speaker' : 'speakerMuted', '朗讀排程標題');
        titleSpeech.setAttribute('aria-pressed', String(enabled));
    }

    function createButton(name, label, className = '') {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'icon-button ' + className;
        setIcon(button, name, label);
        return button;
    }

    function renderItems(timerState) {
        const signature = JSON.stringify(timerState.items);
        if (signature !== renderedItems) {
            renderedItems = signature;
            items.replaceChildren();
            timerState.items.forEach((item, itemIndex) => {
                const row = document.createElement('li');
                row.className = 'item';
                row.dataset.id = item.id;

                const grip = createButton('grip', '拖曳排序，或使用上下方向鍵', 'row-grip');
                const description = document.createElement('button');
                description.type = 'button';
                description.className = 'item-select';
                description.title = item.title + ' ' + formatTime(item.duration);
                const itemTitle = document.createElement('span');
                itemTitle.className = 'item-title';
                itemTitle.textContent = item.title;
                const duration = document.createElement('span');
                duration.className = 'duration';
                duration.textContent = formatTime(item.duration);
                description.append(itemTitle, duration);

                const edit = createButton('edit', '編輯 ' + item.title);
                const remove = createButton('remove', '刪除 ' + item.title);
                const copy = createButton('copy', '複製 ' + item.title);
                description.addEventListener('click', () => toggleSelection(item.id));
                row.addEventListener('click', event => {
                    if (!event.target.closest('button, .item-actions')) toggleSelection(item.id);
                });
                edit.addEventListener('click', () => openForm(item));
                remove.addEventListener('click', () => deleteItem(item.id));
                copy.addEventListener('click', () => copyItem(item.id));
                grip.addEventListener('pointerdown', event => startRowDrag(event, row));
                grip.addEventListener('keydown', event => {
                    if (event.key !== 'ArrowUp' && event.key !== 'ArrowDown') return;
                    event.preventDefault();
                    const target = timerState.items[itemIndex + (event.key === 'ArrowUp' ? -1 : 1)];
                    if (target) {
                        moveItem(item.id, target.id).then(() => {
                            Array.from(items.children).find(element => element.dataset.id === item.id)
                                ?.querySelector('.row-grip').focus();
                        });
                    }
                });
                const itemActions = document.createElement('div');
                itemActions.className = 'item-actions';
                itemActions.append(edit, remove, copy);
                row.append(grip, description, itemActions);
                items.append(row);
            });
        }
        for (const row of items.children) {
            const selected = row.dataset.id === timerState.currentId;
            row.classList.toggle('current', selected);
            row.querySelector('.item-select').setAttribute('aria-pressed', String(selected));
        }
        root.querySelector('.empty').hidden = timerState.items.length > 0;
    }

    function render() {
        const timerState = readState();
        const index = currentIndex(timerState);
        const item = timerState.items[index];
        const running = timerState.status === 'running';

        const formatted = formatTime(item ? remainingTime(timerState) : 0);
        if (time.textContent !== formatted) time.textContent = formatted;
        if (renderedState === timerState) return;
        const enabledChanged = renderedState?.enabled !== timerState.enabled;
        renderedState = timerState;
        if (!timerState.enabled && editor.open) closeForm();
        host.hidden = !timerState.enabled;
        if (homeToggle) {
            homeToggle.setAttribute('aria-pressed', String(timerState.enabled));
            homeToggle.title = timerState.enabled ? '關閉計時器' : '開啟計時器';
        }
        if (!timerState.enabled) stopTimerSpeech();
        if (enabledChanged) {
            applyAudioMix(timerState.enabled);
            renderAudioMixSetting();
        }
        timer.dataset.status = timerState.status;
        title.textContent = item?.title ?? '未選取排程';
        title.title = title.textContent;
        setIcon(actions.toggle, running ? 'pause' : 'play', running ? '暫停' : '播放');
        actions.toggle.disabled = !item;
        actions.stop.disabled = !item;
        renderItems(timerState);
        position();
    }

    function toggleSelection(id) {
        return updateState((next, now) => {
            const index = next.items.findIndex(item => item.id === id);
            if (!next.enabled || index < 0) return false;
            if (next.currentId === id) {
                clearSelection(next);
            } else {
                selectItem(next, index, now, next.status === 'running' ? 'running' : 'idle');
            }
            return true;
        });
    }

    function setTimerEnabled(enabled) {
        return updateState((next, now) => {
            const active = enabled ?? !next.enabled;
            if (active === next.enabled) return false;
            next.enabled = active;
            if (active) {
                display = readDisplay();
                display.expanded = false;
                saveDisplay();
                renderDisplay();
            } else {
                resetTimer(next, now);
            }
            return true;
        });
    }

    function control(action) {
        if (action === 'toggle') {
            const status = readState().status;
            action = status === 'running' ? 'pause' : status === 'paused' ? 'resume' : 'start';
        }
        return updateState((next, now) => {
            const index = currentIndex(next);
            if (!next.enabled || index < 0) return false;
            if (action === 'pause' && next.status === 'running') {
                next.remaining = remainingTime(next, now);
                skipPassedReminders(next, next.remaining);
                next.status = 'paused';
                next.endAt = 0;
                return true;
            }
            if (action === 'resume' && next.status === 'paused') {
                next.endAt = now + next.remaining;
                next.status = 'running';
                return true;
            }
            if (action === 'start' && (next.status === 'idle' || next.status === 'complete')) {
                selectItem(next, index, now, 'running');
                return true;
            }
            if (action === 'stop') {
                resetTimer(next, now);
                return true;
            }
            return false;
        });
    }

    function addTouchSteppers(container) {
        if (!isAppleMobile) return;
        for (const group of container.querySelectorAll('.duration-inputs')) {
            group.classList.add('touch-steppers');
            for (const input of group.querySelectorAll('input[type="number"]')) {
                const wrapper = document.createElement('div');
                wrapper.className = 'number-stepper';
                const buttons = document.createElement('div');
                buttons.className = 'stepper-buttons';
                for (const [delta, symbol, label] of [[1, '▲', '增加'], [-1, '▼', '減少']]) {
                    const button = document.createElement('button');
                    button.type = 'button';
                    button.textContent = symbol;
                    button.setAttribute('aria-label', label + input.getAttribute('aria-label'));
                    button.addEventListener('pointerdown', event => event.preventDefault());
                    button.addEventListener('click', () => {
                        const value = input.valueAsNumber;
                        const next = clamp((Number.isFinite(value) ? Math.round(value) : 0) + delta,
                            Number(input.min), Number(input.max));
                        input.value = String(next).padStart(2, '0');
                        input.dispatchEvent(new Event('input', { bubbles: true }));
                        input.dispatchEvent(new Event('change', { bubbles: true }));
                    });
                    buttons.append(button);
                }
                input.before(wrapper);
                wrapper.append(input, buttons);
            }
        }
    }

    function addReminderRow(reminder) {
        const total = (form.elements.minutes.valueAsNumber * 60 + form.elements.seconds.valueAsNumber) * 1000;
        const defaultAt = Number.isFinite(total) ? Math.min(60000, Math.max(1000, total - 1000)) : 60000;
        const at = reminder?.at ?? defaultAt;
        const row = document.createElement('div');
        row.className = 'reminder-row';
        row.dataset.id = reminder?.id ?? createId();
        row.innerHTML = `
            <select name="reminderType" class="reminder-type" aria-label="語音提醒類型">
                <option value="beforeEnd">結束前</option>
                <option value="interval">間隔</option>
            </select>
            <div class="duration-inputs">
                <input name="reminderMinutes" type="number" min="0" max="9999" step="1" inputmode="numeric" aria-label="提醒分鐘" required>
                <span aria-hidden="true">:</span>
                <input name="reminderSeconds" type="number" min="0" max="59" step="1" inputmode="numeric" aria-label="提醒秒數" required>
            </div>
            <textarea name="reminderText" rows="1" aria-label="提醒內容" placeholder="提醒內容" required></textarea>
        `;
        const [minutes, seconds] = formatTime(at).split(':');
        row.querySelector('[name="reminderType"]').value = reminder?.type === 'interval' ? 'interval' : 'beforeEnd';
        row.querySelector('[name="reminderMinutes"]').value = minutes;
        row.querySelector('[name="reminderSeconds"]').value = seconds;
        row.querySelector('[name="reminderText"]').value = reminder?.text ?? '';
        addTouchSteppers(row);
        const remove = createButton('close', '刪除提醒');
        remove.addEventListener('click', () => {
            row.remove();
            position();
        });
        row.append(remove);
        reminderRows.append(row);
        position();
        return row;
    }

    function collectReminders(duration) {
        const reminders = [];
        for (const [index, row] of Array.from(reminderRows.children).entries()) {
            const type = row.querySelector('[name="reminderType"]').value;
            const minutes = row.querySelector('[name="reminderMinutes"]').valueAsNumber;
            const seconds = row.querySelector('[name="reminderSeconds"]').valueAsNumber;
            const at = (minutes * 60 + seconds) * 1000;
            const text = row.querySelector('[name="reminderText"]').value.trim();
            if (!Number.isInteger(at) || at <= 0 || at >= duration || !text) {
                error.textContent = '第 ' + (index + 1) + ' 個提醒須輸入朗讀內容，並設定大於 0 秒且小於排程總時間的提醒時間。';
                error.hidden = false;
                return null;
            }
            reminders.push({ id: row.dataset.id, type, at, text });
        }
        return reminders;
    }

    function openForm(item) {
        editingId = item?.id ?? null;
        editorTitle.textContent = item ? '編輯排程' : '新增排程';
        form.elements.title.value = item?.title ?? '';
        setTitleSpeech(item?.speakTitle !== false);
        const [minutes, seconds] = formatTime(item?.duration ?? 300000).split(':');
        form.elements.minutes.value = minutes;
        form.elements.seconds.value = seconds;
        error.hidden = true;
        reminderRows.replaceChildren();
        for (const reminder of item?.reminders ?? []) addReminderRow(reminder);
        editor.showModal();
        editor.scrollTop = 0;
        position();
        form.elements.title.focus();
    }

    function closeForm() {
        if (editor.open) editor.close();
        editingId = null;
        error.hidden = true;
        reminderRows.replaceChildren();
        position();
    }

    function deleteItem(id) {
        return updateState((next, now) => {
            const index = next.items.findIndex(item => item.id === id);
            if (index < 0) return false;
            next.items.splice(index, 1);
            if (next.currentId === id) {
                if (index < next.items.length) {
                    selectItem(next, index, now, next.status === 'running' ? 'running' : 'idle');
                } else {
                    clearSelection(next);
                }
            }
            return true;
        }).then(changed => {
            if (changed && editingId === id) closeForm();
        });
    }

    function createId() {
        return window.crypto?.randomUUID?.() ?? Date.now() + '-' + Math.random();
    }

    function copyItem(id) {
        return updateState(next => {
            const index = next.items.findIndex(item => item.id === id);
            if (index < 0) return false;
            const item = next.items[index];
            const reminders = (item.reminders ?? []).map(reminder => ({ ...reminder, id: createId() }));
            next.items.splice(index + 1, 0, { ...item, id: createId(), reminders });
            return true;
        });
    }

    function moveItem(id, targetId) {
        return updateState(next => {
            if (id === targetId) return false;
            const index = next.items.findIndex(item => item.id === id);
            const targetIndex = next.items.findIndex(item => item.id === targetId);
            if (index < 0 || targetIndex < 0) return false;
            const [item] = next.items.splice(index, 1);
            next.items.splice(targetIndex, 0, item);
            return true;
        });
    }

    function startRowDrag(event, row) {
        if (event.button !== 0) return;
        const grip = event.currentTarget;
        let target = row;
        grip.setPointerCapture(event.pointerId);

        const move = pointer => {
            if (pointer.pointerId !== event.pointerId) return;
            const bounds = panel.getBoundingClientRect();
            if (pointer.clientY < bounds.top + 24) panel.scrollTop -= 12;
            if (pointer.clientY > bounds.bottom - 24) panel.scrollTop += 12;
            const visibleRows = Array.from(items.children).filter(element => {
                const rect = element.getBoundingClientRect();
                return rect.bottom > bounds.top && rect.top < bounds.bottom;
            });
            const closest = visibleRows.reduce((best, element) => {
                const rect = element.getBoundingClientRect();
                const distance = Math.abs(pointer.clientY - (rect.top + rect.bottom) / 2);
                return distance < best.distance ? { element, distance } : best;
            }, { element: row, distance: Infinity });
            target.classList.remove('drop-target');
            target = closest.element;
            if (target !== row) target.classList.add('drop-target');
        };

        const finish = pointer => {
            if (pointer.pointerId !== event.pointerId) return;
            grip.removeEventListener('pointermove', move);
            grip.removeEventListener('pointerup', finish);
            grip.removeEventListener('pointercancel', finish);
            grip.removeEventListener('lostpointercapture', finish);
            target.classList.remove('drop-target');
            if (pointer.type === 'pointerup' && target !== row) moveItem(row.dataset.id, target.dataset.id);
        };
        grip.addEventListener('pointermove', move);
        grip.addEventListener('pointerup', finish);
        grip.addEventListener('pointercancel', finish);
        grip.addEventListener('lostpointercapture', finish);
    }

    function startWindowDrag(event) {
        if (event.button !== 0) return;
        const grip = event.currentTarget;
        const rect = host.getBoundingClientRect();
        const offsetX = event.clientX - rect.left;
        const offsetY = event.clientY - rect.top;
        grip.setPointerCapture(event.pointerId);

        const move = pointer => {
            if (pointer.pointerId !== event.pointerId) return;
            const bounds = positionBounds();
            display.x = bounds.width
                ? clamp((pointer.clientX - offsetX - bounds.left) / bounds.width, 0, 1) : 0;
            display.y = bounds.height
                ? clamp((pointer.clientY - offsetY - bounds.top) / bounds.height, 0, 1) : 0;
            position();
        };

        const finish = pointer => {
            if (pointer.pointerId !== event.pointerId) return;
            grip.removeEventListener('pointermove', move);
            grip.removeEventListener('pointerup', finish);
            grip.removeEventListener('pointercancel', finish);
            saveDisplay();
        };
        grip.addEventListener('pointermove', move);
        grip.addEventListener('pointerup', finish);
        grip.addEventListener('pointercancel', finish);
    }

    editor.addEventListener('cancel', event => event.preventDefault());
    form.addEventListener('focusin', position);
    form.addEventListener('focusout', event => {
        const input = event.target;
        if (input.type === 'number' && input.validity.valid) {
            input.value = String(input.valueAsNumber).padStart(2, '0');
        }
    });

    form.addEventListener('submit', async event => {
        event.preventDefault();
        const name = form.elements.title.value.trim();
        const speakTitle = titleSpeech.getAttribute('aria-pressed') === 'true';
        const minutes = form.elements.minutes.valueAsNumber;
        const seconds = form.elements.seconds.valueAsNumber;
        const duration = (minutes * 60 + seconds) * 1000;
        if (!name || !Number.isInteger(duration) || duration <= 0 || !form.checkValidity()) {
            error.textContent = '請輸入標題，並設定大於 0 秒的時間。';
            error.hidden = false;
            return;
        }
        const reminders = collectReminders(duration);
        if (reminders === null) return;

        const id = editingId;
        const changed = await updateState((next, now) => {
            if (id === null) {
                next.items.push({ id: createId(), title: name, speakTitle, duration, reminders });
            } else {
                const index = next.items.findIndex(item => item.id === id);
                if (index < 0) return false;
                const original = next.items[index];
                next.items[index] = { id, title: name, speakTitle, duration, reminders };
                if (next.currentId === id) {
                    if (duration !== original.duration) {
                        selectItem(next, index, now, next.status === 'complete' ? 'idle' : next.status);
                    } else {
                        if (next.status === 'running' || next.status === 'paused') {
                            for (const reminder of reminders) {
                                const previous = original.reminders?.find(entry => entry.id === reminder.id);
                                if ((previous?.type === 'interval') !== (reminder.type === 'interval')) {
                                    delete next.reminderProgress[reminder.id];
                                }
                            }
                            skipPassedReminders(next, remainingTime(next, now));
                        }
                        if (name !== original.title && next.status === 'paused') next.announce = true;
                    }
                }
            }
            return true;
        });
        if (changed) closeForm();
    });

    toggle.addEventListener('click', () => {
        display.expanded = !display.expanded;
        renderDisplay();
        saveDisplay();
    });
    diagnosticsToggle.addEventListener('click', () => {
        diagnosticsPanel.hidden = !diagnosticsPanel.hidden;
        diagnosticsToggle.setAttribute('aria-expanded', String(!diagnosticsPanel.hidden));
        diagnosticsStatus.textContent = '';
        renderSpeechDiagnostics();
        position();
    });
    homeMixCheckbox?.addEventListener('change', () => {
        audioMixEnabled = homeMixCheckbox.checked;
        try {
            localStorage.setItem(AUDIO_MIX_KEY, String(audioMixEnabled));
        } catch (error) {
            // 本機儲存空間不可用時，仍可在本頁測試。
        }
        applyAudioMix(readState().enabled);
        renderAudioMixSetting();
        renderSpeechDiagnostics();
    });
    root.querySelector('.speech-diagnostics-copy').addEventListener('click', async () => {
        try {
            await navigator.clipboard.writeText(diagnosticsLog.value);
            diagnosticsStatus.textContent = '已複製紀錄';
        } catch (error) {
            diagnosticsLog.focus();
            diagnosticsLog.select();
            diagnosticsStatus.textContent = '已選取紀錄，請使用系統的複製功能。';
        }
    });
    document.addEventListener('click', initializeSpeech, true);
    homeToggle?.addEventListener('click', () => setTimerEnabled());
    root.querySelector('.close-timer').addEventListener('click', () => setTimerEnabled(false));
    root.querySelector('.grip').addEventListener('pointerdown', startWindowDrag);
    root.querySelector('.cancel').addEventListener('click', closeForm);
    titleSpeech.addEventListener('click', () => setTitleSpeech(titleSpeech.getAttribute('aria-pressed') !== 'true'));
    root.querySelector('.reminder-add').addEventListener('click', () => {
        addReminderRow().querySelector('[name="reminderMinutes"]').focus();
    });
    add.addEventListener('click', () => openForm());
    for (const [action, button] of Object.entries(actions)) {
        button.addEventListener('click', () => control(action));
    }

    let checking = false;
    function refresh() {
        const now = Date.now();
        if (now - lastRefreshAt > REMINDER_GRACE + 2 * REFRESH_INTERVAL) observedSince = now;
        lastRefreshAt = now;
        const latest = readState();
        render();
        // 優先由可見分頁播報；若所有分頁都在背景，稍後仍會接續排程。
        const delay = document.hidden ? 1000 : 0;
        const due = latest.enabled && latest.status === 'running' && (
            latest.endAt + delay <= now ||
            currentReminders(latest).some(reminder => reminderAction(latest, reminder, now) !== null)
        );
        if (!checking && (due || needsStateMigration)) {
            checking = true;
            updateState().finally(() => { checking = false; });
        }
    }

    window.addEventListener('storage', event => {
        if (event.key === DISPLAY_KEY || event.key === null) {
            display = readDisplay();
            renderDisplay();
        }
        if (event.key === STATE_KEY || event.key === null) refresh();
        if (event.key === SPEECH_DIAGNOSTICS_KEY || event.key === null) renderSpeechDiagnostics();
        if (event.key === AUDIO_MIX_KEY || event.key === null) {
            audioMixEnabled = readAudioMixPreference();
            applyAudioMix(readState().enabled);
            renderAudioMixSetting();
            renderSpeechDiagnostics();
        }
    });
    window.addEventListener('pageshow', () => {
        audioMixEnabled = readAudioMixPreference();
        refresh();
        applyAudioMix(readState().enabled);
        renderAudioMixSetting();
        renderSpeechDiagnostics();
    });
    window.addEventListener('focus', refresh);
    document.addEventListener('visibilitychange', refresh);
    window.addEventListener('resize', position);
    window.visualViewport?.addEventListener('resize', position);
    window.visualViewport?.addEventListener('scroll', position);
    if (window.ResizeObserver) new ResizeObserver(position).observe(host);

    addTouchSteppers(form);
    renderDisplay();
    refresh();
    setInterval(refresh, REFRESH_INTERVAL);
})();
