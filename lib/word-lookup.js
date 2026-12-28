// 例句點單字：拆字、片語比對、操作選單、查詢視窗與逐字反白朗讀。
// 頁面以 StudyWordLookup.create(options) 建立，再用 attach(元素) 讓例句可以點。
//
// options：
//   getWords()               單字庫（含自訂單字）的項目陣列
//   ready                    單字庫載入完成的 Promise（可省略）
//   configureSpeech(speech)  設定英文語音的口音、語速
//   stop()                   停止頁面上其他朗讀（可省略）
//   getMarker(key)           讀取標記：true、'pentagon' 或 false
//   setMarker(entry, value)  儲存標記
//   addCustom({ word, meaning })  加入自訂單字
window.StudyWordLookup = (() => {
    const WORD = /[A-Za-z]+(?:['’\-][A-Za-z]+)*/g;
    const IRREGULAR = new Map(Object.entries({
        be: 'am is are was were been being', have: 'has had', do: 'does did done', go: 'goes went gone',
        get: 'got gotten', give: 'gave given', take: 'took taken', make: 'made', come: 'came', fall: 'fell fallen',
        leave: 'left', grow: 'grew grown', bring: 'brought', find: 'found', run: 'ran', wear: 'wore worn',
        steal: 'stole stolen', lend: 'lent', spend: 'spent', ring: 'rang rung', catch: 'caught', hold: 'held',
        begin: 'began begun', think: 'thought', buy: 'bought', teach: 'taught', tell: 'told', say: 'said',
        see: 'saw seen', eat: 'ate eaten', drink: 'drank drunk', write: 'wrote written', speak: 'spoke spoken',
        break: 'broke broken', choose: 'chose chosen', drive: 'drove driven', ride: 'rode ridden', rise: 'rose risen',
        know: 'knew known', throw: 'threw thrown', fly: 'flew flown', draw: 'drew drawn', sing: 'sang sung',
        swim: 'swam swum', sit: 'sat', stand: 'stood', understand: 'understood', win: 'won', lose: 'lost',
        feel: 'felt', keep: 'kept', sleep: 'slept', meet: 'met', send: 'sent', build: 'built', pay: 'paid',
        lay: 'laid', hear: 'heard', sell: 'sold', fight: 'fought', forget: 'forgot forgotten', hide: 'hid hidden',
        bite: 'bit bitten', shake: 'shook shaken', wake: 'woke woken', feed: 'fed', lead: 'led', mean: 'meant',
        hang: 'hung', shoot: 'shot', dig: 'dug', stick: 'stuck', become: 'became', blow: 'blew blown',
        freeze: 'froze frozen', can: 'could', will: 'would'
    }).flatMap(([base, forms]) => forms.split(' ').map(form => [form, base])));
    const CONTRACTIONS = { "can't": 'can', "won't": 'will', "shan't": 'shall' };
    const PARTS = {
        verb: /(?:^|[\s/])(?:v|aux)(?:[\s./]|$)|ph/i,
        inflected: /(?:^|[\s/])[nv](?:[\s./]|$)|ph/i,
        compared: /(?:^|[\s/])(?:a|adj|adv)(?:[\s./]|$)/i
    };

    function normalize(text) { return text.toLowerCase().replace(/’/g, "'"); }

    // 由例句中的字推回可能的原形；part 限制原形的詞性，避免把無關的字當成變化形。
    function wordForms(text) {
        const word = normalize(text), forms = [{ key: word }];
        const add = (key, part) => { if (key.length > 1) forms.push({ key, part }); };
        if (Object.hasOwn(CONTRACTIONS, word)) add(CONTRACTIONS[word]);
        const base = word.replace(/n't$|'(?:s|re|ve|ll|d|m)$/, '');
        if (base !== word) forms.push({ key: base });
        if (IRREGULAR.has(base)) add(IRREGULAR.get(base), 'verb');
        const strip = (suffix, part) => {
            if (!base.endsWith(suffix)) return;
            const stem = base.slice(0, -suffix.length);
            if (!/[aeiouy]/.test(stem)) return; // bed、king 等不是變化形
            if (stem.endsWith('i')) add(stem.slice(0, -1) + 'y', part);
            if (/([^aeiou])\1$/.test(stem)) add(stem.slice(0, -1), part);
            add(stem, part); add(stem + 'e', part);
        };
        if (/[^s]s$/.test(base)) {
            if (base.endsWith('ies')) add(base.slice(0, -3) + 'y', 'inflected');
            if (base.endsWith('ves')) { add(base.slice(0, -3) + 'f', 'inflected'); add(base.slice(0, -3) + 'fe', 'inflected'); }
            add(base.slice(0, -1), 'inflected');
            if (base.endsWith('es')) add(base.slice(0, -2), 'inflected');
        }
        strip('ed', 'verb'); strip('ing', 'verb');
        strip('er', 'compared'); strip('est', 'compared');
        return forms;
    }

    const CSS = `
        .wl-word { cursor: pointer; border-radius: 3px; }
        .wl-word:hover { background: #5c5172; }
        .wl-word:focus-visible { outline: 2px solid #a2e8ff; outline-offset: 1px; }
        .wl-word.wl-selected, .wl-word.wl-speaking { background: #ffdf55; color: #191919; }
        .wl-word.wl-selected *, .wl-word.wl-speaking * { color: inherit; }
        .wl-item-selected { background: #ffdf5540 !important; border-radius: 3px; }
        .wl-menu { position: fixed; z-index: 10010; display: flex; flex-wrap: wrap; gap: 4px; width: max-content; max-width: calc(100vw - 16px); padding: 5px; background: #272945; border: 1px solid #77718e; border-radius: 10px; box-shadow: 0 4px 18px #0009; font: 16px/1.55 system-ui, "Microsoft JhengHei", sans-serif; }
        .wl-menu[hidden] { display: none; }
        .wl-menu button, .wl-dialog .wl-button { width: auto; margin: 0; padding: 7px 11px; border: 1px solid #3c3f61; border-radius: 8px; background: #272944; color: #f6f2ff; font: inherit; white-space: nowrap; cursor: pointer; text-decoration: none; }
        .wl-menu button:hover, .wl-dialog .wl-button:hover { border-color: #fbd276; }
        .wl-menu .wl-match > span { background: #fbd276; color: #242030; border-radius: 2px; }
        .wl-dialog { box-sizing: border-box; width: min(620px, calc(100vw - 24px)); max-width: none; max-height: 86dvh; margin: auto; padding: 0; overflow-y: auto; border: 1px solid #77718e; border-radius: 14px; background: #20223a; color: #f6f2ff; box-shadow: 0 15px 60px #000a; font: 23px/1.25 system-ui, "Microsoft JhengHei", sans-serif; }
        .wl-dialog::backdrop { background: #080913bc; }
        .wl-header { position: sticky; top: 0; z-index: 1; display: flex; align-items: center; gap: 8px; padding: 13px 16px; background: #272945; border-bottom: 1px solid #3c3f61; }
        .wl-header h2 { flex: 1; margin: 0; font-size: inherit; color: inherit; }
        .wl-dialog .wl-header .wl-button { padding: 3px 10px; }
        .wl-dialog .wl-header .wl-translate { border-color: transparent; background: #a2e8ff; color: #172b45; }
        .wl-body { padding: 16px; overflow-wrap: anywhere; }
        .wl-body p { margin: 4px 0; }
        .wl-category { display: flex; align-items: baseline; gap: 6px; margin-bottom: 12px; }
        .wl-category > span { min-width: 0; padding: 4px 10px; border-radius: 8px; background: #dbeafe; color: #172b45; }
        .wl-dialog .wl-marker { flex-shrink: 0; margin: 0; padding: 0 5px; border: 0; background: transparent; color: #999; font: inherit; cursor: pointer; }
        .wl-dialog .wl-marker[data-value="true"] { color: #ffa500; }
        .wl-dialog .wl-marker[data-value="pentagon"] { color: #a855f7; }
        .wl-dialog .wl-title { margin: 0; padding: 0; border: 0; border-radius: 3px; background: transparent; color: #fff; font: inherit; font-weight: 800; text-align: left; cursor: pointer; }
        .wl-dialog .wl-title.wl-speaking { background: #ffdf55; color: #191919; }
        .wl-note { color: #a8abc6; }
        .wl-part { display: inline-block; margin-right: 6px; padding: 1px 5px; border: 1px solid #000; border-radius: 4px; background: #ffa500; color: #000; font-size: .75em; vertical-align: middle; }
        .wl-example { margin-top: 8px; padding: 6px 10px; border-radius: 8px; background: #272945; }
        .wl-example > div { cursor: pointer; }
        .wl-body input { box-sizing: border-box; display: block; width: 100%; margin-top: 8px; padding: 8px; border: 1px solid #3c3f61; border-radius: 8px; background: #272944; color: inherit; font: inherit; }
        .wl-dialog .wl-add { margin-top: 12px; border-color: #ffe9a5; background: #fbd276; color: #242030; font-weight: 700; }
        .wl-dialog .wl-add:disabled { opacity: .45; cursor: default; }`;

    function element(tag, text, className) {
        const node = document.createElement(tag);
        if (text !== undefined) node.textContent = text;
        if (className) node.className = className;
        return node;
    }
    function button(text, action, className) {
        const node = element('button', text, className);
        node.type = 'button'; node.onclick = action;
        return node;
    }

    async function translate(text) {
        const response = await fetch(`https://translate.googleapis.com/translate_a/single?client=gtx&sl=en&tl=zh-TW&dt=t&q=${encodeURIComponent(text)}`, { signal: AbortSignal.timeout(8000) });
        if (!response.ok) throw new Error('翻譯失敗');
        const result = (await response.json())[0].map(segment => segment[0]).join('').trim();
        if (!result) throw new Error('翻譯失敗');
        return result;
    }

    function create(options) {
        const passages = new WeakMap();
        let index = new Map(), maxTerms = 1, indexedWords = null, indexedCount = 0;
        let anchor = null, clearSelection = null, menuDismissed = false;
        let finishSpeech = null;
        let history = [];

        document.head.append(element('style', CSS));
        const menu = element('div', undefined, 'wl-menu');
        menu.hidden = true;
        menu.setAttribute('role', 'group'); menu.setAttribute('aria-label', '單字操作');
        const dialog = element('dialog', undefined, 'wl-dialog');
        const header = element('div', undefined, 'wl-header'), body = element('div', undefined, 'wl-body');
        const heading = element('h2');
        const back = button('← 返回', () => { stopAll(); history.pop(); renderWord(); }, 'wl-button');
        const link = element('a', 'Google 翻譯', 'wl-button wl-translate');
        link.target = '_blank'; link.rel = 'noopener noreferrer';
        const close = button('×', () => dialog.close(), 'wl-button');
        close.setAttribute('aria-label', '關閉');
        header.append(back, heading, link, close);
        dialog.append(header, body);
        document.body.append(menu, dialog);

        // ---- 單字庫 ----
        function entries(key) {
            const words = options.getWords();
            if (words !== indexedWords || words.length !== indexedCount) {
                index = new Map(); maxTerms = 1; indexedWords = words; indexedCount = words.length;
                for (const entry of words) {
                    const terms = String(entry.單字 ?? '').match(WORD);
                    if (!terms) continue;
                    const entryKey = normalize(terms.join(' '));
                    if (!index.has(entryKey)) index.set(entryKey, []);
                    index.get(entryKey).push(entry);
                    maxTerms = Math.max(maxTerms, terms.length);
                }
            }
            return index.get(key) || [];
        }
        function findEntry(text) {
            const terms = text.match(WORD);
            if (!terms) return null;
            if (terms.length > 1) return findPhraseEntry(terms);
            for (const { key, part } of wordForms(terms[0])) {
                const entry = entries(key).find(item => !part || !item.詞性 || PARTS[part].test(item.詞性));
                if (entry) return entry;
            }
            return null;
        }
        function findPhraseEntry(terms) {
            const middle = terms.slice(1, -1).map(normalize);
            for (const first of wordForms(terms[0])) for (const last of wordForms(terms.at(-1))) {
                const entry = entries([first.key, ...middle, last.key].join(' '))[0];
                if (entry) return entry;
            }
            return null;
        }
        function findPhrase(tokens, position, text) {
            entries('');
            for (let length = Math.min(maxTerms, tokens.length); length > 1; length--) {
                for (let first = Math.max(0, position - length + 1); first <= position && first + length <= tokens.length; first++) {
                    const range = tokens.slice(first, first + length);
                    if (range.some((token, i) => i && !/^\s+$/.test(text.slice(range[i - 1].end, token.start)))) continue;
                    if (findPhraseEntry(range.map(token => token.word))) return range;
                }
            }
            return null;
        }

        // ---- 例句 ----
        function attach(target, { play } = {}) {
            const text = target.textContent;
            const tokens = Array.from(text.matchAll(WORD), match => ({ word: match[0], start: match.index, end: match.index + match[0].length }));
            const walker = document.createTreeWalker(target, NodeFilter.SHOW_TEXT), nodes = [];
            for (let offset = 0; walker.nextNode(); offset += walker.currentNode.length) nodes.push({ node: walker.currentNode, offset });
            const locate = (position, isEnd) => {
                const item = nodes.findLast(({ offset }) => isEnd ? offset < position : offset <= position);
                return [item.node, position - item.offset];
            };
            // 由後往前包，前面的文字位置才不會改變。
            for (const token of [...tokens].reverse()) {
                const range = document.createRange();
                range.setStart(...locate(token.start, false));
                range.setEnd(...locate(token.end, true));
                const node = element('span', undefined, 'wl-word');
                node.append(range.extractContents());
                range.insertNode(node);
                node.tabIndex = 0;
                node.setAttribute('role', 'button');
                node.onclick = event => { event.stopPropagation(); showMenu(target, token); };
                node.onkeydown = event => {
                    if (event.key !== 'Enter' && event.key !== ' ') return;
                    event.preventDefault(); event.stopPropagation();
                    showMenu(target, token);
                };
                token.node = node;
            }
            passages.set(target, { text, tokens, play });
        }

        // ---- 操作選單 ----
        function closeMenu(restoreFocus = false) {
            if (menu.hidden) return;
            menu.hidden = true;
            clearSelection?.();
            clearSelection = null;
            if (restoreFocus) anchor?.focus({ preventScroll: true });
            anchor = null;
        }
        function select(nodes, className) {
            for (const node of nodes) node.classList.add(className);
            clearSelection = () => { for (const node of nodes) node.classList.remove(className); };
        }
        function menuButton(label, callback) {
            return button(label, event => { event.stopPropagation(); closeMenu(true); callback(); });
        }
        function openMenu(target, rect, buttons) {
            menu.replaceChildren(...buttons);
            // 原生 dialog 位於最上層，選單要放在同一個 dialog 內才看得到。
            (target.closest('dialog') || document.body).append(menu);
            menu.hidden = false;
            const margin = 8, gap = 5;
            const left = Math.max(margin, Math.min((rect.left + rect.right - menu.offsetWidth) / 2, window.innerWidth - menu.offsetWidth - margin));
            const above = rect.top - menu.offsetHeight - gap;
            const top = above >= margin ? above : Math.max(margin, Math.min(rect.bottom + gap, window.innerHeight - menu.offsetHeight - margin));
            menu.style.left = `${left}px`; menu.style.top = `${top}px`;
            menu.firstElementChild.focus({ preventScroll: true });
        }
        // 點單字以外的地方：反白 target，並在點擊處顯示 ▶，按下才呼叫 play。
        // 這次點擊若剛收起選單，就不再跳出新的。
        function showPlayMenu(target, { clientX, clientY }, play) {
            if (menuDismissed) return;
            stopAll();
            anchor = target;
            select([target], 'wl-item-selected');
            const playButton = menuButton('▶', play);
            playButton.setAttribute('aria-label', '從反白位置播放');
            openMenu(target, { left: clientX, right: clientX, top: clientY, bottom: clientY }, [playButton]);
        }
        function showMenu(target, token) {
            stopAll();
            const { text, tokens, play } = passages.get(target);
            const phrase = findPhrase(tokens, tokens.indexOf(token), text);
            anchor = token.node;
            const selected = phrase || [token], start = selected[0].start;
            const nodes = selected.map(item => item.node);
            select(nodes, 'wl-selected');
            const surface = text.slice(start, selected.at(-1).end);
            const lookup = (label, value) => {
                const control = menuButton('', () => openWord(value, target));
                control.append(element('span', label));
                control.classList.toggle('wl-match', Boolean(findEntry(value)));
                return control;
            };
            const playButton = menuButton('▶', () => { if (play) play(start); else speak(target, { start }); });
            playButton.setAttribute('aria-label', '從反白位置播放');
            openMenu(target, anchor.getBoundingClientRect(), [
                ...(phrase ? [lookup('片語', surface)] : []),
                lookup('單字', token.word),
                menuButton('發音', () => say(surface, nodes)),
                playButton
            ]);
        }

        // ---- 朗讀 ----
        function stop() {
            finishSpeech?.();
            window.speechSynthesis?.cancel();
        }
        function stopAll() { closeMenu(); options.stop?.(); stop(); }
        function utter(text, { onstart, onboundary, onfinish, onend }) {
            stop();
            if (!window.speechSynthesis || !window.SpeechSynthesisUtterance) return;
            const speech = new SpeechSynthesisUtterance(text);
            options.configureSpeech(speech);
            const finish = () => { if (finishSpeech === finish) finishSpeech = null; onfinish(); };
            const active = () => finishSpeech === finish;
            finishSpeech = finish;
            speech.onstart = () => { if (active()) onstart?.(speech); };
            speech.onboundary = event => { if (active()) onboundary?.(event); };
            speech.onend = () => { if (active()) { finish(); onend?.(); } };
            speech.onerror = () => { if (active()) finish(); };
            speechSynthesis.speak(speech);
        }
        function say(text, nodes) {
            const mark = on => nodes.forEach(node => node.classList.toggle('wl-speaking', on));
            utter(text, { onfinish: () => mark(false) });
            if (finishSpeech) mark(true);
        }
        // 從 start 唸到句尾並逐字反白；語音沒有提供字詞位置時依字長估算。
        function speak(target, { start = 0, onend } = {}) {
            const { text, tokens } = passages.get(target);
            const from = start || text.match(/^[\s=]*/)[0].length;
            const words = tokens.filter(token => token.start >= from);
            let active = -1, timer, hasBoundaries = false, total = 0;
            const weights = words.map((token, i) => {
                const offset = total, gap = text.slice(token.end, words[i + 1]?.start);
                total += .7 + token.word.length * .15 + (/[.!?]/.test(gap) ? .8 : /[,;:]/.test(gap) ? .45 : 0);
                return offset;
            });
            const highlight = i => {
                words[active]?.node.classList.remove('wl-speaking');
                active = i;
                words[i]?.node.classList.add('wl-speaking');
            };
            utter(text.slice(from), {
                onend,
                onfinish() { clearTimeout(timer); highlight(-1); },
                onstart(speech) {
                    if (!words.length) return;
                    const startedAt = performance.now(), pace = 185 / speech.rate;
                    const estimate = () => {
                        if (hasBoundaries) return;
                        const elapsed = performance.now() - startedAt;
                        const next = weights.findIndex(weight => weight * pace > elapsed);
                        highlight(next < 0 ? words.length - 1 : next - 1);
                        if (next > 0) timer = setTimeout(estimate, Math.max(1, weights[next] * pace - elapsed));
                    };
                    estimate();
                },
                onboundary(event) {
                    if (event.name === 'sentence' || !Number.isFinite(event.charIndex)) return;
                    const i = words.findIndex(token => token.end > event.charIndex + from);
                    if (i < 0) return;
                    if (i > 0) { hasBoundaries = true; clearTimeout(timer); }
                    highlight(i);
                }
            });
        }
        // 使用者直接點例句：先停掉頁面上其他聲音再唸整句。
        function play(target) { stopAll(); speak(target); }

        // ---- 查詢視窗 ----
        function openWord(surface, source) {
            stopAll();
            // 從外面的例句查詢時重新開始；在視窗內的例句查詢時可返回上一個字。
            if (!dialog.contains(source)) history = [];
            history.push({ surface, meaning: '' });
            renderWord();
            if (!dialog.open) dialog.showModal();
            close.focus({ preventScroll: true });
        }
        function markerButton(entry) {
            const key = `${entry.sheet}/${entry.tag}/${entry.單字}`;
            const marker = button('', () => {
                const current = options.getMarker(key);
                options.setMarker(entry, current === true ? 'pentagon' : current === 'pentagon' ? false : true);
                render();
            }, 'wl-marker');
            function render() {
                const value = options.getMarker(key);
                marker.textContent = value === 'pentagon' ? '⬟' : value === true ? '★' : '☆';
                marker.dataset.value = String(value);
                marker.setAttribute('aria-label', value === 'pentagon' ? '紫五角形，點擊取消標記' : value === true ? '星號，點擊切換紫五角形' : '未標記，點擊設定星號');
            }
            render();
            return marker;
        }
        async function renderWord() {
            const item = history.at(-1), { surface } = item;
            back.hidden = history.length < 2;
            back.style.display = back.hidden ? 'none' : '';
            heading.textContent = /\s/.test(surface) ? '片語' : '單字';
            link.href = `https://translate.google.com/?sl=en&tl=zh-TW&text=${encodeURIComponent(surface)}&op=translate`;
            dialog.scrollTop = 0;
            if (options.ready) {
                body.replaceChildren(element('p', '查詢中…', 'wl-note'));
                await options.ready;
                if (history.at(-1) !== item) return;
            }
            body.replaceChildren();
            const entry = findEntry(surface);
            if (entry) {
                const category = element('div', undefined, 'wl-category');
                category.append(markerButton(entry), element('span', `${entry.sheet} · ${entry.tag}`));
                body.append(category);
            }
            const title = button(surface, () => { stopAll(); say(surface, [title]); }, 'wl-title');
            body.append(title);
            const base = entry && entry.單字.toLowerCase() !== surface.toLowerCase() ? entry.單字 : '';
            const detail = [base, entry?.音標].filter(Boolean).join('　');
            if (detail) body.append(element('p', detail, 'wl-note'));
            const meaningRow = element('p'), meaning = element('span', entry?.中文 || item.meaning || '查詢中…');
            if (entry?.詞性) meaningRow.append(element('span', entry.詞性, 'wl-part'));
            meaningRow.append(meaning);
            body.append(meaningRow);
            if (entry?.例句) {
                const example = element('div', undefined, 'wl-example'), sentence = element('div', entry.例句);
                attach(sentence);
                sentence.onclick = () => play(sentence);
                example.append(sentence);
                if (entry.翻譯) example.append(element('p', entry.翻譯, 'wl-note'));
                body.append(example);
            }
            if (entry?.備註) body.append(element('p', entry.備註, 'wl-note'));

            let addButton;
            if (!entry) {
                const feedback = element('p', '', 'wl-note');
                feedback.setAttribute('role', 'status');
                addButton = button('加入自訂', () => {
                    try {
                        options.addCustom({ word: surface, meaning: item.meaning });
                        renderWord();
                    } catch { feedback.textContent = '儲存失敗，請再試一次。'; }
                }, 'wl-button wl-add');
                addButton.disabled = !item.meaning;
                body.append(addButton, feedback);
            }
            if (entry?.中文 || item.meaning) return;
            try {
                item.meaning = await translate(surface);
                meaning.textContent = item.meaning;
            } catch {
                meaning.textContent = '目前無法顯示中文，請使用 Google 翻譯。';
                if (addButton) {
                    const input = element('input');
                    input.type = 'text'; input.placeholder = '可自行輸入中文'; input.setAttribute('aria-label', '中文');
                    input.oninput = () => { item.meaning = input.value.trim(); };
                    meaningRow.append(input);
                }
            }
            if (addButton) addButton.disabled = false;
        }

        dialog.addEventListener('close', () => { history = []; stopAll(); });
        document.addEventListener('pointerdown', event => {
            menuDismissed = !menu.hidden && !menu.contains(event.target);
            if (menuDismissed) closeMenu();
        }, true);
        document.addEventListener('click', () => setTimeout(() => { menuDismissed = false; }), true);
        document.addEventListener('scroll', event => { if (!menu.contains(event.target)) closeMenu(); }, { capture: true, passive: true });
        document.addEventListener('keydown', event => {
            if (event.key !== 'Escape' || menu.hidden) return;
            event.preventDefault(); event.stopPropagation();
            closeMenu(true);
        }, true);
        window.addEventListener('resize', () => closeMenu());

        return { attach, speak, play, stop, showPlayMenu, closeMenu, findEntry, findPhrase };
    }

    return { create };
})();
