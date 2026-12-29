/* Shared learning marks for vocabulary, grammar, questions and reading cards. */
window.StudyMarker = (() => {
    const marks = {
        unattempted: { icon: '□', label: '未學習', color: '#fff', size: 20, value: false },
        completed: { icon: '■', label: '已學習', color: '#fff', size: 16, value: 'completed' },
        starred: { icon: '★', label: '待複習', color: '#ffa500', size: 20, value: true },
        pentagon: { icon: '⬟', label: '重點加強', color: '#a855f7', size: 16, value: 'pentagon' }
    };

    const style = document.createElement('style');
    style.textContent = `
        .study-marker { position: relative; display: inline-grid; place-items: center; flex-shrink: 0; min-width: 26px; min-height: 26px; vertical-align: middle; }
        .study-marker-icon { display: block; box-sizing: border-box; color: transparent; background: var(--marker-color); line-height: 1; overflow: hidden; pointer-events: none; }
        .study-marker-icon[data-mark="unattempted"] { background: transparent; border: 2px solid var(--marker-color); }
        .study-marker-icon[data-mark="starred"] { clip-path: polygon(50% 0%, 62% 35%, 100% 38%, 70% 62%, 81% 100%, 50% 77%, 19% 100%, 30% 62%, 0% 38%, 38% 35%); }
        .study-marker-icon[data-mark="pentagon"] { clip-path: polygon(50% 0%, 100% 38%, 81% 100%, 19% 100%, 0% 38%); }
        .study-marker > select.study-marker-select { position: absolute; inset: 0; width: 100%; height: 100%; padding: 0; margin: 0; border: 0; border-radius: 0; appearance: none; background: transparent; color: transparent; cursor: pointer; font: inherit; }
        .study-marker:focus-within { outline: 2px solid #93c5fd; outline-offset: 2px; border-radius: 3px; }
        .study-marker-select option { background: #292940; font-size: 16px; }
        .study-marker-filter { display: inline-flex; align-items: center; vertical-align: middle; max-width: 100%; }
        .study-marker-filter .study-marker-filter-trigger { display: inline-flex; align-items: center; gap: 6px; color: #fff; background: #292940; border: 1px solid #666680; border-radius: 5px; padding: 4px 6px; font: inherit; line-height: 1.4; white-space: nowrap; cursor: pointer; }
        .study-marker-filter-trigger:disabled { opacity: .45; cursor: default; }
        .study-marker-filter-summary { display: inline-flex; align-items: center; gap: 4px; }
        .study-marker-filter-arrow { font-size: .65em; color: #b8b8cc; }
        .study-marker-filter-panel { position: fixed; inset: auto; margin: 0; padding: 8px; min-width: 150px; max-width: calc(100vw - 16px); max-height: calc(100dvh - 16px); overflow: auto; box-sizing: border-box; color: #fff; background: #292940; border: 1px solid #666680; border-radius: 6px; box-shadow: 0 6px 18px #0006; font: inherit; font-size: 14px; line-height: 1.4; }
        .study-marker-filter-actions { display: flex; gap: 6px; margin-bottom: 6px; padding-bottom: 6px; border-bottom: 1px solid #666680; }
        .study-marker-filter-panel .study-marker-filter-actions button { flex: 1; padding: 4px 8px; color: #fff; background: #41415d; border: 1px solid #666680; border-radius: 4px; font: inherit; cursor: pointer; }
        .study-marker-filter-panel .study-marker-filter-option { display: flex; align-items: center; gap: 8px; padding: 6px 4px; color: #fff; white-space: nowrap; cursor: pointer; }
        .study-marker-filter-option:hover { background: #41415d; }
        .study-marker-filter-option:has(input:disabled) { opacity: .45; cursor: default; }
        .study-marker-filter-option input { width: 16px; height: 16px; margin: 0; accent-color: #667eea; }
        .study-marker-filter-trigger:focus-visible, .study-marker-filter-actions button:focus-visible, .study-marker-filter-option input:focus-visible { outline: 2px solid #93c5fd; outline-offset: 2px; }
    `;
    document.head.append(style);

    function key(value) {
        if (value === true || value === 'true' || value === 'starred') return 'starred';
        if (value === 'completed') return 'completed';
        if (['pink', 'triangle', 'pentagon'].includes(value)) return 'pentagon';
        return 'unattempted';
    }

    function normalize(value) { return marks[key(value)].value; }

    function populate(select) {
        for (const [id, mark] of Object.entries(marks)) {
            const option = new Option(`${mark.icon} ${mark.label}`, id);
            option.style.color = mark.color;
            option.style.fontSize = `${mark.size}px`;
            select.add(option);
        }
        return select;
    }

    function mount(host, getValue, setValue) {
        host.classList.add('study-marker');
        const icon = document.createElement('span');
        icon.className = 'study-marker-icon';
        icon.setAttribute('aria-hidden', 'true');
        const select = populate(document.createElement('select'));
        select.className = 'study-marker-select';
        select.setAttribute('aria-label', '學習標記');
        select.addEventListener('click', event => event.stopPropagation());
        select.addEventListener('change', event => {
            event.stopPropagation();
            setValue(marks[select.value].value);
            host.refreshMarker();
        });
        host.onclick = null;
        host.replaceChildren(icon, select);
        host.refreshMarker = () => {
            const id = key(getValue());
            const mark = marks[id];
            select.value = id;
            icon.textContent = mark.icon;
            icon.dataset.mark = id;
            icon.style.setProperty('--marker-color', mark.color);
            icon.style.width = `${mark.size}px`;
            icon.style.height = `${mark.size}px`;
            icon.style.fontSize = `${mark.size}px`;
            host.title = mark.label;
        };
        host.refreshMarker();
        return host;
    }

    function selectedKeys(selected) {
        if (selected == null || selected === 'all') return Object.keys(marks);
        return selected.split(',').filter(id => Object.hasOwn(marks, id));
    }

    function matches(selected, value) {
        return selectedKeys(selected).includes(key(value));
    }

    function filterLabel(selected) {
        const keys = selectedKeys(selected);
        if (keys.length === Object.keys(marks).length) return '全部';
        if (keys.length === 0) return '未選';
        if (keys.length === 1) return `${marks[keys[0]].icon} ${marks[keys[0]].label}`;
        return keys.map(id => marks[id].icon).join(' ');
    }

    let positionOpenFilter = null;
    const repositionFilter = () => positionOpenFilter?.();
    window.addEventListener('resize', repositionFilter);
    document.addEventListener('scroll', repositionFilter, true);

    function filter(id, onChange) {
        const control = document.createElement('div');
        control.className = 'study-marker-filter';
        if (id) control.id = id;

        const trigger = document.createElement('button');
        trigger.type = 'button';
        trigger.className = 'study-marker-filter-trigger';
        trigger.setAttribute('aria-expanded', 'false');
        const summary = document.createElement('span');
        summary.className = 'study-marker-filter-summary';
        const arrow = document.createElement('span');
        arrow.className = 'study-marker-filter-arrow';
        arrow.textContent = '▼';
        arrow.setAttribute('aria-hidden', 'true');
        trigger.append(summary, arrow);

        const panel = document.createElement('div');
        panel.className = 'study-marker-filter-panel';
        panel.setAttribute('popover', 'auto');
        panel.setAttribute('role', 'group');
        panel.setAttribute('aria-label', '標記篩選');
        if (id) {
            panel.id = `${id}-panel`;
            trigger.setAttribute('aria-controls', panel.id);
        }
        trigger.popoverTargetElement = panel;

        const actions = document.createElement('div');
        actions.className = 'study-marker-filter-actions';
        const selectAll = document.createElement('button');
        selectAll.type = 'button';
        selectAll.textContent = '全選';
        const clearAll = document.createElement('button');
        clearAll.type = 'button';
        clearAll.textContent = '清除';
        actions.append(selectAll, clearAll);
        panel.append(actions);

        const choices = Object.entries(marks).map(([id, mark]) => {
            const label = document.createElement('label');
            label.className = 'study-marker-filter-option';
            const checkbox = document.createElement('input');
            checkbox.type = 'checkbox';
            checkbox.value = id;
            checkbox.checked = true;
            const text = document.createElement('span');
            text.textContent = `${mark.icon} ${mark.label}`;
            text.style.color = mark.color;
            label.append(checkbox, text);
            panel.append(label);
            return checkbox;
        });

        function getValue() {
            const checked = choices.filter(choice => choice.checked && !choice.disabled);
            if (checked.length === choices.length) return 'all';
            return checked.map(choice => choice.value).join(',') || 'none';
        }

        function updateSummary() {
            const selected = selectedKeys(getValue());
            const available = choices.filter(choice => !choice.disabled);
            summary.replaceChildren();
            if (selected.length === available.length && selected.length) {
                summary.textContent = '全部';
            } else if (selected.length === 0) {
                summary.textContent = '未選';
            } else {
                selected.forEach(id => {
                    const mark = marks[id];
                    const text = document.createElement('span');
                    text.style.color = mark.color;
                    text.textContent = selected.length === 1 ? `${mark.icon} ${mark.label}` : mark.icon;
                    summary.append(text);
                });
            }
            const description = selected.map(id => marks[id].label).join('、') || '未選';
            trigger.setAttribute('aria-label', `標記篩選：${description}`);
            trigger.title = description;
        }

        function setValue(value) {
            const selected = selectedKeys(value);
            choices.forEach(choice => { choice.checked = !choice.disabled && selected.includes(choice.value); });
            updateSummary();
        }

        function notifyChange() {
            updateSummary();
            control.dispatchEvent(new Event('change', { bubbles: true }));
        }

        choices.forEach(choice => choice.addEventListener('change', event => {
            event.stopPropagation();
            notifyChange();
        }));
        selectAll.addEventListener('click', () => {
            setValue('all');
            notifyChange();
        });
        clearAll.addEventListener('click', () => {
            setValue('none');
            notifyChange();
        });

        function positionPanel() {
            if (!control.isConnected || !panel.matches(':popover-open')) {
                if (positionOpenFilter === positionPanel) positionOpenFilter = null;
                return;
            }
            const anchor = trigger.getBoundingClientRect();
            const width = panel.offsetWidth;
            const height = panel.offsetHeight;
            const left = Math.max(8, Math.min(anchor.left, window.innerWidth - width - 8));
            const top = anchor.bottom + height + 12 <= window.innerHeight
                ? anchor.bottom + 4
                : Math.max(8, anchor.top - height - 4);
            panel.style.left = `${left}px`;
            panel.style.top = `${top}px`;
        }

        panel.addEventListener('toggle', event => {
            const open = event.newState === 'open';
            trigger.setAttribute('aria-expanded', String(open));
            if (open) {
                positionOpenFilter = positionPanel;
                positionPanel();
            } else if (positionOpenFilter === positionPanel) {
                positionOpenFilter = null;
            }
        });

        Object.defineProperties(control, {
            value: { get: getValue, set: setValue },
            disabled: {
                get: () => trigger.disabled,
                set: disabled => {
                    trigger.disabled = disabled;
                    if (disabled && panel.matches(':popover-open')) panel.hidePopover();
                }
            }
        });
        control.setDisabledKeys = keys => {
            const selected = getValue();
            choices.forEach(choice => { choice.disabled = keys.includes(choice.value); });
            setValue(selected);
        };
        if (onChange) control.addEventListener('change', onChange);
        control.append(trigger, panel);
        updateSummary();
        return control;
    }

    function filterRow(id, onChange) {
        const row = document.createElement('div');
        row.className = 'tag-checkbox-item';
        row.style.cssText = 'border-bottom: 1px solid #eee; padding-bottom: 10px; margin-bottom: 10px;';
        row.append('標記 ', filter(id, onChange));
        return row;
    }

    return { marks, key, normalize, mount, filter, filterRow, matches, selectedKeys, filterLabel };
})();
