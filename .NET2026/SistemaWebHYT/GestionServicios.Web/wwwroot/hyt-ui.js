// Firma: FRANCO LARA - 06/11/2026 | Ignora cancelaciones propagadas del selector de archivos; solo el diálogo puede solicitar su cierre.
// Firma: FRANCO LARA - 03/11/2026 | Popup compartido y registro único de eventos aunque se importe con distintas URL de versión.
// Firma: FRANCO LARA - 05/11/2026 | Unifica espera y bloqueo de envíos en el runtime común y protege el cierre de formularios dinámicos ocupados.
// Firma: FRANCO LARA - 10/11/2026 | Conserva la posición del menú por pestaña al navegar.
const runtimeKey = Symbol.for('hyt.ui.runtime');
const runtime = globalThis[runtimeKey] ??= {dialogs:new WeakMap(),initialized:false};
const dialogs = runtime.dialogs;
export function setDialog(element, open, busy = false, onClose = null) {
    if (!element) return;
    let state = dialogs.get(element);
    if (!state) {
        state = {busy, onClose, previous:null};
        element.addEventListener('keydown', event => {
            if(event.key==='Escape' && (state.busy||element.querySelector('[data-hyt-submitting=true]'))){event.preventDefault();event.stopPropagation();}
        },true);
        element.addEventListener('cancel', event => {
            if(event.target!==element)return;
            event.preventDefault();
            if(!state.busy&&!element.querySelector('[data-hyt-submitting=true]')) state.onClose ? state.onClose() : setDialog(element,false);
        });
        dialogs.set(element,state);
    }
    state.busy=busy; state.onClose=onClose;
    element.setAttribute('closedby',busy?'none':'closerequest');
    element.setAttribute('aria-busy',String(busy));
    if(open&&!element.open){
        state.previous=document.activeElement;element.showModal();
        (element.querySelector('[autofocus]:not(:disabled)')||element.querySelector('button:not(:disabled),input:not(:disabled)')||element).focus();
    }else if(!open&&element.open){element.close();if(state.previous?.isConnected)state.previous.focus();state.previous=null;}
}
function initializeNavigation() {
    const navigation = document.getElementById('hyt-navigation');
    if (!navigation) return;
    const sidebar = navigation.closest('.hyt-sidebar');
    const toggle = sidebar.querySelector('[data-hyt-menu]');
    const mobile = window.matchMedia('(max-width: 850px)');
    const key = () => mobile.matches ? 'hyt.nav.scroll.mobile' : 'hyt.nav.scroll.desktop';

    function remember() {
        if (!navigation.clientHeight) return;
        try { sessionStorage.setItem(key(), String(navigation.scrollTop)); } catch { }
    }

    function restore() {
        if (!navigation.clientHeight) return;
        try { navigation.scrollTop = Number(sessionStorage.getItem(key())) || 0; } catch { }
    }

    restore();
    window.addEventListener('pagehide', remember);
    toggle?.addEventListener('click', () => {
        remember();
        const open = sidebar.classList.toggle('is-menu-open');
        toggle.setAttribute('aria-expanded', String(open));
        if (open) restore();
    });
}

// Firma: FRANCO LARA - 04/12/2026 | Presenta las ayudas emergentes con borde rojo, texto en negrita y estado de selección.
function initializePopupPickers() {
    const selector = 'button[data-popup-picker], button[data-popup-inline]';
    const pickers = new WeakMap();
    const emptyLabels = /^(?:sin seleccionar|sin selección|selecciona|—|-)$/i;
    const text = element => (element?.value ?? element?.textContent ?? '').trim();

    function mount(button) {
        if (pickers.has(button)) return;
        const box = button.parentElement;
        const inline = button.hasAttribute('data-popup-inline');
        const sourceSelector = inline ? button.dataset.popupInline : button.dataset.popupPicker;
        const source = sourceSelector ? box.querySelector(sourceSelector) : null;
        const codeSelector = button.dataset.popupPickerCode;
        const codeSource = codeSelector ? button.closest('form')?.querySelector(codeSelector) : null;
        const clearSelector = button.dataset.popupClear;
        const clear = clearSelector ? box.querySelector(clearSelector) : null;
        const label = button.textContent.trim() || button.getAttribute('aria-label') || 'Buscar';
        button.setAttribute('aria-haspopup', 'dialog');

        if (inline) {
            button.classList.add('hyt-popup-inline-action');
            source?.classList.add('hyt-popup-inline-value');
            const sync = () => {
                if (source) source.dataset.hasSelection = String(!!text(source));
            };
            pickers.set(button, sync);
            sync();
            return;
        }

        box.classList.add('hyt-store-picker', 'hyt-popup-picker');
        button.classList.remove('hyt-button-secondary', 'hyt-detail-icon');
        button.classList.add('hyt-store-picker-box');
        if (source) {
            source.classList.add('hyt-popup-picker-source');
            if (source.matches('input, textarea')) source.tabIndex = -1;
        }

        const span = className => Object.assign(document.createElement('span'), {className});
        const empty = span('hyt-store-picker-empty');
        const search = span('hyt-store-picker-search');
        search.setAttribute('aria-hidden', 'true');
        empty.append(search, document.createTextNode(label));
        const value = span('hyt-store-picker-value');
        const name = span('hyt-store-picker-name');
        const code = span('hyt-store-picker-code');
        const change = span('hyt-store-picker-change');
        change.textContent = 'Cambiar';
        value.append(name, code);
        button.replaceChildren(empty, value, change);

        if (clear) {
            clear.classList.remove('hyt-button-secondary');
            clear.classList.add('hyt-store-picker-clear');
            clear.textContent = 'Quitar selección';
            clear.addEventListener('click', () => {
                queueMicrotask(() => {
                    sync();
                    button.focus();
                });
            });
        }

        function sync() {
            const current = text(source);
            const selected = !!current && !emptyLabels.test(current);
            box.dataset.hasSelection = String(selected);
            const separator = current.indexOf(' · ');
            const referenceCode = current.slice(0, separator);
            const hasCode = separator > 0 && /^[a-z0-9/-]+$/i.test(referenceCode);
            name.textContent = selected ? (hasCode ? current.slice(separator + 3) : current) : '';
            code.textContent = selected ? (text(codeSource) || (hasCode ? referenceCode : '')) : '';
            button.setAttribute('aria-label', selected ? 'Cambiar: ' + name.textContent : label);
        }

        pickers.set(button, sync);
        if (source) new MutationObserver(sync).observe(source, {
            attributes: true, attributeFilter: ['value'], childList: true, characterData: true, subtree: true
        });
        sync();
    }

    function mountWithin(root) {
        if (root.matches?.(selector)) mount(root);
        root.querySelectorAll?.(selector).forEach(mount);
    }
    function refresh() {
        document.querySelectorAll(selector).forEach(button => pickers.get(button)?.());
    }

    mountWithin(document);
    new MutationObserver(records => {
        for (const record of records) {
            for (const node of record.addedNodes) {
                if (node.nodeType === Node.ELEMENT_NODE) mountWithin(node);
            }
        }
    }).observe(document.body, {childList: true, subtree: true});
    document.addEventListener('close', refresh, true);
    document.addEventListener('input', refresh);
    document.addEventListener('change', refresh);
    document.addEventListener('hyt-picker-update', refresh);
    window.addEventListener('pageshow', refresh);
}

// Firma: FRANCO LARA - 11/11/2026 | Sincroniza la visibilidad de las filas de detalle con sus botones.
function initialize() {
if(runtime.initialized)return;
runtime.initialized=true;
initializeNavigation();
initializePopupPickers();
setDialog(document.querySelector('dialog[data-hyt-reopen="true"]'), true);
document.addEventListener('click',event=>{
    const toggle = event.target.closest('[data-hyt-row-toggle]');
    if (toggle) {
        const detail = document.getElementById(toggle.getAttribute('aria-controls'));
        if (detail) {
            const expanded = detail.hidden;
            detail.hidden = !expanded;
            toggle.setAttribute('aria-expanded', String(expanded));
        }
        return;
    }
    const opener=event.target.closest('[data-hyt-open]');
    if(opener)setDialog(document.getElementById(opener.dataset.hytOpen),true);
    const closer=event.target.closest('[data-hyt-close]');
    if(closer){const dialog=closer.closest('dialog');if(dialog?.getAttribute('aria-busy')!=='true'&&!dialog?.querySelector('[data-hyt-submitting=true]'))setDialog(dialog,false);}
});
// Los envíos nativos y su restauración se controlan en hyt-loading.js.

}
initialize();
