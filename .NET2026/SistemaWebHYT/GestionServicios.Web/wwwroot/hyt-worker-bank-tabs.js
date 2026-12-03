const bankTabs = document.querySelector('[data-worker-bank-tabs], [data-supplier-bank-tabs]');
if (bankTabs) {
    const tabs = [...bankTabs.querySelectorAll('[role="tab"]')];
    const panels = tabs.map(tab => document.getElementById(tab.getAttribute('aria-controls')));

    function select(index, focus = false) {
        tabs.forEach((tab, position) => {
            const active = position === index;
            tab.setAttribute('aria-selected', String(active));
            tab.tabIndex = active ? 0 : -1;
            panels[position].hidden = !active;
        });
        if (focus) tabs[index].focus();
    }

    tabs.forEach((tab, index) => tab.addEventListener('click', () => select(index)));
    bankTabs.addEventListener('keydown', event => {
        const index = tabs.indexOf(event.target);
        if (index < 0 || !['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) return;
        event.preventDefault();
        const next = event.key === 'Home' ? 0 : event.key === 'End' ? tabs.length - 1
            : (index + (event.key === 'ArrowRight' ? 1 : tabs.length - 1)) % tabs.length;
        select(next, true);
    });
    panels[0].closest('form').addEventListener('invalid', event => {
        const index = panels.findIndex(panel => panel.contains(event.target));
        if (index >= 0 && panels[index].hidden) select(index);
    }, true);
    select(panels[1].dataset.bankError === 'true' ? 1 : 0);
    bankTabs.hidden = false;
}
