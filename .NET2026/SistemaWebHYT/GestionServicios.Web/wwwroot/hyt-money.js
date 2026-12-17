// Firma: FRANCO LARA | Create date: 10/12/2026 | Completa los dos decimales de la cantidad de OC y admite coma o punto.
// Firma: FRANCO LARA | Create date: 02/12/2026 | Reconoce los importes de los maestros sin formatear identificadores.
// Firma: FRANCO LARA | Create date: 01/12/2026 | Formatea importes al cargar, al salir del campo y al guardar.
(() => {
    const selector = 'input[data-hyt-money], input.hyt-money[inputmode="decimal"]';

    function formatMoney(input) {
        if (input.dataset.hytMoney === "calculation" && input.form?.elements.Calculation?.value !== "IMPORTE") {
            return;
        }

        if (input.dataset.hytMoney === "quantity") {
            const quantity = /^([0-9]{1,17})(?:([.,])([0-9]{1,2}))?$/.exec(input.value.trim());
            if (quantity) {
                const [, integer, separator = ".", fraction = ""] = quantity;
                input.value = integer + separator + fraction.padEnd(2, "0");
            }
            return;
        }

        const parts = /^(-?\d+)(?:\.(\d*))?$/.exec(input.value.trim());
        if (!parts) return;

        const decimals = (parts[2] ?? "").replace(/0+$/, "");
        // Preserve significant digits for unit prices and existing validation.
        if (decimals.length > 2) return;
        input.value = `${parts[1]}.${decimals.padEnd(2, "0")}`;
    }

    function formatFields(root) {
        if (root instanceof HTMLInputElement && root.matches(selector)) formatMoney(root);
        root.querySelectorAll(selector).forEach(formatMoney);
    }

    formatFields(document);

    document.addEventListener("focusout", event => {
        if (event.target.matches(selector)) formatMoney(event.target);
    });

    document.addEventListener("change", event => {
        if (event.target.matches("select[name='Calculation']") && event.target.form) {
            formatFields(event.target.form);
        }
    });

    document.addEventListener("submit", event => {
        Array.from(event.target.elements).filter(field => field.matches(selector)).forEach(formatMoney);
    }, true);

    document.addEventListener("reset", event => {
        queueMicrotask(() => formatFields(event.target));
    });

    // Include rows and forms inserted from templates or loaded in dialogs.
    const observer = new MutationObserver(records => {
        for (const record of records) {
            for (const node of record.addedNodes) {
                if (node instanceof Element) formatFields(node);
            }
        }
    });
    observer.observe(document.body, { childList: true, subtree: true });
})();
