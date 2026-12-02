// Firma: FRANCO LARA - 01/12/2026 | Digitar fechas y saltar al mes y año en los formularios HYT.
// Firma: FRANCO LARA - 05/11/2026 | Cabecera HYT y posicionamiento limitado a la ventana en todos los calendarios.
// Firma: FRANCO LARA - 03/11/2026 | Calendario FralseCont con limpieza de paneles y eventos para formularios emergentes.
const hytDateScopes=new WeakMap();
window.hytDisposeDates=function(root){const scope=hytDateScopes.get(root);if(scope){scope.controller.abort();scope.panels.forEach(panel=>panel.remove());hytDateScopes.delete(root);}};
window.hytInitDates = function (root = document) {
    window.hytDisposeDates(root);const scope={controller:new AbortController(),panels:[]};hytDateScopes.set(root,scope);
    const culture = "es-PE";
    const todayValue = () => {
        const parts=Object.fromEntries(new Intl.DateTimeFormat('en-CA',{timeZone:'America/Lima',year:'numeric',month:'2-digit',day:'2-digit'}).formatToParts(new Date()).map(p=>[p.type,p.value]));
        return new Date(+parts.year,+parts.month-1,+parts.day);
    };
    const dateInputs = Array.from(root.querySelectorAll("input[type='date']"));
    if (dateInputs.length === 0) {
        return;
    }

    const monthFormatter = new Intl.DateTimeFormat(culture, { month: "long" });
    const monthOptions = Array.from({ length: 12 }, (_, month) =>
        `<option value="${month}">${monthFormatter.format(new Date(2026, month, 1))}</option>`
    ).join("");
    const weekdayFormatter = new Intl.DateTimeFormat(culture, { weekday: "short", timeZone: "UTC" });
    const weekdayReference = new Date(Date.UTC(2026, 6, 6));
    const weekdayLabels = Array.from({ length: 7 }, function (_, index) {
        const date = new Date(weekdayReference);
        date.setUTCDate(weekdayReference.getUTCDate() + index);
        return weekdayFormatter.format(date).replace(".", "").slice(0, 2).toUpperCase();
    });

    let activePicker = null;

    const makeDate = function (year, month, day = 1) {
        const date = new Date(0);
        date.setHours(0, 0, 0, 0);
        date.setFullYear(year, month, day);
        return date;
    };

    const parseValue = function (value) {
        if (!value || !/^\d{4}-\d{2}-\d{2}$/.test(value)) {
            return null;
        }

        const parts = value.split("-").map(Number);
        const date = makeDate(parts[0], parts[1] - 1, parts[2]);
        return parts[0] > 0 && formatValue(date) === value ? date : null;
    };

    const formatDisplay = function (value) {
        const parsed = parseValue(value);
        if (!parsed) {
            return "";
        }

        const day = String(parsed.getDate()).padStart(2, "0");
        const month = String(parsed.getMonth() + 1).padStart(2, "0");
        const year = String(parsed.getFullYear()).padStart(4, "0");
        return `${day}/${month}/${year}`;
    };

    const formatValue = function (date) {
        const year = String(date.getFullYear()).padStart(4, "0");
        const month = String(date.getMonth() + 1).padStart(2, "0");
        const day = String(date.getDate()).padStart(2, "0");
        return `${year}-${month}-${day}`;
    };

    const compareDateOnly = function (left, right) {
        return left.getFullYear() === right.getFullYear()
            && left.getMonth() === right.getMonth()
            && left.getDate() === right.getDate();
    };

    const closeActivePicker = function (restoreFocus = false) {
        if (!activePicker) {
            return;
        }

        activePicker.root.classList.remove("is-open");
        activePicker.panel.hidden = true;
        activePicker.trigger.setAttribute("aria-expanded", "false");
        if (restoreFocus) activePicker.trigger.focus();
        activePicker = null;
    };

    const positionPickerPanel = function (picker) {
        if (!picker || picker.panel.hidden) {
            return;
        }

        const rootRect = picker.root.getBoundingClientRect();
        const margin = 12;
        const preferredWidth = Math.min(Math.max(rootRect.width, 360), window.innerWidth - margin * 2);

        picker.panel.style.width = `${preferredWidth}px`;
        picker.panel.style.minWidth = `${preferredWidth}px`;
        picker.panel.style.maxWidth = `${preferredWidth}px`;

        const panelRect = picker.panel.getBoundingClientRect();
        const availableBelow = window.innerHeight - rootRect.bottom - margin;
        const availableAbove = rootRect.top - margin;
        const openUpwards = panelRect.height > availableBelow && availableAbove > availableBelow;

        let top = openUpwards
            ? rootRect.top - panelRect.height - 8
            : rootRect.bottom + 8;

        let left = rootRect.left;
        const maxLeft = window.innerWidth - panelRect.width - margin;
        left = Math.min(Math.max(left, margin), Math.max(margin, maxLeft));

        if (top < margin) {
            top = margin;
        }

        top = Math.min(Math.max(top, margin), Math.max(margin, window.innerHeight - panelRect.height - margin));
        picker.panel.style.top = `${top}px`;
        picker.panel.style.left = `${left}px`;
    };

    const renderCalendar = function (picker) {
        const month = picker.panel.querySelector("[data-calendar-month]");
        const year = picker.panel.querySelector("[data-calendar-year]");
        const grid = picker.panel.querySelector("[data-calendar-grid]");
        const selectedDate = parseValue(picker.original.value);
        const minDate = parseValue(picker.original.min);
        const maxDate = parseValue(picker.original.max);
        const today = todayValue();

        month.value = picker.viewDate.getMonth();
        year.value = picker.viewDate.getFullYear();
        grid.innerHTML = "";
        picker.panel.querySelector("[data-calendar-clear]").disabled = picker.original.required;
        picker.panel.querySelector("[data-calendar-today]").disabled =
            Boolean((minDate && today < minDate) || (maxDate && today > maxDate));

        const start = makeDate(picker.viewDate.getFullYear(), picker.viewDate.getMonth());
        const leadingDays = (start.getDay() + 6) % 7;
        const totalCells = 42;

        for (let index = 0; index < totalCells; index += 1) {
            const dayDate = new Date(start);
            dayDate.setDate(start.getDate() - leadingDays + index);

            const button = document.createElement("button");
            button.type = "button";
            button.className = "app-date-picker-day";
            button.textContent = String(dayDate.getDate());
            button.dataset.value = formatValue(dayDate);
            button.setAttribute("aria-label", dayDate.toLocaleDateString(culture, {dateStyle:"full"}));

            if (dayDate.getMonth() !== picker.viewDate.getMonth()) {
                button.classList.add("is-other-month");
            }

            if (compareDateOnly(dayDate, today)) {
                button.classList.add("is-today");
            }

            if (selectedDate && compareDateOnly(dayDate, selectedDate)) {
                button.classList.add("is-selected");
            }

            if (dayDate.getFullYear() < 1 || dayDate.getFullYear() > 9999
                || (minDate && dayDate < minDate) || (maxDate && dayDate > maxDate)) {
                button.disabled = true;
            }

            button.addEventListener("click", function () {
                picker.original.value = button.dataset.value;
                picker.display.value = formatDisplay(button.dataset.value);
                picker.original.dispatchEvent(new Event("input", { bubbles: true }));
                picker.original.dispatchEvent(new Event("change", { bubbles: true }));
                closeActivePicker(true);
            });

            grid.appendChild(button);
        }
    };

    const openPicker = function (picker) {
        if (picker.disabled) {
            return;
        }

        if (activePicker && activePicker !== picker) {
            closeActivePicker();
        }

        const selectedDate = parseValue(picker.original.value);
        const referenceDate = selectedDate || todayValue();
        picker.viewDate = makeDate(referenceDate.getFullYear(), referenceDate.getMonth());

        renderCalendar(picker);
        picker.root.classList.add("is-open");
        picker.panel.hidden = false;
        picker.trigger.setAttribute("aria-expanded", "true");
        activePicker = picker;
        positionPickerPanel(picker);
        picker.panel.querySelector(".is-selected:not(:disabled), .app-date-picker-day:not(:disabled)")?.focus();
    };

    const createPicker = function (original) {
        if (original.dataset.calendarEnhanced === "true") {
            return;
        }

        original.dataset.calendarEnhanced = "true";

        const originalId = original.id || `date-${Math.random().toString(36).slice(2, 8)}`;
        const displayId = `${originalId}__display`;
        const wrapper = document.createElement("div");
        wrapper.className = "app-date-picker";

        const control = document.createElement("div");
        control.className = `app-date-picker-control${(original.disabled || original.readOnly) ? " is-disabled" : ""}`;

        const display = document.createElement("input");
        display.type = "text";
        display.className = "form-control app-date-picker-display";
        display.id = displayId;
        display.readOnly = original.readOnly;
        display.required = original.required;
        display.placeholder = "dd/mm/aaaa";
        display.spellcheck = false;
        display.value = formatDisplay(original.value);
        display.disabled = original.disabled;
        display.autocomplete = "off";

        const trigger = document.createElement("button");
        trigger.type = "button";
        trigger.className = "app-date-picker-trigger";
        trigger.innerHTML = "<svg width='20' height='20' viewBox='0 0 24 24' fill='none' stroke='currentColor' stroke-width='1.6' aria-hidden='true'><rect x='3' y='5' width='18' height='16' rx='2'/><path d='M7 3v4m10-4v4M3 11h18'/></svg>";
        trigger.setAttribute("aria-label", "Abrir calendario");
        trigger.setAttribute("aria-expanded", "false");
        trigger.disabled = (original.disabled || original.readOnly);

        const panel = document.createElement("div");
        panel.className = "app-date-picker-panel";
        panel.hidden = true;
        panel.setAttribute("role", "dialog");
        panel.setAttribute("aria-label", "Calendario");
        panel.innerHTML = `
            <div class="app-date-picker-banner">Seleccionar fecha</div>
            <div class="app-date-picker-header">
                <button type="button" class="app-date-picker-nav" data-calendar-prev aria-label="Mes anterior">
                    <span aria-hidden="true">‹</span>
                </button>
                <div class="app-date-picker-title">
                    <select data-calendar-month aria-label="Mes">${monthOptions}</select>
                    <input type="number" data-calendar-year aria-label="Año" min="1" max="9999" step="1" inputmode="numeric">
                </div>
                <button type="button" class="app-date-picker-nav" data-calendar-next aria-label="Mes siguiente">
                    <span aria-hidden="true">›</span>
                </button>
            </div>
            <div class="app-date-picker-weekdays">${weekdayLabels.map(label => `<span>${label}</span>`).join("")}</div>
            <div class="app-date-picker-grid" data-calendar-grid></div>
            <div class="app-date-picker-footer">
                <button type="button" data-calendar-clear>Limpiar</button>
                <button type="button" data-calendar-today>Hoy</button>
            </div>`;

        original.parentNode.insertBefore(wrapper, original);
        wrapper.appendChild(control);
        control.appendChild(display);
        control.appendChild(trigger);
        wrapper.appendChild(original);
        (original.closest("dialog") || document.body).appendChild(panel);scope.panels.push(panel);

        original.classList.add("app-date-picker-native");
        original.tabIndex = -1;

        if (original.id) {
            document.querySelectorAll(`label[for='${originalId}']`).forEach(function (label) {
                label.setAttribute("for", display.id);
            });
        }

        const picker = {
            root: wrapper,
            original: original,
            display: display,
            trigger: trigger,
            panel: panel,
            viewDate: parseValue(original.value) || todayValue(),
            disabled: (original.disabled || original.readOnly)
        };

        const syncTypedDate = function () {
            const text = display.value.trim();
            const parts = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(text);
            const value = parts ? `${parts[3]}-${parts[2].padStart(2, "0")}-${parts[1].padStart(2, "0")}` : "";
            original.value = parseValue(value) ? value : "";

            let message = "";
            if (text && !original.value) {
                message = "Ingrese una fecha válida en formato dd/mm/aaaa.";
            } else if (original.validity.rangeUnderflow) {
                message = `La fecha mínima es ${formatDisplay(original.min)}.`;
            } else if (original.validity.rangeOverflow) {
                message = `La fecha máxima es ${formatDisplay(original.max)}.`;
            }
            display.setCustomValidity(message);
            display.removeAttribute("aria-invalid");
        };

        display.addEventListener("input", function (event) {
            event.stopPropagation();
            syncTypedDate();
            original.dispatchEvent(new Event("input", { bubbles: true }));
        });

        display.addEventListener("change", function (event) {
            event.stopPropagation();
            syncTypedDate();
            if (display.validity.valid) {
                original.dispatchEvent(new Event("change", { bubbles: true }));
            } else {
                display.setAttribute("aria-invalid", "true");
            }
        });

        display.addEventListener("invalid", function () {
            display.setAttribute("aria-invalid", "true");
        });

        trigger.addEventListener("click", function () {
            if (activePicker === picker) {
                closeActivePicker();
                return;
            }

            openPicker(picker);
        });

        const goToMonth = function (year, month) {
            const date = makeDate(year, month);
            if (date.getFullYear() >= 1 && date.getFullYear() <= 9999) {
                picker.viewDate = date;
            }
            renderCalendar(picker);
        };

        const month = panel.querySelector("[data-calendar-month]");
        const year = panel.querySelector("[data-calendar-year]");
        month.addEventListener("change", () => goToMonth(picker.viewDate.getFullYear(), Number(month.value)));
        year.addEventListener("input", () => {
            if (year.value.length === 4 && year.validity.valid) {
                goToMonth(year.valueAsNumber, picker.viewDate.getMonth());
            }
        });
        year.addEventListener("change", () => {
            if (year.value && year.validity.valid && year.valueAsNumber !== picker.viewDate.getFullYear()) {
                goToMonth(year.valueAsNumber, picker.viewDate.getMonth());
            } else {
                year.value = picker.viewDate.getFullYear();
            }
        });
        year.addEventListener("keydown", event => {
            if (event.key === "Enter") {
                event.preventDefault();
                year.blur();
            }
        });

        panel.querySelector("[data-calendar-prev]").addEventListener("click", () =>
            goToMonth(picker.viewDate.getFullYear(), picker.viewDate.getMonth() - 1));
        panel.querySelector("[data-calendar-next]").addEventListener("click", () =>
            goToMonth(picker.viewDate.getFullYear(), picker.viewDate.getMonth() + 1));

        panel.querySelector("[data-calendar-clear]").addEventListener("click", function () {
            if (picker.original.required) {
                return;
            }

            picker.original.value = "";
            picker.display.value = "";
            picker.original.dispatchEvent(new Event("input", { bubbles: true }));
            picker.original.dispatchEvent(new Event("change", { bubbles: true }));
            closeActivePicker(true);
        });

        panel.querySelector("[data-calendar-today]").addEventListener("click", function () {
            const today = todayValue();
            picker.original.value = formatValue(today);
            picker.display.value = formatDisplay(picker.original.value);
            picker.original.dispatchEvent(new Event("input", { bubbles: true }));
            picker.original.dispatchEvent(new Event("change", { bubbles: true }));
            closeActivePicker(true);
        });

        original.addEventListener("invalid", event => {
            event.preventDefault();
            display.setAttribute("aria-invalid", "true");
            display.focus();
        });
        const refreshDisplay = function () {
            display.setCustomValidity("");
            display.removeAttribute("aria-invalid");
            display.value = formatDisplay(original.value);
        };
        original.addEventListener("change", refreshDisplay);
        original.form?.addEventListener("reset", () => queueMicrotask(refreshDisplay),
            { signal: scope.controller.signal });
    };

    dateInputs.forEach(createPicker);

    document.addEventListener("click", function (event) {
        if (!activePicker) {
            return;
        }

        if (activePicker.root.contains(event.target) || activePicker.panel.contains(event.target)) {
            return;
        }

        closeActivePicker();
    }, {signal:scope.controller.signal});

    window.addEventListener("resize", function () {
        if (activePicker) {
            positionPickerPanel(activePicker);
        }
    }, {signal:scope.controller.signal});

    window.addEventListener("scroll", function () {
        if (activePicker) {
            positionPickerPanel(activePicker);
        }
    }, {capture:true,signal:scope.controller.signal});

    document.addEventListener("keydown", function (event) {
        if (event.key === "Escape") {
            closeActivePicker(true);
        }
    }, {signal:scope.controller.signal});
};
document.addEventListener("DOMContentLoaded", () => window.hytInitDates());
