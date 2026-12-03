const utility = document.querySelector("[data-pdf-merge]");
const input = utility.querySelector("input[type=file]");
const list = utility.querySelector("ol");
const template = utility.querySelector("template");
const downloadButton = utility.querySelector("[data-pdf-download]");
const error = utility.querySelector("[data-pdf-error]");
const status = utility.querySelector("[data-pdf-status]");
const maximumBytes = 50 * 1024 * 1024;
const files = [];
let worker = null;
let draggedIndex = null;

function showError(message = "") {
    error.textContent = message;
    error.hidden = !message;
}

function renderFiles() {
    list.replaceChildren();
    list.hidden = files.length === 0;
    input.disabled = worker !== null;
    downloadButton.disabled = worker !== null || files.length < 2;
    files.forEach((file, index) => {
        const row = template.content.firstElementChild.cloneNode(true);
        row.dataset.index = index;
        row.draggable = worker === null;
        row.querySelector(".hyt-pdf-file-name").textContent = file.name;
        for (const button of row.querySelectorAll("button")) {
            const action = button.dataset.pdfAction;
            button.disabled = worker !== null ||
                (action === "up" && index === 0) ||
                (action === "down" && index === files.length - 1);
            button.setAttribute("aria-label", `${button.textContent} ${file.name}`);
        }
        list.append(row);
    });
}

function moveFile(from, to) {
    if (from === to) return;
    const [file] = files.splice(from, 1);
    files.splice(to, 0, file);
    renderFiles();
    status.textContent = `${file.name} quedó en la posición ${to + 1}.`;
}

input.addEventListener("change", () => {
    showError();
    let total = files.reduce((bytes, file) => bytes + file.size, 0);
    const rejected = [];
    for (const file of input.files) {
        if (!file.name.toLowerCase().endsWith(".pdf") || file.size === 0) {
            rejected.push(`«${file.name}» debe ser un PDF con contenido.`);
        } else if (total + file.size > maximumBytes) {
            rejected.push(`«${file.name}» supera el límite total de 50 MB.`);
        } else {
            files.push(file);
            total += file.size;
        }
    }
    input.value = "";
    if (rejected.length) showError(rejected.join(" "));
    status.textContent = files.length ? `Archivos seleccionados: ${files.length}.` : "";
    renderFiles();
});

list.addEventListener("click", (event) => {
    const button = event.target.closest("[data-pdf-action]");
    if (!button || worker) return;

    const index = Number(button.closest("li").dataset.index);
    const action = button.dataset.pdfAction;
    if (action === "remove") {
        const [removed] = files.splice(index, 1);
        status.textContent = `Se quitó ${removed.name}.`;
        showError();
        renderFiles();
        const next = list.children[Math.min(index, files.length - 1)];
        (next?.querySelector('[data-pdf-action="remove"]') ?? input).focus();
        return;
    }

    const target = index + (action === "up" ? -1 : 1);
    moveFile(index, target);
    const row = list.children[target];
    (row.querySelector(`[data-pdf-action="${action}"]:enabled`) ?? row.querySelector("button:enabled")).focus();
});

list.addEventListener("dragstart", (event) => {
    const row = event.target.closest("li");
    if (!row || worker) return;
    draggedIndex = Number(row.dataset.index);
    event.dataTransfer.setData("text/plain", String(draggedIndex + 1));
    event.dataTransfer.effectAllowed = "move";
});

list.addEventListener("dragover", (event) => {
    if (draggedIndex === null || !event.target.closest("li")) return;
    event.preventDefault();
    event.dataTransfer.dropEffect = "move";
});

list.addEventListener("drop", (event) => {
    const row = event.target.closest("li");
    if (draggedIndex === null || !row || worker) return;
    event.preventDefault();
    moveFile(draggedIndex, Number(row.dataset.index));
    draggedIndex = null;
});

list.addEventListener("dragend", () => { draggedIndex = null; });

function finish() {
    worker?.terminate();
    worker = null;
    renderFiles();
    downloadButton.focus();
}

downloadButton.addEventListener("click", () => {
    if (files.length < 2 || worker) return;
    showError();
    status.textContent = "Preparando el PDF…";
    try {
        worker = new Worker(utility.dataset.workerUrl);
        worker.addEventListener("error", () => {
            status.textContent = "";
            showError("No se pudo iniciar el procesamiento de los PDF.");
            finish();
        });
        worker.addEventListener("message", ({ data }) => {
            if (data.progress) {
                status.textContent = `Procesando archivo ${data.progress} de ${files.length}…`;
                return;
            }
            if (data.error) {
                status.textContent = "";
                showError(data.error);
            } else {
                const url = URL.createObjectURL(new Blob([data.bytes], { type: "application/pdf" }));
                const link = document.createElement("a");
                link.href = url;
                link.download = "PDF-unificado.pdf";
                document.body.append(link);
                link.click();
                link.remove();
                setTimeout(() => URL.revokeObjectURL(url), 60_000);
                status.textContent = "PDF unificado. Se inició la descarga.";
            }
            finish();
        });
        worker.postMessage(files);
        renderFiles();
    } catch {
        status.textContent = "";
        showError("No se pudo iniciar el procesamiento de los PDF.");
        finish();
    }
});

renderFiles();
