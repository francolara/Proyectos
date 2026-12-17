importScripts("./vendor/pdf-lib/pdf-lib-1.17.1.min.js");

// Firma: FRANCO LARA | Create date: 10/12/2026 | Une páginas elegidas y exporta las marcas de confirmación.
// Firma: FRANCO LARA | Create date: 13/12/2026 | Exporta las marcas con el tamaño y los márgenes de la vista previa.
self.addEventListener("message", async ({ data }) => {
    if (!Array.isArray(data)) {
        await exportPacket(data);
        return;
    }
    const files = data;
    try {
        const merged = await PDFLib.PDFDocument.create();
        for (const [index, file] of files.entries()) {
            self.postMessage({ progress: index + 1 });
            try {
                const source = await PDFLib.PDFDocument.load(await file.arrayBuffer());
                const pages = await merged.copyPages(source, source.getPageIndices());
                for (const page of pages) merged.addPage(page);
            } catch (error) {
                const reason = error instanceof PDFLib.EncryptedPDFError
                    ? "está protegido y no se puede unir."
                    : "no se pudo leer como PDF.";
                self.postMessage({ error: `«${file.name}» ${reason}` });
                return;
            }
        }

        if (merged.getPageCount() === 0) {
            self.postMessage({ error: "Los archivos seleccionados no contienen páginas." });
            return;
        }
        const bytes = await merged.save();
        self.postMessage({ bytes }, [bytes.buffer]);
    } catch {
        self.postMessage({ error: "No se pudo generar el PDF. Vuelve a intentarlo con archivos más pequeños." });
    }
});

function pdfPoint(transform, x, y) {
    const [a, b, c, d, e, f] = transform;
    const determinant = a * d - b * c;
    return { x: (d * (x - e) - c * (y - f)) / determinant,
        y: (-b * (x - e) + a * (y - f)) / determinant };
}

function drawMark(page, instructions, font, supported) {
    const { transform, rotation, detail, label } = instructions;
    if (detail) {
        const [x, y, width, height] = detail;
        const from = pdfPoint(transform, x, y);
        const to = pdfPoint(transform, x + width, y + height);
        page.drawRectangle({ x: Math.min(from.x, to.x), y: Math.min(from.y, to.y),
            width: Math.abs(to.x - from.x), height: Math.abs(to.y - from.y),
            color: PDFLib.rgb(1, .925, .286), opacity: .35 });
    }
    if (!label) return;

    const text = Array.from(label.text, char => supported.has(char.codePointAt(0)) ? char : '?').join('');
    const { padding = 4, height = label.size + 6, baseline = label.y + label.size + 1 } = label;
    const size = Math.min(label.size, (label.width - 2 * padding) / font.widthOfTextAtSize(text, 1));
    const width = font.widthOfTextAtSize(text, size) + 2 * padding;
    const x = label.x + (label.align === 'right' ? label.width - width : (label.width - width) / 2);
    const rotate = PDFLib.degrees(rotation);
    const scale = Math.hypot(transform[0], transform[1]);
    page.drawRectangle({ ...pdfPoint(transform, x, label.y + height), width: width / scale, height: height / scale,
        color: PDFLib.rgb(1, .965, .651), rotate });
    page.drawText(text, { ...pdfPoint(transform, x + padding, baseline), font, size: size / scale,
        color: PDFLib.rgb(.09, .09, .09), rotate });
}

async function exportPacket({ files, pages }) {
    try {
        const merged = await PDFLib.PDFDocument.create();
        const font = await merged.embedFont(PDFLib.StandardFonts.Helvetica);
        const supported = new Set(font.getCharacterSet());
        const ordered = new Array(pages.length);
        for (const [index, file] of files.entries()) {
            const entries = pages.map((entry, order) => ({ entry, order })).filter(item => item.entry.file === index);
            try {
                const source = await PDFLib.PDFDocument.load(file.bytes);
                const copies = await merged.copyPages(source, entries.map(item => item.entry.page));
                for (const [i, page] of copies.entries()) {
                    const { entry, order } = entries[i];
                    drawMark(page, entry, font, supported);
                    ordered[order] = page;
                }
            } catch (error) {
                const reason = error instanceof PDFLib.EncryptedPDFError
                    ? 'está protegido y no se puede unir.' : 'no se pudo procesar.';
                self.postMessage({ error: `«${file.name}» ${reason}` });
                return;
            }
        }
        for (const page of ordered) merged.addPage(page);
        const bytes = await merged.save();
        self.postMessage({ bytes }, [bytes.buffer]);
    } catch {
        self.postMessage({ error: 'No se pudo generar el PDF de confirmación.' });
    }
}
