importScripts("./vendor/pdf-lib/pdf-lib-1.17.1.min.js");

self.addEventListener("message", async ({ data: files }) => {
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
