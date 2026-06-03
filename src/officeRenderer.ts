import { App, TFile } from 'obsidian';
import { renderDocx } from './renderers/docxRenderer';
import { renderPdfConversion } from './renderers/pdfRenderer';
import { renderXlsx } from './renderers/xlsxRenderer';
import { isFrontendRenderedOfficeExtension, isPdfConvertedOfficeExtension, normalizeOfficeExtension } from './officeFiles';

export interface RenderOfficeFileOptions {
    allowPdfConversion?: boolean;
    loadingEl?: HTMLElement;
}

export async function renderOfficeFile(
    app: App,
    file: TFile,
    container: HTMLElement,
    options: RenderOfficeFileOptions = {}
) {
    const extension = normalizeOfficeExtension(file.extension);

    if (extension === 'docx') {
        const buffer = await app.vault.readBinary(file);
        await renderDocx(buffer, container);
        return;
    }

    if (isFrontendRenderedOfficeExtension(extension)) {
        const buffer = await app.vault.readBinary(file);
        await renderXlsx(buffer, container);
        return;
    }

    if (isPdfConvertedOfficeExtension(extension)) {
        if (options.allowPdfConversion === false) {
            throw new Error(`${file.name} requires background PDF conversion and cannot be embedded inline.`);
        }

        options.loadingEl?.setText(`Converting ${file.name} to PDF using background service. This may take a few seconds...`);
        await renderPdfConversion(file, app, container);
        return;
    }

    throw new Error('Unsupported file type');
}
