import { renderAsync } from 'docx-preview';

export async function renderDocx(buffer: ArrayBuffer, container: HTMLElement) {
    const docxContainer = container.createEl('div', { cls: 'docx-viewer-wrapper' });
    try {
        await renderAsync(buffer, docxContainer, docxContainer, {
            inWrapper: true,
            ignoreWidth: false,
            ignoreHeight: false,
            ignoreFonts: false,
            breakPages: true,
            useBase64URL: true,
        });
    } catch (err) {
        throw new Error(`DOCX Render Error: ${err}`);
    }
}
