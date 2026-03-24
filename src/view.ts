import { FileView, TFile, WorkspaceLeaf } from 'obsidian';
import { renderDocx } from './renderers/docxRenderer';
import { renderXlsx } from './renderers/xlsxRenderer';
import { renderPdfConversion } from './renderers/pdfRenderer';
import OfficePreviewPlugin from './main';

export const VIEW_TYPE_OFFICE = 'office-preview-view';

export class OfficeFileView extends FileView {
    plugin: OfficePreviewPlugin;

    constructor(leaf: WorkspaceLeaf, plugin: OfficePreviewPlugin) {
        super(leaf);
        this.plugin = plugin;
    }

    getViewType() {
        return VIEW_TYPE_OFFICE;
    }

    getDisplayText() {
        return this.file ? this.file.basename : 'Office Preview';
    }

    getIcon() {
        return 'document';
    }

    canAcceptExtension(extension: string) {
        return ['docx', 'doc', 'xlsx', 'xls', 'csv', 'tsv', 'ods', 'ppt', 'pptx'].includes(extension);
    }

    async onLoadFile(file: TFile) {
        const container = this.contentEl;
        container.empty();
        container.addClass('office-preview-container');

        // Loading state
        const loadingEl = container.createEl('div', { text: `Loading ${file.name}...`, cls: 'office-loading' });

        try {
            if (['docx'].includes(file.extension)) {
                const buffer = await this.app.vault.readBinary(file);
                loadingEl.remove();
                await renderDocx(buffer, container);
            } else if (['xlsx', 'xls', 'csv', 'tsv', 'ods'].includes(file.extension)) {
                const buffer = await this.app.vault.readBinary(file);
                loadingEl.remove();
                await renderXlsx(buffer, container);
            } else if (['doc', 'ppt', 'pptx'].includes(file.extension)) {
                // 这些格式需要借助底层 COM 进行 PDF 转换
                loadingEl.setText(`Converting ${file.name} to PDF using background service. This may take a few seconds...`);
                await renderPdfConversion(file, this.app, container);
                loadingEl.remove();
            } else {
                loadingEl.remove();
                container.setText('Unsupported file type');
            }
        } catch (e) {
            console.error('Failed to load office file:', e);
            loadingEl.remove();
            container.createEl('div', { text: `Error loading file: ${e instanceof Error ? e.message : String(e)}`, cls: 'office-error' });
        }
    }

    async onUnloadFile(file: TFile) {
        this.contentEl.empty();
    }

    clear() {
        this.contentEl.empty();
    }
}
