import { FileView, TFile, WorkspaceLeaf } from 'obsidian';
import { isSupportedOfficeExtension } from './officeFiles';
import { renderOfficeFile } from './officeRenderer';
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
        return isSupportedOfficeExtension(extension);
    }

    async onLoadFile(file: TFile) {
        const container = this.contentEl;
        container.empty();
        container.addClass('office-preview-container');

        // Loading state
        const loadingEl = container.createEl('div', { text: `Loading ${file.name}...`, cls: 'office-loading' });

        try {
            await renderOfficeFile(this.app, file, container, {
                allowPdfConversion: true,
                loadingEl,
            });
            loadingEl.remove();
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
