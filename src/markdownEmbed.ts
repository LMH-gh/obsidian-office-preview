import { App, MarkdownPostProcessorContext, TFile } from 'obsidian';
import { getOfficeExtensionFromPath, isFrontendRenderedOfficeExtension, normalizeEmbedSource } from './officeFiles';
import { renderOfficeFile } from './officeRenderer';

function getInternalEmbedElements(el: HTMLElement) {
    const embeds = Array.from(el.querySelectorAll<HTMLElement>('.internal-embed[src]'));

    if (el.matches('.internal-embed[src]')) {
        embeds.unshift(el);
    }

    return embeds;
}

function createEmbedContainer(file: TFile) {
    const container = document.createElement('div');
    container.classList.add('office-preview-embed');
    container.dataset.officePreviewSource = file.path;
    return container;
}

function createError(container: HTMLElement, error: unknown) {
    container.empty();
    container.createEl('div', {
        text: `Error loading embedded office file: ${error instanceof Error ? error.message : String(error)}`,
        cls: 'office-error',
    });
}

export async function renderOfficeEmbeds(app: App, el: HTMLElement, ctx: MarkdownPostProcessorContext) {
    const embedElements = getInternalEmbedElements(el);

    for (const embedEl of embedElements) {
        const source = normalizeEmbedSource(embedEl.getAttribute('src'));
        const extension = getOfficeExtensionFromPath(source);

        if (!isFrontendRenderedOfficeExtension(extension)) {
            continue;
        }

        const file = app.metadataCache.getFirstLinkpathDest(source, ctx.sourcePath);

        if (!(file instanceof TFile) || !isFrontendRenderedOfficeExtension(file.extension)) {
            continue;
        }

        const container = createEmbedContainer(file);
        const loadingEl = container.createEl('div', {
            text: `Loading ${file.name}...`,
            cls: 'office-loading',
        });

        embedEl.replaceWith(container);

        try {
            await renderOfficeFile(app, file, container, {
                allowPdfConversion: false,
            });
            loadingEl.remove();
        } catch (error) {
            createError(container, error);
        }
    }
}
