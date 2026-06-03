export const FRONTEND_RENDERED_OFFICE_EXTENSIONS = ['docx', 'xlsx', 'xls', 'csv', 'tsv', 'ods'] as const;
export const PDF_CONVERTED_OFFICE_EXTENSIONS = ['doc', 'ppt', 'pptx'] as const;
export const SUPPORTED_OFFICE_EXTENSIONS = [
    ...FRONTEND_RENDERED_OFFICE_EXTENSIONS,
    ...PDF_CONVERTED_OFFICE_EXTENSIONS,
] as const;

export function normalizeOfficeExtension(extension: string | null | undefined) {
    return (extension ?? '').trim().replace(/^\./, '').toLowerCase();
}

export function isFrontendRenderedOfficeExtension(extension: string | null | undefined) {
    return FRONTEND_RENDERED_OFFICE_EXTENSIONS.includes(
        normalizeOfficeExtension(extension) as typeof FRONTEND_RENDERED_OFFICE_EXTENSIONS[number]
    );
}

export function isPdfConvertedOfficeExtension(extension: string | null | undefined) {
    return PDF_CONVERTED_OFFICE_EXTENSIONS.includes(
        normalizeOfficeExtension(extension) as typeof PDF_CONVERTED_OFFICE_EXTENSIONS[number]
    );
}

export function isSupportedOfficeExtension(extension: string | null | undefined) {
    return SUPPORTED_OFFICE_EXTENSIONS.includes(
        normalizeOfficeExtension(extension) as typeof SUPPORTED_OFFICE_EXTENSIONS[number]
    );
}

export function normalizeEmbedSource(source: string | null | undefined) {
    return (source ?? '').trim().split('|')[0].trim();
}

export function getOfficeExtensionFromPath(path: string | null | undefined) {
    const normalizedPath = normalizeEmbedSource(path);
    const match = normalizedPath.match(/\.([^./\\?#]+)(?:[?#].*)?$/);
    return normalizeOfficeExtension(match?.[1]);
}
