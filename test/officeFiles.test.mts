import assert from 'node:assert/strict';
import test from 'node:test';

import {
    getOfficeExtensionFromPath,
    isFrontendRenderedOfficeExtension,
    isSupportedOfficeExtension,
    normalizeEmbedSource,
    normalizeOfficeExtension,
} from '../src/officeFiles.ts';

test('normalizes office extensions for renderer dispatch', () => {
    assert.equal(normalizeOfficeExtension('.DOCX'), 'docx');
    assert.equal(normalizeOfficeExtension('  XLSX  '), 'xlsx');
});

test('recognizes frontend-rendered office extensions case-insensitively', () => {
    assert.equal(isFrontendRenderedOfficeExtension('xlsx'), true);
    assert.equal(isFrontendRenderedOfficeExtension('XLSX'), true);
    assert.equal(isFrontendRenderedOfficeExtension('.docx'), true);
    assert.equal(isFrontendRenderedOfficeExtension('pptx'), false);
});

test('recognizes all registered office preview extensions', () => {
    assert.equal(isSupportedOfficeExtension('pptx'), true);
    assert.equal(isSupportedOfficeExtension('doc'), true);
    assert.equal(isSupportedOfficeExtension('md'), false);
});

test('normalizes obsidian embed sources before vault link resolution', () => {
    assert.equal(normalizeEmbedSource('  Reports/Q2.xlsx|Quarterly report  '), 'Reports/Q2.xlsx');
    assert.equal(normalizeEmbedSource('example.xlsx'), 'example.xlsx');
});

test('extracts office extension from link paths', () => {
    assert.equal(getOfficeExtensionFromPath('Reports/Q2.XLSX'), 'xlsx');
    assert.equal(getOfficeExtensionFromPath('example.xlsx|Quarterly report'), 'xlsx');
    assert.equal(getOfficeExtensionFromPath('notes/example'), '');
});
