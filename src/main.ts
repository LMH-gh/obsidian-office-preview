import { Plugin } from 'obsidian';
import { OfficeFileView, VIEW_TYPE_OFFICE } from './view';

export default class OfficePreviewPlugin extends Plugin {
    async onload() {
        this.registerView(
            VIEW_TYPE_OFFICE,
            (leaf) => new OfficeFileView(leaf, this)
        );

        // 注册劫持自定义的附件后缀，包含更多电子表格和由于技术限制需底层转码的旧版和演示文稿格式
        this.registerExtensions(['docx', 'doc', 'xlsx', 'xls', 'csv', 'tsv', 'ods', 'ppt', 'pptx'], VIEW_TYPE_OFFICE);
    }

    async unload() {
        // cleanup if needed
    }
}
