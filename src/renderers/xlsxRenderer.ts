import * as XLSX from 'xlsx';

export async function renderXlsx(buffer: ArrayBuffer, container: HTMLElement) {
    const workbook = XLSX.read(buffer, { type: 'array' });
    if (!workbook.SheetNames.length) {
        container.setText('Empty Excel file');
        return;
    }
    
    // Create tabs container
    const tabsContainer = container.createEl('div', { cls: 'xlsx-tabs' });
    const contentContainer = container.createEl('div', { cls: 'xlsx-content' });
    
    let activeTab: HTMLElement | null = null;
    let activeContent: HTMLElement | null = null;

    workbook.SheetNames.forEach((sheetName, index) => {
        const sheet = workbook.Sheets[sheetName];
        
        // Tab button
        const tabBtn = tabsContainer.createEl('button', { text: sheetName, cls: 'xlsx-tab-btn' });
        
        // Tab content
        const sheetEl = document.createElement('div');
        sheetEl.classList.add('xlsx-sheet');
        sheetEl.style.display = 'none';
        
        // generate html table
        const html = XLSX.utils.sheet_to_html(sheet);
        if (html) {
            sheetEl.innerHTML = html;
        } else {
            sheetEl.createEl('div', { text: 'Empty sheet', cls: 'xlsx-empty' });
        }
        
        contentContainer.appendChild(sheetEl);
        
        // Switch logic
        tabBtn.onclick = () => {
            if (activeTab) activeTab.removeClass('active');
            if (activeContent) activeContent.style.display = 'none';
            
            tabBtn.addClass('active');
            sheetEl.style.display = 'block';
            
            activeTab = tabBtn;
            activeContent = sheetEl;
        };
        
        // Activate first tab by default
        if (index === 0) {
            tabBtn.click();
        }
    });
}
