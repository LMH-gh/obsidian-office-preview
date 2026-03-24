import { App, FileSystemAdapter, TFile } from 'obsidian';
import * as child_process from 'child_process';
import * as path from 'path';
import * as os from 'os';
import * as fs from 'fs';
import { promisify } from 'util';

const exec = promisify(child_process.exec);

export async function renderPdfConversion(file: TFile, app: App, container: HTMLElement) {
    if (!(app.vault.adapter instanceof FileSystemAdapter)) {
        throw new Error('Your vault is not stored on the local file system; background conversion is unsupported.');
    }
    
    const vaultBasePath = app.vault.adapter.getBasePath();
    const absoluteFilePath = path.join(vaultBasePath, file.path);
    const tmpDir = os.tmpdir();
    const outPdfPath = path.join(tmpDir, `office-preview-${Date.now()}.pdf`);
    
    let psScript = '';
    
    // 生成基于文件后缀的不同转换 COM 脚本
    const ext = file.extension.toLowerCase();
    
    if (ext === 'doc') {
        psScript = `
            param([string]$in, [string]$out)
            try {
                $word = New-Object -ComObject Word.Application
                $word.Visible = $false
                $doc = $word.Documents.Open($in, $false, $true)
                $doc.SaveAs([ref]$out, [ref]17)
                $doc.Close()
            } finally {
                if ($word) { $word.Quit() }
                [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
            }
        `;
    } else if (ext === 'ppt' || ext === 'pptx') {
        psScript = `
            param([string]$in, [string]$out)
            try {
                $ppt = New-Object -ComObject PowerPoint.Application
                $ppt.DisplayAlerts = "ppAlertsNone"
                # WindowStyle = 2 (msoFolderView) might not be needed or cause issue, relying on withWindow=$false
                $doc = $ppt.Presentations.Open($in, $true, $false, $false)
                $doc.SaveAs($out, 32)
                $doc.Close()
            } finally {
                if ($ppt) { $ppt.Quit() }
                [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
            }
        `;
    } else {
        throw new Error('Unsupported format for PDF conversion.');
    }

    const scriptPath = path.join(tmpDir, `convert-script-${Date.now()}.ps1`);
    
    try {
        await fs.promises.writeFile(scriptPath, psScript, 'utf8');
        
        // Execute powershell script
        const command = `powershell -ExecutionPolicy Bypass -File "${scriptPath}" -in "${absoluteFilePath}" -out "${outPdfPath}"`;
        await exec(command);
        
        // Ensure PDF was created
        if (!fs.existsSync(outPdfPath)) {
            throw new Error('PDF output was not generated. Ensure Microsoft Office is installed completely.');
        }

        // Read the generated PDF
        const pdfBuffer = await fs.promises.readFile(outPdfPath);
        
        // Convert to Blob and create Object URL for iframe
        const blob = new Blob([pdfBuffer], { type: 'application/pdf' });
        const url = URL.createObjectURL(blob);
        
        // Load into iframe
        const iframe = container.createEl('iframe');
        iframe.src = url;
        iframe.style.width = '100%';
        iframe.style.height = '100%';
        iframe.style.border = 'none';
        
    } catch (err) {
        throw new Error(`Background conversion to PDF failed: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
        // Cleanup temp script and pdf
        try {
            if (fs.existsSync(scriptPath)) fs.unlinkSync(scriptPath);
            if (fs.existsSync(outPdfPath)) fs.unlinkSync(outPdfPath);
        } catch (cleanupErr) {
            console.warn('Failed to cleanup temp files', cleanupErr);
        }
    }
}
