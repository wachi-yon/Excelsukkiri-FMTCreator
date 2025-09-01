// メイン制御・統合ファイル（sheet-generator.jsの後継）

/**
 * シート選択専用PowerShell生成関数
 * @param {Array} selectedSheets - 選択されたシート配列
 * @param {Object} analysis - 分析結果オブジェクト
 * @param {string} userRequirements - ユーザー要望
 * @returns {string} PowerShellスクリプト文字列
 */
function generateCustomPowerShellScript(selectedSheets, analysis, userRequirements) {
    const sheetArray = Array.isArray(selectedSheets) ? selectedSheets : [];
    
    const psScript = [
        '# Custom Excel Generation Script - Sheet Selection Version',
        `# Generated: ${new Date().toLocaleDateString('ja-JP')} ${new Date().toLocaleTimeString('ja-JP')}`,
        `# Selected Sheets: ${sheetArray.join(', ')}`,
        '',
        '# Character encoding and error handling',
        '$ErrorActionPreference = "Stop"',
        '$VerbosePreference = "Continue"',
        '',
        '# Load required assemblies',
        'Add-Type -AssemblyName System.Drawing',
        'Add-Type -AssemblyName System.Windows.Forms',
        '',
        '# Console encoding setup for character safety',
        '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8',
        '[Console]::InputEncoding = [System.Text.Encoding]::UTF8',
        '',
        'Write-Host "Custom Excel Generation Starting..." -ForegroundColor Cyan',
        `Write-Host "Selected Sheets: ${sheetArray.join(', ')}" -ForegroundColor Yellow`,
        '',
        'try {',
        '    # Excel COM object creation',
        '    Write-Host "Creating Excel COM object..." -ForegroundColor Yellow',
        '    $excel = New-Object -ComObject Excel.Application',
        '    if (-not $excel) {',
        '        throw "Excel application could not be created"',
        '    }',
        '    ',
        '    $excel.Visible = $false',
        '    $excel.DisplayAlerts = $false',
        '    ',
        '    Write-Host "Creating new workbook..." -ForegroundColor Yellow',
        '    $workbook = $excel.Workbooks.Add()',
        '    ',
        ...generateSheetCreation(sheetArray),
        '',
        '    # Load CSV data first',
        '    $csvData = $null',
        '    $csvPath = Join-Path $PSScriptRoot "..\\\\data\\\\data.csv"',
        '    if (Test-Path $csvPath) {',
        '        Write-Host "Loading CSV data..." -ForegroundColor Yellow',
        '        try {',
        '            # Read CSV with UTF-8 BOM handling',
        '            $csvBytes = [System.IO.File]::ReadAllBytes($csvPath)',
        '            $encoding = [System.Text.Encoding]::UTF8',
        '            ',
        '            # BOM detection and removal',
        '            if ($csvBytes.Length -ge 3 -and $csvBytes[0] -eq 0xEF -and $csvBytes[1] -eq 0xBB -and $csvBytes[2] -eq 0xBF) {',
        '                Write-Host "UTF-8 BOM detected - removing for proper processing" -ForegroundColor Green',
        '                $csvContent = $encoding.GetString($csvBytes, 3, $csvBytes.Length - 3)',
        '            } else {',
        '                $csvContent = $encoding.GetString($csvBytes)',
        '            }',
        '            ',
        '            # Parse CSV data',
        '            $csvData = $csvContent | ConvertFrom-Csv',
        '            Write-Host "Successfully loaded $($csvData.Count) rows of data" -ForegroundColor Green',
        '            ',
        '        } catch {',
        '            Write-Host "CSV loading failed: $($_.Exception.Message)" -ForegroundColor Yellow',
        '            $csvData = $null',
        '        }',
        '    } else {',
        '        Write-Host "No CSV data file found at: $csvPath" -ForegroundColor Yellow',
        '    }',
        '    ',
        '    # Generate content for each selected sheet',
        ...generateSheetContent(sheetArray),
        '',
        '    # 必ず「説明書」シートを作成',
        ...generateManualSheet(),
        '',
        '    # 必ず「マクロ」シートを作成',
        ...generateMacroSheet(),
        '',
        '    ',
        '    # Save file with error handling',
        '    $outputPath = Join-Path $PSScriptRoot "..\\fmt\\Excel_SukkiriFMT.xlsm"',
        '    $outputDir = Split-Path $outputPath -Parent',
        '    if (!(Test-Path $outputDir)) {',
        '        New-Item -ItemType Directory -Path $outputDir -Force | Out-Null',
        '    }',
        '    ',
        '    Write-Host "Adding VBA modules..." -ForegroundColor Yellow',
        '    # Add all .bas files as VBA modules with error handling',
        '    try {',
        '        $scriptsPath = Join-Path $PSScriptRoot "."',
        '        $basFiles = Get-ChildItem -Path $scriptsPath -Filter "*.bas"',
        '        ',
        '        foreach ($basFile in $basFiles) {',
        '            $moduleName = [System.IO.Path]::GetFileNameWithoutExtension($basFile.Name)',
        '            Write-Host "Adding module: $moduleName from $($basFile.Name)" -ForegroundColor Cyan',
        '            ',
        '            $vbModule = $workbook.VBProject.VBComponents.Add(1)',
        '            $vbModule.Name = $moduleName',
        '            ',
        '            # UTF-8 BOM handling for each .bas file',
        '            $basBytes = [System.IO.File]::ReadAllBytes($basFile.FullName)',
        '            if ($basBytes.Length -ge 3 -and $basBytes[0] -eq 0xEF -and $basBytes[1] -eq 0xBB -and $basBytes[2] -eq 0xBF) {',
        '                $basCode = [System.Text.Encoding]::UTF8.GetString($basBytes, 3, $basBytes.Length - 3)',
        '            } else {',
        '                $basCode = [System.Text.Encoding]::UTF8.GetString($basBytes)',
        '            }',
        '            $vbModule.CodeModule.AddFromString($basCode)',
        '        }',
        '        ',
        '        if ($basFiles.Count -eq 0) {',
        '            Write-Host "No .bas files found in scripts directory" -ForegroundColor Yellow',
        '        } else {',
        '            Write-Host "Successfully added $($basFiles.Count) VBA modules" -ForegroundColor Green',
        '        }',
        '    } catch {',
        '        Write-Host "VBA module addition failed (this is usually OK): $($_.Exception.Message)" -ForegroundColor Yellow',
        '    }',
        '    ',
        '    Write-Host "Saving Excel file..." -ForegroundColor Yellow',
        '    $workbook.SaveAs($outputPath, 52)',
        '    Write-Host "SUCCESS: Custom Excel file created: $outputPath" -ForegroundColor Green',
        '    ',
        '} catch {',
        '    Write-Host "ERROR occurred: $($_.Exception.Message)" -ForegroundColor Red',
        '    Write-Host "Stack trace: $($_.Exception.StackTrace)" -ForegroundColor Red',
        '    exit 1',
        '} finally {',
        '    # Comprehensive cleanup',
        '    if ($workbook) {',
        '        try { $workbook.Close($false) } catch { }',
        '    }',
        '    if ($excel) {',
        '        try { $excel.Quit() } catch { }',
        '        try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null } catch { }',
        '    }',
        '    [System.GC]::Collect()',
        '    [System.GC]::WaitForPendingFinalizers()',
        '}',
        '',
        'Write-Host "Custom Excel file generation completed!" -ForegroundColor Cyan'
    ];
    
    return psScript.join('\r\n');
}

/**
 * シート作成部分を生成
 * @param {Array} selectedSheets - 選択されたシート配列
 * @returns {Array} PowerShellスクリプト配列
 */
function generateSheetCreation(selectedSheets) {
    if (selectedSheets.length === 0) {
        return ['    $workbook.Sheets.Item(1).Name = "デフォルト"'];
    }

    let creation = [];
    
    // 最初のシートを直接リネーム
    creation.push(`    $sheet${selectedSheets[0]} = $workbook.Sheets.Item(1)`);
    creation.push(`    $sheet${selectedSheets[0]}.Name = "${getSheetName(selectedSheets[0])}"`);
    
    // 追加シートを作成
    for (let i = 1; i < selectedSheets.length; i++) {
        const sheetType = selectedSheets[i];
        const previousSheet = `$sheet${selectedSheets[i-1]}`;
        creation.push(`    $sheet${sheetType} = $workbook.Sheets.Add([System.Reflection.Missing]::Value, ${previousSheet})`);
        creation.push(`    $sheet${sheetType}.Name = "${getSheetName(sheetType)}"`);
    }
    
    // データシートは選択されているので強制作成は不要
    const dataSheetVar = selectedSheets.includes('data') ? `$sheetdata` : '$workbook.Sheets.Item(1)';
    
    // 必ず「説明書」シートを作成（データシートの後に追加）
    creation.push(`    $sheetManual = $workbook.Sheets.Add([System.Reflection.Missing]::Value, ${dataSheetVar})`);
    creation.push(`    $sheetManual.Name = "説明書"`);
    
    // 必ず「マクロ」シートを作成（説明書シートの後に追加）
    creation.push(`    $sheetMacro = $workbook.Sheets.Add([System.Reflection.Missing]::Value, $sheetManual)`);
    creation.push(`    $sheetMacro.Name = "マクロ"`);
    
    return creation;
}

/**
 * シートコンテンツ生成部分
 * @param {Array} selectedSheets - 選択されたシート配列
 * @returns {Array} PowerShellスクリプト配列
 */
function generateSheetContent(selectedSheets) {
    let allContent = [];
    const validSheetTypes = ['table', 'summary', 'calc', 'invoice', 'data'];
    
    selectedSheets.forEach(sheetType => {
        if (validSheetTypes.includes(sheetType)) {
            const sheetContent = generateSheetTypeContent(sheetType);
            allContent.push(...sheetContent);
        } else {
            console.warn(`Skipping unknown sheet type: "${sheetType}"`);
        }
    });
    return allContent;
}

/**
 * シート名取得関数
 * @param {string} sheetType - シートタイプ
 * @returns {string} シート名
 */
function getSheetName(sheetType) {
    const sheetNames = {
        table: '表',
        summary: 'サマリ',
        calc: '計算',
        invoice: '請求書',
        data: 'データ'
    };
    
    if (!sheetNames[sheetType]) {
        console.error(`Unknown sheet type: "${sheetType}"`);
        throw new Error(`Unknown sheet type: "${sheetType}"`);
    }
    
    return sheetNames[sheetType];
}

/**
 * シートタイプ別コンテンツ生成
 * @param {string} sheetType - シートタイプ
 * @returns {Array} PowerShellスクリプト配列
 */
function generateSheetTypeContent(sheetType) {
    switch(sheetType) {
        case 'table': return generateTableSheet();
        case 'summary': return generateSummarySheet();
        case 'calc': return generateCalcSheet();
        case 'invoice': return generateInvoiceSheet();
        case 'data': return generateDataSheet();
        default: return generateDefaultSheet(sheetType);
    }
}

/**
 * デフォルトシート生成（未対応シート用）
 * @param {string} sheetType - シートタイプ
 * @returns {Array} PowerShellスクリプト配列
 */
function generateDefaultSheet(sheetType) {
    return [
        `    # ${sheetType}シート設定`,
        `    Write-Host "Setting up ${sheetType} sheet..." -ForegroundColor Yellow`,
        `    $sheet = $workbook.Sheets("${getSheetName(sheetType)}")`,
        '    ',
        `    $sheet.Cells.Item(1, 1).Value2 = "${getSheetName(sheetType)}シート"`,
        '    $sheet.Cells.Item(1, 1).Font.Bold = $true',
        '    $sheet.Cells.Item(1, 1).Font.Size = 16',
        '    ',
        '    $sheet.Cells.Item(3, 1).Value2 = "このシートに内容を追加してください"'
    ];
}