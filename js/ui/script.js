// 新しいシート選択対応JavaScript
let selectedSheets = [];
let selectedMacros = []; // マクロ選択状態管理
let userRequirements = '';
let aiAnalysisResult = null;
let useAI = false;

// マクロレジストリシステム - 新しいマクロを簡単に追加できる
const macroRegistry = {
    'backup': {
        name: 'バックアップ',
        description: '日時付きで自動バックアップを作成',
        icon: '💾',
        generateVBA: () => generateBackupMacroVBA()
    },
    'data_update': {
        name: 'データ更新',
        description: 'CSVからデータを再読み込み',
        icon: '🔄',
        generateVBA: () => generateDataUpdateMacroVBA()
    },
    'export': {
        name: 'エクスポート',
        description: 'PDF/CSV/値のみで出力',
        icon: '📤',
        generateVBA: () => generateExportMacroVBA()
    },
    'format': {
        name: '書式設定',
        description: 'テーブル/数値/日付の書式',
        icon: '🎨',
        generateVBA: () => generateFormatMacroVBA()
    },
    'toc': {
        name: '目次作成',
        description: '全シートの目次を自動作成',
        icon: '📋',
        generateVBA: () => generateTocMacroVBA()
    },
    'pdf_selected': {
        name: '選択シートPDF化',
        description: '選択したシートのみPDF出力',
        icon: '📄',
        generateVBA: () => generatePdfSelectedMacroVBA()
    },
    'columns_sum': {
        name: '各列合計',
        description: '指定した範囲の各列でデータを集計し、項目別の合計を作成します',
        icon: '🔢',
        generateVBA: () => generateColumnsSumMacroVBA()
    },
    'columns_average': {
        name: '各列平均',
        description: '指定した範囲の各列でデータを集計し、項目別の平均を作成します',
        icon: '📊',
        generateVBA: () => generateColumnsAverageMacroVBA()
    },
    'columns_proportion': {
        name: '各列構成比',
        description: '指定した範囲の各列でデータを集計し、項目別の構成比（割合）を作成します',
        icon: '📈',
        generateVBA: () => generateColumnsProportionMacroVBA()
    },
    'columns_master': {
        name: '各列マスタ',
        description: '指定した範囲の各列でデータを集計し、マスタデータを作成します',
        icon: '🎯',
        generateVBA: () => generateColumnsMasterMacroVBA()
    },
    'pivot_slicer': {
        name: 'ピボット+スライサー',
        description: 'ピボットテーブル作成とスライサー設定を行います',
        icon: '📊',
        generateVBA: () => generatePivotSlicerMacroVBA()
    }
};

// 🚀 新しいマクロを簡単に追加するためのヘルパー関数
function registerMacro(id, config) {
    if (!config.name || !config.description || !config.icon || !config.generateVBA) {
        console.error('Macro registration failed: missing required fields', id, config);
        return false;
    }
    
    macroRegistry[id] = config;
    console.log(`✅ Macro registered: ${id} - ${config.name}`);
    
    // 既存のHTMLに新しいチェックボックスを自動追加（将来の拡張用）
    // addMacroCheckboxToHTML(id, config);
    
    return true;
}

// HTML側のチェックボックスを動的に追加する関数（将来の拡張用）
function addMacroCheckboxToHTML(id, config) {
    const macroGrid = document.querySelector('.macro-checkbox-grid');
    if (!macroGrid) return;
    
    const macroItem = document.createElement('label');
    macroItem.className = 'macro-checkbox-item';
    macroItem.innerHTML = `
        <input type="checkbox" id="macro-${id}" value="${id}">
        <span class="checkmark">${config.icon}</span>
        <div class="macro-info">
            <h4>${config.name}</h4>
            <p>${config.description}</p>
        </div>
    `;
    
    macroGrid.appendChild(macroItem);
    
    // 新しいチェックボックスにイベントリスナーを追加
    const checkbox = macroItem.querySelector('input[type="checkbox"]');
    checkbox.addEventListener('change', (e) => {
        const macroId = e.target.value;
        
        if (e.target.checked) {
            if (!selectedMacros.includes(macroId)) {
                selectedMacros.push(macroId);
            }
        } else {
            selectedMacros = selectedMacros.filter(macro => macro !== macroId);
        }
        
        updateGenerateButton();
        
        const selectedMacroNames = selectedMacros.map(id => 
            macroRegistry[id] ? macroRegistry[id].name : id
        );
        showStatus(`選択されたマクロ: ${selectedMacroNames.join(', ') || 'なし'}`, 'info');
    });
}

// DOM要素
const generateBtn = document.getElementById('generateBtn'); // 削除済み - nullになる
const compactGenerateBtn = document.getElementById('compactGenerateBtn');
const statusMessage = document.getElementById('statusMessage'); // 削除済み - nullになる
const aiResponse = document.getElementById('aiResponse');
const aiResponseContent = document.getElementById('aiResponseContent');
const aiPrompt = document.getElementById('aiPrompt');
const apiKeyInput = document.getElementById('apiKeyInput');
const saveApiKey = document.getElementById('saveApiKey');
const removeApiKey = document.getElementById('removeApiKey');
const apiStatus = document.getElementById('apiStatus');
const analyzeDataBtn = document.getElementById('analyzeDataBtn');
const aiSuggestions = document.getElementById('aiSuggestions');
const aiSuggestionsContent = document.getElementById('aiSuggestionsContent');
const useAICheckbox = document.getElementById('useAICheckbox');
const apiKeySection = document.getElementById('apiKeySection');

// 初期化時にAPI設定を確認
window.addEventListener('DOMContentLoaded', () => {
    updateApiStatus();
    updateAIMode();
    setupSheetSelection();
    setupMacroSelection(); // マクロ選択機能を初期化

    // APIキー入力欄のクリック時に確実にフォーカスする
    apiKeyInput.addEventListener('click', () => {
        apiKeyInput.focus();
    });
});

// シート選択機能のセットアップ
function setupSheetSelection() {
    const sheetCheckboxes = document.querySelectorAll('input[type="checkbox"][id^="sheet-"]');
    
    // 初期化時に既存のチェック状態を読み込み
    sheetCheckboxes.forEach(checkbox => {
        if (checkbox.checked) {
            if (!selectedSheets.includes(checkbox.value)) {
                selectedSheets.push(checkbox.value);
            }
        }
    });
    
    sheetCheckboxes.forEach(checkbox => {
        checkbox.addEventListener('change', (e) => {
            if (e.target.checked) {
                if (!selectedSheets.includes(e.target.value)) {
                    selectedSheets.push(e.target.value);
                }
            } else {
                selectedSheets = selectedSheets.filter(sheet => sheet !== e.target.value);
            }
            updateGenerateButton();
            showStatus(`選択されたシート: ${selectedSheets.join(', ') || 'なし'}`, 'info');
        });
    });
    
    // 初期状態でもボタン状態を更新
    updateGenerateButton();
}

// マクロ選択機能のセットアップ - 拡張しやすい設計
function setupMacroSelection() {
    const macroCheckboxes = document.querySelectorAll('input[type="checkbox"][id^="macro-"]');
    
    // 初期化時に既存のチェック状態を読み込み
    macroCheckboxes.forEach(checkbox => {
        if (checkbox.checked) {
            if (!selectedMacros.includes(checkbox.value)) {
                selectedMacros.push(checkbox.value);
            }
        }
    });
    
    macroCheckboxes.forEach(checkbox => {
        checkbox.addEventListener('change', (e) => {
            const macroId = e.target.value;
            
            if (e.target.checked) {
                if (!selectedMacros.includes(macroId)) {
                    selectedMacros.push(macroId);
                }
            } else {
                selectedMacros = selectedMacros.filter(macro => macro !== macroId);
            }
            
            updateGenerateButton();
            
            // 選択されたマクロ名を表示
            const selectedMacroNames = selectedMacros.map(id => 
                macroRegistry[id] ? macroRegistry[id].name : id
            );
            showStatus(`選択されたマクロ: ${selectedMacroNames.join(', ') || 'なし'}`, 'info');
        });
    });
}

// AI使用チェックボックスの処理
useAICheckbox.addEventListener('change', () => {
    useAI = useAICheckbox.checked;
    updateAIMode();
    updateAnalyzeButton();
    updateGenerateButton();
});

function updateAIMode() {
    const step2 = document.getElementById('step2'); // 削除済み - nullになる
    const step3 = document.getElementById('step3'); // 削除済み - nullになる
    const step4 = document.getElementById('step4'); // 削除済み - nullになる
    const step5 = document.querySelector('.workflow-step:last-child'); // 削除済み - nullになる
    
    if (useAI) {
        apiKeySection.style.display = 'block';
        analyzeDataBtn.style.display = 'block';
        aiPrompt.placeholder = '例：「サマリ」シートのみ別ブックに値で保存するようなマクロを追加して。';
        if (generateBtn) generateBtn.textContent = '🚀フォルダ生成！';
        compactGenerateBtn.textContent = '🚀フォルダ生成！';
        
        // ワークフロー表示を更新（AI使用時：1-5ステップ） - 削除済みなのでnullチェック
        if (step2) step2.style.display = 'block';
        if (step3) step3.style.display = 'block';
        if (step4) step4.style.display = 'block';
        if (step2) step2.textContent = '2. APIキーを設定';
        if (step3) step3.textContent = '3. 追加マクロを指示（AI使用時）';
        if (step4) step4.textContent = '4. AIマクロ追加ボタン';
        if (step5) step5.textContent = '5. プロジェクトフォルダをダウンロード';
        if (step2) step2.className = 'workflow-step';
        if (step3) step3.className = 'workflow-step';
        if (step4) step4.className = 'workflow-step';
    } else {
        apiKeySection.style.display = 'none';
        analyzeDataBtn.style.display = 'none';
        aiSuggestions.style.display = 'none';
        aiPrompt.placeholder = 'AIでマクロを追加したい場合は「AI機能を使用する」にチェックを入れてね！';
        if (generateBtn) generateBtn.textContent = '🚀フォルダ生成！';
        compactGenerateBtn.textContent = '🚀フォルダ生成！';
        
        // ワークフロー表示を更新（AI無効時：1,2ステップのみ） - 削除済みなのでnullチェック
        if (step2) step2.style.display = 'none';
        if (step3) step3.style.display = 'none';
        if (step4) step4.style.display = 'none';
        if (step5) step5.textContent = '2. プロジェクトフォルダをダウンロード';
    }
}

// API設定管理
saveApiKey.addEventListener('click', () => {
    const apiKey = apiKeyInput.value.trim();
    if (apiKey) {
        localStorage.setItem('openai_api_key', apiKey);
        apiKeyInput.value = '';
        updateApiStatus();
        showStatus('✅ APIキーを保存しました', 'success');
    } else {
        showStatus('⚠️ APIキーを入力してください', 'error');
    }
});

removeApiKey.addEventListener('click', () => {
    localStorage.removeItem('openai_api_key');
    updateApiStatus();
    showStatus('🗑️ APIキーを削除しました', 'info');
});

function updateApiStatus() {
    const hasApiKey = localStorage.getItem('openai_api_key');
    if (hasApiKey) {
        apiStatus.textContent = '✅ 設定済み';
        apiStatus.style.color = '#10b981';
    } else {
        apiStatus.textContent = '❌ 未設定';
        apiStatus.style.color = '#ef4444';
    }
    updateAnalyzeButton();
    updateGenerateButton();
}

// AIマクロ追加ボタンクリック処理
analyzeDataBtn.addEventListener('click', async () => {
    if (selectedSheets.length === 0) {
        showStatus('⚠️ 最低1つのシートを選択してください', 'error');
        return;
    }

    if (!localStorage.getItem('openai_api_key')) {
        showStatus('⚠️ OpenAI APIキーを設定してください', 'error');
        return;
    }

    analyzeDataBtn.disabled = true;
    analyzeDataBtn.innerHTML = '<span class="loading"></span> AIマクロ追加中...';
    showStatus('🤖 AIマクロを追加しています...', 'info');

    try {
        // AIマクロ追加を実行
        aiAnalysisResult = await addAIMacro(selectedSheets, userRequirements);
        showAISuggestions(aiAnalysisResult);
        
        showStatus('✅ AIマクロ提案完了！', 'success');
        analyzeDataBtn.innerHTML = '✅ 提案完了';
        updateGenerateButton();
        
    } catch (error) {
        console.error('Analysis error:', error);
        showStatus('❌ AIマクロ追加エラー: ' + error.message, 'error');
        analyzeDataBtn.innerHTML = '🤖 AIマクロ追加実行';
        analyzeDataBtn.disabled = false;
    }
});

// 要望入力時の処理
aiPrompt.addEventListener('input', () => {
    userRequirements = aiPrompt.value.trim();
    updateAnalyzeButton();
    updateGenerateButton();
});

function updateAnalyzeButton() {
    const hasSheets = selectedSheets.length > 0;
    const hasApiKey = localStorage.getItem('openai_api_key') !== null;
    const hasRequirements = userRequirements !== '';
    analyzeDataBtn.disabled = !useAI || !hasSheets || !hasApiKey || !hasRequirements;
}

function updateGenerateButton() {
    // 基本条件：シートが選択されていること
    const basicEnabled = selectedSheets.length > 0;
    
    if (generateBtn) generateBtn.disabled = !basicEnabled;
    compactGenerateBtn.disabled = !basicEnabled;
}

// AIマクロ追加API関数
async function addAIMacro(selectedSheets, userRequirements) {
    const API_KEY = localStorage.getItem('openai_api_key');
    if (!API_KEY) {
        throw new Error('APIキーが設定されていません');
    }

    if (!userRequirements || userRequirements.trim() === '') {
        throw new Error('マクロの要望を入力してください');
    }

    try {
        const sheetsInfo = selectedSheets.map(sheet => getSheetDescription(sheet)).join('、');
        
        const systemMessage = `ユーザーの要望に基づいてVBAマクロコードのみを生成してください。

選択されたシート: ${sheetsInfo}
ユーザー要望: ${userRequirements}

重要な条件:
- もしユーザーから「ブックを開いた時に実行」や「ファイルを開いた時に実行」といった指示がある場合は、Sub Auto_Open()を使用してください
- その他の場合は通常のSubプロシージャを作成してください
- 選択されたシートに関連した処理を含めてください

VBAコードのみを出力してください。説明やコメントは不要です。Subプロシージャのコードブロックのみを生成してください。
マークダウンのコードブロック記法は使用せず、プレーンなVBAコードのみを出力してください。`;

        const response = await fetch('https://api.openai.com/v1/chat/completions', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'Authorization': `Bearer ${API_KEY}`
            },
            body: JSON.stringify({
                model: 'gpt-4o-mini',
                messages: [
                    { role: 'system', content: systemMessage },
                    { role: 'user', content: userRequirements }
                ],
                temperature: 1,
                max_completion_tokens: 8000
            })
        });

        if (!response.ok) {
            const errorData = await response.json();
            if (response.status === 401) {
                localStorage.removeItem('openai_api_key');
                updateApiStatus();
                throw new Error('APIキーが無効です。再度設定してください。');
            }
            throw new Error(`API Error: ${errorData.error?.message || 'Unknown error'}`);
        }

        const data = await response.json();
        console.log('Full API Response:', JSON.stringify(data, null, 2));
        
        const content = data.choices[0]?.message?.content;
        console.log('Extracted content:', content);
        
        if (!content) {
            console.error('Empty response details:', {
                hasChoices: !!data.choices,
                choicesLength: data.choices?.length,
                firstChoice: data.choices?.[0],
                messageExists: !!data.choices?.[0]?.message,
                contentValue: data.choices?.[0]?.message?.content
            });
            throw new Error('AI応答が空です');
        }

        // マークダウン記法を削除してVBAコードのみを返す
        let cleanedCode = content.trim();
        // ```vba や ``` を削除
        cleanedCode = cleanedCode.replace(/^```vba\s*/i, '');
        cleanedCode = cleanedCode.replace(/```\s*$/, '');
        cleanedCode = cleanedCode.trim();
        
        return {
            vba_code: cleanedCode
        };

    } catch (error) {
        console.error('AI Analysis Error:', error);
        throw error;
    }
}

// シート説明を取得
function getSheetDescription(sheetType) {
    const descriptions = {
        table: '表（データ入力・管理用）',
        chart: 'グラフ（データ可視化用）',
        summary: 'サマリ（集計結果表示用）',
        pivot: 'ピボット（ピボットテーブル用）',
        calc: '計算（複雑な計算処理用）',
        master: 'マスタ（マスタデータ管理用）'
    };
    return descriptions[sheetType] || sheetType;
}

// AI提案表示（簡素化）
function showAISuggestions(analysis) {
    aiSuggestions.style.display = 'block';
    aiResponse.style.display = 'block';
    
    let suggestionsHTML = `
        <div style="margin-bottom: 20px;">
            <h5 style="color: #e2e8f0; margin-bottom: 12px;">🤖 AIマクロ追加完了</h5>
            <div style="background: rgba(255,255,255,0.08); border: 1px solid rgba(255, 255, 255, 0.1); padding: 15px; border-radius: 8px;">
                <div><strong>ユーザー要望:</strong> ${userRequirements}</div>
                <div><strong>対象シート:</strong> ${selectedSheets.join(', ')}</div>
                <div style="margin-top: 10px; color: #10b981;"><strong>✅ AIモジュールに追加されました</strong></div>
            </div>
        </div>
    `;
    
    aiSuggestionsContent.innerHTML = suggestionsHTML;
    
    // VBAコードを表示
    if (analysis && analysis.vba_code) {
        aiResponseContent.innerHTML = `<pre style="white-space: pre-wrap; font-family: 'Monaco', 'Menlo', 'Ubuntu Mono', monospace;">${analysis.vba_code}</pre>`;
    } else {
        aiResponseContent.innerHTML = 'VBAコードの生成に失敗しました。';
    }
}

// ステータスメッセージ表示 - statusMessage削除済みなのでconsoleログのみ
function showStatus(message, type = 'info') {
    if (statusMessage) {
        statusMessage.style.display = 'block';
        statusMessage.innerHTML = message;
        statusMessage.style.background = type === 'success' ? 'rgba(16, 185, 129, 0.2)' : 
                                       type === 'error' ? 'rgba(239, 68, 68, 0.2)' : 
                                       'rgba(255,255,255,0.08)';
    } else {
        // statusMessageが存在しない場合はconsoleに出力
        console.log(`[${type.toUpperCase()}] ${message}`);
    }
}

// 生成処理（共通関数）
async function performGeneration(buttonElement) {
    if (selectedSheets.length === 0) {
        showStatus('⚠️ 最低1つのシートを選択してください', 'error');
        return;
    }

    buttonElement.disabled = true;
    if (generateBtn) generateBtn.disabled = true;
    compactGenerateBtn.disabled = true;
    
    try {
        let analysis;
        
        if (useAI) {
            // AI機能を使用する場合
            if (!localStorage.getItem('openai_api_key')) {
                showStatus('⚠️ OpenAI APIキーを設定してください', 'error');
                buttonElement.disabled = false;
                if (generateBtn) generateBtn.disabled = false;
                compactGenerateBtn.disabled = false;
                return;
            }

            buttonElement.innerHTML = '<span class="loading"></span> AIマクロ付きプロジェクト生成中...';
            if (generateBtn && buttonElement !== compactGenerateBtn) {
                generateBtn.innerHTML = '<span class="loading"></span> AIマクロ付きプロジェクト生成中...';
            }
            if (buttonElement !== generateBtn) {
                compactGenerateBtn.innerHTML = '<span class="loading"></span> AIマクロ付きプロジェクト生成中...';
            }
            showStatus('🤖 AIマクロ付きプロジェクトを生成しています...', 'info');

            // 基本的なanalysisオブジェクトを生成（シート選択対応）
            analysis = generateSheetBasedAnalysis();
            
        } else {
            // AI機能を使用しない場合
            buttonElement.innerHTML = '<span class="loading"></span> 生成中...';
            if (generateBtn && buttonElement !== compactGenerateBtn) {
                generateBtn.innerHTML = '<span class="loading"></span> 生成中...';
            }
            if (buttonElement !== generateBtn) {
                compactGenerateBtn.innerHTML = '<span class="loading"></span> 生成中...';
            }
            showStatus('📊 生成しています...', 'info');
            
            analysis = generateSheetBasedAnalysis();
        }

        showStatus('📦 ファイルを作成しています...', 'info');

        const zip = new JSZip();
        const scriptsFolder = zip.folder("scripts");
        const dataFolder = zip.folder("data");
        
        // 安全なconfig.json生成（シート選択対応）
        const configData = {
            generated_at: new Date().toISOString(),
            mode: useAI ? 'AI_CustomMacro' : 'SheetSelection',
            template_type: 'CustomSheets',
            selected_sheets: selectedSheets,
            user_requirements: userRequirements || '',
            macro_type: useAI ? 'AI_Generated' : 'Standard'
        };
        
        const configContent = JSON.stringify(configData, null, 2);
        scriptsFolder.file("config.json", configContent);
        
        // シート選択対応PowerShellスクリプトを使用
        const ps1Content = generateCustomPowerShellScript(selectedSheets, analysis, userRequirements);
        
        // PowerShellスクリプトをUTF-8 BOM付きで確実に保存（文字化け完全防止）
        const ps1WithBOM = '\ufeff' + ps1Content;
        scriptsFolder.file("create_excel.ps1", ps1WithBOM);
        
        const cmdContent = generateBatchFile(analysis);
        // バッチファイルはUTF-8 BOMなしで保存（文字化け防止）
        zip.file("setup.cmd", cmdContent);
        
        // Basic Module削除 - 選択されたマクロのみ生成する方針に変更
        
        // 選択されたマクロごとに個別ファイルを生成
        console.log('Selected macros:', selectedMacros);
        
        selectedMacros.forEach(macroId => {
            const macroConfig = macroRegistry[macroId];
            if (macroConfig && typeof macroConfig.generateVBA === 'function') {
                const macroVBAContent = macroConfig.generateVBA();
                const macroWithBOM = '\ufeff' + macroVBAContent;
                scriptsFolder.file(`${macroId}_macro.bas`, macroWithBOM);
                console.log(`Generated file: ${macroId}_macro.bas`);
            }
        });
        
        // AI生成マクロ（別途）
        let aiMacroContent = '';
        if (useAI && userRequirements) {
            const additionalMacro = generateAdditionalMacro(userRequirements, selectedSheets, analysis, aiAnalysisResult);
            if (additionalMacro) {
                aiMacroContent = additionalMacro;
                const aiMacroWithBOM = '\ufeff' + aiMacroContent;
                scriptsFolder.file("ai_macro.bas", aiMacroWithBOM);
            }
        }
        
        const readmeContent = generateSheetBasedReadme(selectedSheets, analysis);
        zip.file("使い方マニュアル.txt", readmeContent);
        
        // 動的にCSVデータを生成してZIPのdataフォルダに追加
        try {
            showStatus('📊 サンプルCSVデータを生成しています...', 'info');
            
            // CSV生成関数を呼び出して動的にデータを作成
            const generatedCSVContent = generateCustomCSVData(selectedSheets);
            
            // 生成されたCSVデータをZIPのdataフォルダに追加
            dataFolder.file("data.csv", generatedCSVContent);
            
            showStatus('📊 CSVデータをdataフォルダに追加完了', 'info');
            
        } catch (error) {
            console.warn('CSV generation failed, skipping:', error);
            showStatus('⚠️ CSV生成でエラーが発生しましたが、処理を継続します', 'info');
            // CSVが生成できない場合も処理を継続
        }
        
        const blob = await zip.generateAsync({
            type: "blob",
            compression: "DEFLATE",
            compressionOptions: {
                level: 6
            },
            streamFiles: true
        });
        
        const fileName = `Excel_SukkiriFolder.zip`;
        saveAs(blob, fileName);
        
        showStatus('✅ 生成完了！ダウンロードが開始されます', 'success');
        const buttonText = useAI ? '🚀フォルダ生成！' : '🚀フォルダ生成！';
        if (generateBtn) generateBtn.innerHTML = buttonText;
        compactGenerateBtn.innerHTML = buttonText;
        if (generateBtn) generateBtn.disabled = false;
        compactGenerateBtn.disabled = false;
        
    } catch (error) {
        console.error('Generation error:', error);
        showStatus('❌ エラーが発生しました: ' + error.message, 'error');
        const buttonText = useAI ? '🚀フォルダ生成！' : '🚀フォルダ生成！';
        if (generateBtn) generateBtn.innerHTML = buttonText;
        compactGenerateBtn.innerHTML = buttonText;
        if (generateBtn) generateBtn.disabled = false;
        compactGenerateBtn.disabled = false;
    }
}

// 生成ボタンクリック処理 - 削除済みボタンなのでnullチェック
if (generateBtn) {
    generateBtn.addEventListener('click', async () => {
        await performGeneration(generateBtn);
    });
}

// コンパクト生成ボタンクリック処理
compactGenerateBtn.addEventListener('click', async () => {
    await performGeneration(compactGenerateBtn);
});

// シート選択に基づく分析生成
function generateSheetBasedAnalysis() {
    return {
        template: 'CustomSheets',
        selected_sheets: selectedSheets,
        excel_structure: {
            sheets: selectedSheets.map(sheet => getSheetName(sheet))
        }
    };
}

// シート名取得
function getSheetName(sheetType) {
    const sheetNames = {
        table: '表',
        chart: 'グラフ',
        summary: 'サマリ',
        pivot: 'ピボット',
        calc: '計算',
        master: 'マスタ',
        invoice: '請求書',
        data: 'データ'
    };
    
    if (!sheetNames[sheetType]) {
        console.error(`Unknown sheet type: "${sheetType}"`);
        throw new Error(`Unknown sheet type: "${sheetType}"`);
    }
    
    return sheetNames[sheetType];
}

// BasicModule関数は js/macros/macro-basic.js に分離されました
// generateBasicModuleVBA() 関数として利用可能です

// ==========================================
// 個別ファイル生成に変更（この関数は廃止）
// チェックされた各マクロは個別.basファイルとして生成される
// ==========================================

// シート選択対応README生成
function generateSheetBasedReadme(selectedSheets, analysis) {
    return `=====================================
👨‍💼 わちょんのExcelプロジェクトフォルダ作成ツール - 使い方ガイド
=====================================

作成日: ${new Date().toLocaleString('ja-JP')}
選択されたシート: ${selectedSheets.map(sheet => getSheetName(sheet)).join('、')}
あなたの要望: ${userRequirements}

【💡 このツールについて】
あなたが選択したシートとマクロで構成されるカスタムExcelファイルとプロジェクトフォルダを作成しました！

【📁 ダウンロードしたファイルの中身】
CustomExcelProject/
├── setup.cmd          ← まずはこれをダブルクリック！
├── scripts/           ← 自動実行用ファイル（触らなくてOK）
└── fmt/               ← 実行後にExcelファイルができるフォルダ（自動作成）
    └── backup/        ← バックアップ保存先（自動作成）

【🚀 使い方（超簡単3ステップ）】
1. ダウンロードしたZIPファイルを解凍
2. setup.cmd をダブルクリック
3. 完成！fmtフォルダにExcelファイルができます


【🔄 今後の活用方法】
- 各シートに必要なデータを入力
- 計算式や関数を追加してカスタマイズ
- 「💾 バックアップ」ボタンで定期的にファイルを保存
- プロジェクトフォルダごと共有して引き継ぎ

【❓ うまくいかない時は】
Q: setup.cmdを実行してもエラーが出る
A: 右クリック→「管理者として実行」を試してください

Q: Excelファイルが文字化けしている  
A: 日本語対応済みです。Excelのバージョンが古い可能性があります

Q: AIマクロが動かない
A: Excelでマクロを有効化してください（警告が出たら「有効にする」をクリック）

【💻 必要な環境】
- Windows 10または11
- Microsoft Excel 2016以降
- インターネット接続（AI機能使用時のみ）

【✨ このツールの特徴】
✅ 欲しいシートを自由に選択
✅ AI機能で高度なマクロを自動生成
✅ 日本語完全対応（文字化けしません）
✅ プロジェクト管理しやすいフォルダ構造

【✨ 最後に】
もしこのツールがいいなと思ったら、わちょんのゆっくりITのチャンネル登録、動画視聴、メンバーシップ等で応援いただけると嬉しいです！
https://www.youtube.com/channel/UCc1sntWEyGXMhH0fXI5mMiQ/

=====================================
© 2025 わちょんのゆっくりIT
=====================================`;
}

// AI使用時の追加マクロ生成（AIModule専用）
function generateAdditionalMacro(userRequirements, selectedSheets, analysis, aiAnalysisResult) {
    if (!userRequirements || userRequirements.trim() === '') {
        return generateEmptyAIModule();
    }
    
    // AIが生成したコードのみを格納するシンプルなAIModule
    let aiModuleCode = generateAIModuleHeader();
    
    // AI生成されたVBAコードを直接追加
    if (aiAnalysisResult && aiAnalysisResult.vba_code) {
        aiModuleCode += `' ==========================================
' AI生成VBAコード（対象シート: ${selectedSheets.map(sheet => getSheetName(sheet)).join(', ')}）
' ==========================================

${aiAnalysisResult.vba_code}

`;
    } else {
        aiModuleCode += `' ==========================================
' AI生成コード（要望: ${userRequirements}）
' 対象シート: ${selectedSheets.map(sheet => getSheetName(sheet)).join(', ')}
' ==========================================

' AIコード追加予定地

`;
    }
    
    aiModuleCode += generateSimpleAIModuleFooter();
    
    return aiModuleCode;
}

// AIModuleヘッダー生成
function generateAIModuleHeader() {
    return `' ==========================================
' AIModule - AI生成マクロ専用モジュール
' ==========================================
' このモジュールにはAIによって生成されたカスタムマクロが含まれています
' 基本機能はBasicModuleに、AI機能はこのAIModuleに分離されています
' ==========================================


`;
}

// シンプルなAIModuleフッター生成
function generateSimpleAIModuleFooter() {
    return `


' ==========================================
' AIModule - AI生成マクロ専用モジュール終了
' ==========================================
`;
}

// 空のAIModule生成（マクロがない場合）
function generateEmptyAIModule() {
    return generateAIModuleHeader() + `' 現在、AI生成マクロはありません
' ユーザー要望を入力してAI機能を追加してください

' AIコード追加予定地

` + generateSimpleAIModuleFooter();
}