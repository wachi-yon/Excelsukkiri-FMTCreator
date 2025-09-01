// CSV生成関数 - サンプルデータ作成用
// UTF-8 BOM付きで文字化けを防ぐ

/**
 * サンプルCSVデータを生成する関数
 * @returns {string} UTF-8 BOM付きCSVデータ
 */
function generateSampleCSVData() {
    // サンプルデータの定義
    const headers = [
        '日付',
        '商品ID', 
        '商品名',
        'カテゴリ',
        '顧客ID',
        '地域',
        '店舗',
        '担当者',
        '売上個数',
        '売上金額'
    ];
    
    // サンプル商品データ
    const products = [
        { id: 'P001', name: 'ノートPC', category: '電子機器', price: 89800 },
        { id: 'P002', name: 'マウス', category: '電子機器', price: 2980 },
        { id: 'P003', name: 'キーボード', category: '電子機器', price: 5980 },
        { id: 'P004', name: 'モニター', category: '電子機器', price: 29800 },
        { id: 'P005', name: 'プリンター', category: '事務機器', price: 15800 },
        { id: 'P006', name: '用紙A4', category: '事務用品', price: 480 },
        { id: 'P007', name: 'ボールペン', category: '文房具', price: 120 },
        { id: 'P008', name: 'ファイル', category: '事務用品', price: 380 },
        { id: 'P009', name: '電卓', category: '事務機器', price: 1980 },
        { id: 'P010', name: 'はさみ', category: '文房具', price: 680 }
    ];
    
    // サンプル地域・店舗データ
    const locations = [
        { region: '関東', store: '東京本店', staff: '田中' },
        { region: '関東', store: '横浜店', staff: '佐藤' },
        { region: '関西', store: '大阪店', staff: '鈴木' },
        { region: '関西', store: '京都店', staff: '山田' },
        { region: '中部', store: '名古屋店', staff: '伊藤' },
        { region: '九州', store: '福岡店', staff: '渡辺' }
    ];
    
    // CSV行データを生成
    const rows = [];
    
    // ヘッダー行を追加
    rows.push(headers.join(','));
    
    // データ行を生成（300行のサンプルデータ）
    for (let i = 0; i < 300; i++) {
        const date = new Date(2024, 0, 1 + Math.floor(Math.random() * 90)); // 2024年1月-3月のランダム日付
        const product = products[Math.floor(Math.random() * products.length)];
        const location = locations[Math.floor(Math.random() * locations.length)];
        const customerId = 'C' + String(Math.floor(Math.random() * 9999) + 1).padStart(4, '0');
        const quantity = Math.floor(Math.random() * 10) + 1; // 1-10個
        const amount = product.price * quantity;
        
        const row = [
            formatDate(date),
            product.id,
            product.name,
            product.category,
            customerId,
            location.region,
            location.store,
            location.staff,
            quantity,
            amount
        ];
        
        rows.push(row.join(','));
    }
    
    // UTF-8 BOM付きでCSV文字列を作成
    const csvContent = rows.join('\r\n');
    const utf8BOM = '\ufeff'; // UTF-8 BOM
    
    return utf8BOM + csvContent;
}

/**
 * 日付をYYYY/MM/DD形式でフォーマット
 * @param {Date} date - フォーマットする日付
 * @returns {string} フォーマットされた日付文字列
 */
function formatDate(date) {
    const year = date.getFullYear();
    const month = String(date.getMonth() + 1).padStart(2, '0');
    const day = String(date.getDate()).padStart(2, '0');
    return `${year}/${month}/${day}`;
}

/**
 * シート選択に基づいてカスタマイズされたCSVデータを生成
 * @param {Array} selectedSheets - 選択されたシート配列
 * @returns {string} カスタマイズされたUTF-8 BOM付きCSVデータ
 */
function generateCustomCSVData(selectedSheets) {
    // 基本データを生成
    const baseCSV = generateSampleCSVData();
    
    // 選択されたシートに応じてデータを調整（将来の拡張用）
    // 現在は基本データをそのまま返す
    return baseCSV;
}

/**
 * CSVファイル名を生成
 * @param {Array} selectedSheets - 選択されたシート配列
 * @returns {string} ファイル名
 */
function generateCSVFileName(selectedSheets) {
    if (selectedSheets && selectedSheets.length > 0) {
        return 'data_' + selectedSheets.join('_') + '.csv';
    }
    return 'data.csv';
}