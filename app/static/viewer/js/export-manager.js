/**
 * 板歪み可視化アプリケーション
 * エクスポート管理モジュール
 * 
 * データや分析結果のエクスポート機能を提供します
 */

/**
 * エクスポート管理クラス
 */
class ExportManager {
    /**
     * コンストラクタ
     * @param {DataManager} dataManager データ管理オブジェクト
     * @param {ThreeVisualizer} threeVisualizer Three.js可視化オブジェクト
     * @param {ChartManager} chartManager チャート管理オブジェクト
     */
    constructor(dataManager, threeVisualizer, chartManager) {
        this.dataManager = dataManager;
        this.threeVisualizer = threeVisualizer;
        this.chartManager = chartManager;
    }
    
    /**
     * CSVとしてエクスポート
     * @return {boolean} エクスポート成功フラグ
     */
    exportAsCSV() {
        if (!this.dataManager.data.processed) {
            showAlert('エクスポートするデータがありません。', 'warning');
            return false;
        }
        
        try {
            // CSVデータを生成
            const csvData = this.dataManager.exportCSV();
            
            // ファイル名を生成
            const fileName = this.getExportFileName('csv');
            
            // ダウンロード
            downloadFile(csvData, fileName, 'text/csv;charset=utf-8');
            
            showAlert('CSVファイルをエクスポートしました。', 'success');
            return true;
        } catch (error) {
            console.error('CSVエクスポートエラー:', error);
            showAlert('CSVエクスポートに失敗しました。', 'danger');
            return false;
        }
    }
    
    /**
     * JSONとしてエクスポート
     * @return {boolean} エクスポート成功フラグ
     */
    exportAsJSON() {
        if (!this.dataManager.data.processed) {
            showAlert('エクスポートするデータがありません。', 'warning');
            return false;
        }
        
        try {
            // JSONデータを生成
            const jsonData = this.dataManager.exportJSON();
            
            // ファイル名を生成
            const fileName = this.getExportFileName('json');
            
            // ダウンロード
            downloadFile(jsonData, fileName, 'application/json;charset=utf-8');
            
            showAlert('JSONファイルをエクスポートしました。', 'success');
            return true;
        } catch (error) {
            console.error('JSONエクスポートエラー:', error);
            showAlert('JSONエクスポートに失敗しました。', 'danger');
            return false;
        }
    }
    
    /**
     * Excel形式でエクスポート (実際はCSVとして保存)
     * @return {boolean} エクスポート成功フラグ
     */
    exportAsExcel() {
        if (!this.dataManager.data.processed) {
            showAlert('エクスポートするデータがありません。', 'warning');
            return false;
        }
        
        try {
            // CSVデータにExcel用のBOMを追加
            const csvData = '\ufeff' + this.dataManager.exportCSV();
            
            // ファイル名を生成
            const fileName = this.getExportFileName('csv');
            
            // ダウンロード
            downloadFile(csvData, fileName, 'text/csv;charset=utf-8');
            
            showAlert('Excel用のCSVファイルをエクスポートしました。', 'success');
            return true;
        } catch (error) {
            console.error('Excelエクスポートエラー:', error);
            showAlert('Excelエクスポートに失敗しました。', 'danger');
            return false;
        }
    }
    
    /**
     * 現在の3D表示を画像としてエクスポート
     * @return {boolean} エクスポート成功フラグ
     */
    exportAsImage() {
        if (!this.threeVisualizer || !this.threeVisualizer.three.renderer) {
            showAlert('3D表示が初期化されていません。', 'warning');
            return false;
        }
        
        try {
            // スクリーンショットを取得
            const imageDataURL = this.threeVisualizer.takeScreenshot();
            if (!imageDataURL) {
                throw new Error('スクリーンショットの取得に失敗しました。');
            }
            
            // ファイル名を生成
            const fileName = this.getExportFileName('png');
            
            // ダウンロードリンクを作成
            const a = document.createElement('a');
            a.href = imageDataURL;
            a.download = fileName;
            a.click();
            
            showAlert('3D表示の画像をエクスポートしました。', 'success');
            return true;
        } catch (error) {
            console.error('画像エクスポートエラー:', error);
            showAlert('画像エクスポートに失敗しました。', 'danger');
            return false;
        }
    }
    
    /**
     * 分析レポートをエクスポート (HTML形式)
     * @return {boolean} エクスポート成功フラグ
     */
    exportAsReport() {
        if (!this.dataManager.data.processed) {
            showAlert('エクスポートするデータがありません。', 'warning');
            return false;
        }
        
        try {
            // レポートHTMLを生成
            const reportHtml = this.generateReportHtml();
            
            // ファイル名を生成
            const fileName = this.getExportFileName('html', true);
            
            // ダウンロード
            downloadFile(reportHtml, fileName, 'text/html;charset=utf-8');
            
            showAlert('分析レポートをエクスポートしました。', 'success');
            return true;
        } catch (error) {
            console.error('レポートエクスポートエラー:', error);
            showAlert('レポートエクスポートに失敗しました。', 'danger');
            return false;
        }
    }
    
    /**
     * エクスポートファイル名を生成
     * @param {string} extension ファイル拡張子
     * @param {boolean} isReport レポートフラグ
     * @return {string} ファイル名
     */
    getExportFileName(extension, isReport = false) {
        const now = new Date();
        const dateStr = now.getFullYear() + 
                       ('0' + (now.getMonth() + 1)).slice(-2) + 
                       ('0' + now.getDate()).slice(-2) + '_' +
                       ('0' + now.getHours()).slice(-2) + 
                       ('0' + now.getMinutes()).slice(-2);
        
        // 元のファイル名があれば利用
        let baseName = 'hizumi_data';
        if (this.dataManager.data.fileName) {
            // 拡張子を除去
            baseName = this.dataManager.data.fileName.replace(/\.[^/.]+$/, '');
        }
        
        // レポートフラグが立っていればレポート用の名前に
        if (isReport) {
            baseName += '_report';
        }
        
        return `${baseName}_${dateStr}.${extension}`;
    }
    
    /**
     * HTML形式のレポートを生成
     * @return {string} レポートHTML
     */
    generateReportHtml() {
        const { 
            minZ, maxZ, avgZ, zRange, stdDevZ, 
            plateWidth, plateLength, hizumiData,
            fileName
        } = this.dataManager.data;
        
        const { 
            warpCoefficient, flatnessScore, qualityScore 
        } = this.dataManager.data.analysisResults;
        
        // 3D表示のスクリーンショット
        const threeDimension = this.threeVisualizer.takeScreenshot();
        
        // ヒートマップ画像 (まだ実装できていないのでダミー)
        const heatmapImage = '';
        
        // 日時フォーマット
        const now = new Date();
        const dateTimeStr = now.toLocaleString('ja-JP');
        
        // レポートHTMLの生成
        return `<!DOCTYPE html>
<html lang="ja">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>板歪み分析レポート</title>
    <style>
        body {
            font-family: 'Helvetica Neue', Arial, sans-serif;
            line-height: 1.6;
            color: #333;
            max-width: 1200px;
            margin: 0 auto;
            padding: 20px;
        }
        .header {
            text-align: center;
            margin-bottom: 30px;
            padding-bottom: 20px;
            border-bottom: 1px solid #eee;
        }
        .header h1 {
            margin: 0;
            color: #2c3e50;
        }
        .header p {
            color: #7f8c8d;
            margin: 5px 0;
        }
        .section {
            margin-bottom: 30px;
            padding-bottom: 20px;
            border-bottom: 1px solid #eee;
        }
        .section h2 {
            color: #2980b9;
            margin-top: 0;
        }
        .stats-container {
            display: flex;
            flex-wrap: wrap;
            gap: 20px;
            margin-bottom: 20px;
        }
        .stat-item {
            flex: 1;
            min-width: 120px;
            background-color: #f8f9fa;
            padding: 15px;
            border-radius: 5px;
            box-shadow: 0 1px 3px rgba(0,0,0,0.1);
        }
        .stat-label {
            font-size: 14px;
            color: #7f8c8d;
            margin-bottom: 5px;
        }
        .stat-value {
            font-size: 18px;
            font-weight: bold;
            color: #2c3e50;
        }
        .visualization {
            margin: 20px 0;
            text-align: center;
        }
        .visualization img {
            max-width: 100%;
            max-height: 400px;
            border: 1px solid #ddd;
            border-radius: 5px;
            box-shadow: 0 2px 5px rgba(0,0,0,0.1);
        }
        .data-table {
            width: 100%;
            border-collapse: collapse;
            margin: 20px 0;
            font-size: 14px;
        }
        .data-table th {
            background-color: #f2f2f2;
            padding: 10px;
            text-align: left;
            border: 1px solid #ddd;
        }
        .data-table td {
            padding: 8px 10px;
            border: 1px solid #ddd;
        }
        .data-table tr:nth-child(even) {
            background-color: #f9f9f9;
        }
        .footer {
            text-align: center;
            color: #7f8c8d;
            font-size: 14px;
            margin-top: 50px;
        }
        @media print {
            body {
                padding: 0;
                font-size: 12px;
            }
            .no-print {
                display: none;
            }
            .visualization img {
                max-height: 300px;
            }
        }
    </style>
</head>
<body>
    <div class="header">
        <h1>板歪み分析レポート</h1>
        <p>ファイル名: ${fileName || '未設定'}</p>
        <p>生成日時: ${dateTimeStr}</p>
    </div>
    
    <div class="section">
        <h2>基本情報</h2>
        <div class="stats-container">
            <div class="stat-item">
                <div class="stat-label">板サイズ</div>
                <div class="stat-value">${plateWidth.toFixed(1)} × ${plateLength.toFixed(1)} mm</div>
            </div>
            <div class="stat-item">
                <div class="stat-label">データ点数</div>
                <div class="stat-value">${hizumiData.length}</div>
            </div>
            <div class="stat-item">
                <div class="stat-label">最小高さ</div>
                <div class="stat-value">${minZ.toFixed(2)} μm</div>
            </div>
            <div class="stat-item">
                <div class="stat-label">最大高さ</div>
                <div class="stat-value">${maxZ.toFixed(2)} μm</div>
            </div>
            <div class="stat-item">
                <div class="stat-label">平均高さ</div>
                <div class="stat-value">${avgZ.toFixed(2)} μm</div>
            </div>
            <div class="stat-item">
                <div class="stat-label">高さ偏差</div>
                <div class="stat-value">${zRange.toFixed(2)} μm</div>
            </div>
        </div>
    </div>
    
    <div class="section">
        <h2>可視化</h2>
        <div class="visualization">
            <h3>3D表示</h3>
            ${threeDimension ? `<img src="${threeDimension}" alt="3D visualization">` : '<p>3D表示がありません</p>'}
        </div>
    </div>
    
    <div class="section">
        <h2>分析結果</h2>
        <div class="stats-container">
            <div class="stat-item">
                <div class="stat-label">歪み係数</div>
                <div class="stat-value">${warpCoefficient}</div>
            </div>
            <div class="stat-item">
                <div class="stat-label">平坦度評価</div>
                <div class="stat-value">${flatnessScore}/100</div>
            </div>
            <div class="stat-item">
                <div class="stat-label">標準偏差</div>
                <div class="stat-value">${stdDevZ.toFixed(3)} μm</div>
            </div>
            <div class="stat-item">
                <div class="stat-label">品質評価</div>
                <div class="stat-value">${qualityScore}/100</div>
            </div>
        </div>
    </div>
    
    <div class="section">
        <h2>データサンプル（先頭20点）</h2>
        <table class="data-table">
            <thead>
                <tr>
                    <th>ID</th>
                    <th>X (mm)</th>
                    <th>Y (mm)</th>
                    <th>Z (μm)</th>
                </tr>
            </thead>
            <tbody>
                ${hizumiData.slice(0, 20).map(point => `
                <tr>
                    <td>${point.id}</td>
                    <td>${point.x.toFixed(2)}</td>
                    <td>${point.y.toFixed(2)}</td>
                    <td>${(point.z + avgZ).toFixed(2)}</td>
                </tr>
                `).join('')}
            </tbody>
        </table>
        ${hizumiData.length > 20 ? `<p>他 ${hizumiData.length - 20} 点のデータは省略されています。</p>` : ''}
    </div>
    
    <div class="footer">
        <p>このレポートは板歪み可視化アプリケーション v3.0で生成されました</p>
    </div>
</body>
</html>`;
    }
    
    /**
     * 指定されたタイプでエクスポート
     * @param {string} type エクスポートタイプ
     * @return {boolean} エクスポート成功フラグ
     */
    export(type) {
        switch (type) {
            case 'csv':
                return this.exportAsCSV();
            case 'excel':
                return this.exportAsExcel();
            case 'json':
                return this.exportAsJSON();
            case 'image':
                return this.exportAsImage();
            case 'report':
                return this.exportAsReport();
            default:
                showAlert('サポートされていないエクスポート形式です。', 'warning');
                return false;
        }
    }
}
