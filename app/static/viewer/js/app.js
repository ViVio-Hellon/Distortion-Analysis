/**
 * 板歪み可視化アプリケーション
 * メインアプリケーションモジュール
 * 
 * アプリケーション全体の初期化と制御を行います
 */

/**
 * アプリケーションメインクラス
 */
class HizumiApp {
    /**
     * コンストラクタ
     */
    constructor() {
        // データ管理オブジェクトの初期化
        this.dataManager = new DataManager();
        
        // 各モジュールの初期化
        this.initModules();
        
        // UIの初期化
        this.initUI();
        
        // 初期表示を設定
        this.uiController.applyTheme(this.dataManager.data.theme);
        
        // 初回訪問チェック
        this.checkFirstVisit();
    }
    
    /**
     * 各モジュールの初期化
     */
    initModules() {
        // データマネージャーの設定を読み込み
        this.dataManager.loadSettingsFromStorage();
        this.dataManager.loadPresets();
        
        // Three.js可視化モジュールの初期化
        this.threeVisualizer = new ThreeVisualizer(this.dataManager);
        
        // チャート管理モジュールの初期化
        this.chartManager = new ChartManager(this.dataManager);
        
        // 分析エンジンの初期化
        this.analysisEngine = new AnalysisEngine(this.dataManager);
        
        // エクスポート管理モジュールの初期化
        this.exportManager = new ExportManager(this.dataManager, this.threeVisualizer, this.chartManager);
        
        // UIコントローラーの初期化
        this.uiController = new UIController(this);
    }
    
    /**
     * UIの初期化
     */
    initUI() {
        // UIコントローラーでUIを初期化
        this.uiController.initUI();
        
        // イベントリスナーの登録
        this.uiController.initEventListeners();
        
        // プリセットリストの更新
        this.uiController.updatePresetsList();
    }
    
    /**
     * 初回訪問チェック
     */
    checkFirstVisit() {
        // ローカルストレージから初回訪問フラグを取得
        const isFirstVisit = localStorage.getItem('hizumiAppFirstVisit') !== 'false';
        
        if (isFirstVisit) {
            // 初回訪問の場合はウェルカム画面を表示
            document.getElementById('welcome-overlay').style.display = 'flex';
            
            // 初回訪問フラグをfalseに設定
            localStorage.setItem('hizumiAppFirstVisit', 'false');
        }
    }
    
    /**
     * ファイルアップロード処理
     * @param {File} file アップロードされたファイル
     */
    handleFileUpload(file) {
        if (file.type !== 'text/csv' && !file.name.endsWith('.csv')) {
            showAlert('CSVファイル形式のみアップロード可能です。', 'danger');
            return;
        }
        
        const fileInfo = document.getElementById('file-info');
        fileInfo.innerHTML = `<strong>${file.name}</strong> (${formatFileSize(file.size)})`;
        
        // ファイル名を保存
        this.dataManager.data.fileName = file.name;
        
        // ファイルを読み込む
        const reader = new FileReader();
        
        reader.onload = (e) => {
            try {
                // スピナーを表示
                document.getElementById('loading-spinner').style.display = 'block';
                
                // 非同期で処理を実行
                setTimeout(() => {
                    try {
                        // ファイルコンテンツを保存して処理
                        if (!this.dataManager.parseFileContent(e.target.result)) {
                            throw new Error('データの処理に失敗しました。');
                        }
                        
                        // 処理成功後の更新
                        this.afterDataProcessed();
                    } catch (error) {
                        console.error('データ処理エラー:', error);
                        showAlert('データの処理中にエラーが発生しました。', 'danger');
                    } finally {
                        // スピナーを非表示
                        document.getElementById('loading-spinner').style.display = 'none';
                    }
                }, 100);
                
                showAlert('ファイルを読み込みました', 'success');
            } catch (error) {
                console.error('ファイル読み込みエラー:', error);
                showAlert('ファイルの読み込み中にエラーが発生しました。', 'danger');
            }
        };
        
        reader.onerror = () => {
            showAlert('ファイルの読み込み中にエラーが発生しました。', 'danger');
        };
        
        reader.readAsText(file);
    }
    
    /**
     * サンプルデータ読み込み
     * @param {string} type サンプルデータタイプ
     */
    loadSampleData(type = 'detailed') {
        // スピナーを表示
        document.getElementById('loading-spinner').style.display = 'block';
        
        // 非同期で処理を実行
        setTimeout(() => {
            try {
                // サンプルデータを読み込み
                if (!this.dataManager.loadSampleData(type)) {
                    throw new Error('サンプルデータの読み込みに失敗しました。');
                }
                
                // 処理成功後の更新
                this.afterDataProcessed();
                
                showAlert('サンプルデータを読み込みました', 'info');
            } catch (error) {
                console.error('サンプルデータ読み込みエラー:', error);
                showAlert('サンプルデータの読み込み中にエラーが発生しました。', 'danger');
            } finally {
                // スピナーを非表示
                document.getElementById('loading-spinner').style.display = 'none';
            }
        }, 100);
    }
    
    /**
     * データ処理後の更新処理
     */
    afterDataProcessed() {
        // 分析データの計算
        this.analysisEngine.calculateAnalysisData();
        
        // 3D表示の更新
        this.threeVisualizer.updatePlate();
        
        // ヒートマップの更新
        this.updateHeatmap();
        
        // 統計情報の更新
        this.uiController.updateStats();
        
        // カラーレジェンドの更新
        this.uiController.updateColorLegend();
        
        // チャートの初期化と更新
        this.chartManager.initCharts();
        
        // エクスポートボタン・分析ボタンを有効化
        document.getElementById('export-btn').disabled = false;
        document.getElementById('analyze-btn').disabled = false;
        
        // 成功アラート表示
        showAlert(`${this.dataManager.data.hizumiData.length}ポイントのデータを処理しました`, 'success');
    }
    
    /**
     * ヒートマップの更新
     */
    updateHeatmap() {
        const { matrix, uniqueX, uniqueY, minZ, maxZ, heatmapMode, colorScheme } = this.dataManager.data;
        const container = document.getElementById('heatmap-wrapper');
        
        // コンテナをクリア
        container.innerHTML = '';
        
        // ヒートマップ解像度に応じたステップサイズ
        let stepX = 1, stepY = 1;
        const heatmapResolution = this.dataManager.data.heatmapResolution || 'medium';
        
        if (heatmapResolution === 'medium') {
            stepX = Math.max(1, Math.floor(uniqueX.length / 50));
            stepY = Math.max(1, Math.floor(uniqueY.length / 50));
        } else if (heatmapResolution === 'low') {
            stepX = Math.max(1, Math.floor(uniqueX.length / 30));
            stepY = Math.max(1, Math.floor(uniqueY.length / 30));
        }
        
        // テーブル作成
        const table = document.createElement('table');
        table.className = 'heatmap-table';
        
        // ヘッダー行（X軸ラベル）を作成
        const headerRow = document.createElement('tr');
        
        // 左上の空セル
        const topLeftCell = document.createElement('th');
        headerRow.appendChild(topLeftCell);
        
        // X軸ラベル
        for (let i = 0; i < uniqueX.length; i += stepX) {
            const x = uniqueX[i];
            const th = document.createElement('th');
            th.textContent = x.toFixed(1);
            headerRow.appendChild(th);
        }
        
        table.appendChild(headerRow);
        
        // マトリクスの各行を作成
        for (let yIndex = 0; yIndex < matrix.length; yIndex += stepY) {
            const row = matrix[yIndex];
            const tr = document.createElement('tr');
            
            // Y軸ラベル
            const yLabel = document.createElement('th');
            yLabel.textContent = uniqueY[yIndex].toFixed(1);
            tr.appendChild(yLabel);
            
            // 各セル
            for (let xIndex = 0; xIndex < row.length; xIndex += stepX) {
                const value = row[xIndex];
                const td = document.createElement('td');
                
                if (value !== null) {
                    // 値の正規化（0～1の範囲に）
                    const normalizedValue = (value - minZ) / (maxZ - minZ || 1);
                    
                    // ヒートマップの表示モードによって分岐
                    if (heatmapMode === 'color' || heatmapMode === 'both') {
                        // 色付きのセル
                        td.style.backgroundColor = getColorForValue(normalizedValue, colorScheme);
                    }
                    
                    if (heatmapMode === 'numeric' || heatmapMode === 'both') {
                        // 数値表示
                        const textSpan = document.createElement('span');
                        textSpan.textContent = value.toFixed(1);
                        
                        if (heatmapMode === 'both') {
                            // 背景に応じて文字色を調整
                            const brightness = getBrightness(normalizedValue);
                            textSpan.style.color = brightness < 0.5 ? 'white' : 'black';
                        }
                        
                        td.appendChild(textSpan);
                    }
                    
                    // ツールチップのためのデータ属性
                    td.setAttribute('data-x', uniqueX[xIndex]);
                    td.setAttribute('data-y', uniqueY[yIndex]);
                    td.setAttribute('data-z', value);
                    
                    // ツールチップイベント
                    td.addEventListener('mouseover', (e) => this.showTooltip(e, uniqueX[xIndex], uniqueY[yIndex], value));
                    td.addEventListener('mouseout', () => this.hideTooltip());
                }
                
                tr.appendChild(td);
            }
            
            table.appendChild(tr);
        }
        
        container.appendChild(table);
    }
    
    /**
     * ツールチップを表示
     * @param {Event} event マウスイベント
     * @param {number} x X座標
     * @param {number} y Y座標
     * @param {number} z Z座標（高さ）
     */
    showTooltip(event, x, y, z) {
        const tooltip = document.getElementById('tooltip');
        tooltip.innerHTML = `X: ${x.toFixed(1)} mm, Y: ${y.toFixed(1)} mm, Z: ${z.toFixed(2)} μm`;
        tooltip.style.display = 'block';
        tooltip.style.left = `${event.pageX + 10}px`;
        tooltip.style.top = `${event.pageY + 10}px`;
    }
    
    /**
     * ツールチップを非表示
     */
    hideTooltip() {
        const tooltip = document.getElementById('tooltip');
        tooltip.style.display = 'none';
    }
    
    /**
     * ウィンドウリサイズ時の処理
     */
    handleResize() {
        if (this.threeVisualizer) {
            this.threeVisualizer.handleResize();
        }
    }
    
    /**
     * アプリのクリーンアップ
     */
    dispose() {
        // Three.jsのクリーンアップ
        if (this.threeVisualizer) {
            this.threeVisualizer.dispose();
        }
        
        // チャートのクリーンアップ
        if (this.chartManager) {
            this.chartManager.dispose();
        }
        
        // イベントリスナーの削除など必要に応じて
    }
}

/**
 * DOMコンテンツロード時の処理
 */
document.addEventListener('DOMContentLoaded', () => {
    // モジュールの初期化
    window.app = new HizumiApp();
});
