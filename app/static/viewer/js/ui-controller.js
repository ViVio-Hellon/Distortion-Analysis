/**
 * 板歪み可視化アプリケーション
 * UIコントローラーモジュール
 * 
 * ユーザーインターフェース要素とイベント処理を管理します
 */

/**
 * UIコントローラークラス
 */
class UIController {
    /**
     * コンストラクタ
     * @param {HizumiApp} app アプリケーションメインクラス
     */
    constructor(app) {
        this.app = app;
    }
    
    /**
     * UIの初期化
     */
    initUI() {
        // UIの初期値を設定
        this.updateUIFromData();
        
        // パネルのトグル機能
        document.querySelectorAll('.panel-header').forEach(header => {
            header.addEventListener('click', () => {
                header.classList.toggle('collapsed');
                const body = header.nextElementSibling;
                body.classList.toggle('collapsed');
            });
        });
        
        // 初期状態でボタンを無効化
        document.getElementById('export-btn').disabled = true;
        document.getElementById('analyze-btn').disabled = true;
        
        // テーマの初期適用
        this.applyTheme(this.app.dataManager.data.theme);
    }
    
    /**
     * イベントリスナーの登録
     */
    initEventListeners() {
        // ドラッグ＆ドロップ関連
        this.initDragDropEvents();
        
        // タブ切り替え
        this.initTabEvents();
        
        // 設定変更イベント
        this.initSettingsEvents();
        
        // ボタンイベント
        this.initButtonEvents();
        
        // モーダルイベント
        this.initModalEvents();
        
        // コントロールイベント
        this.init3DControlEvents();
        
        // キーボードショートカット
        this.initKeyboardEvents();
        
        // ウィンドウリサイズイベント
        window.addEventListener('resize', () => this.handleResize());
    }
    
    /**
     * ドラッグ＆ドロップイベントの初期化
     */
    initDragDropEvents() {
        // 通常のドロップエリア
        const dropArea = document.getElementById('drop-area');
        const fileInput = document.getElementById('file-input');
        
        dropArea.addEventListener('click', () => fileInput.click());
        
        dropArea.addEventListener('dragover', (e) => {
            e.preventDefault();
            dropArea.classList.add('active');
        });
        
        dropArea.addEventListener('dragleave', () => {
            dropArea.classList.remove('active');
        });
        
        dropArea.addEventListener('drop', (e) => {
            e.preventDefault();
            dropArea.classList.remove('active');
            
            if (e.dataTransfer.files.length) {
                this.app.handleFileUpload(e.dataTransfer.files[0]);
            }
        });
        
        fileInput.addEventListener('change', (e) => {
            if (e.target.files.length) {
                this.app.handleFileUpload(e.target.files[0]);
            }
        });
        
        // ドキュメント全体のドラッグ＆ドロップイベント
        const dropOverlay = document.getElementById('drop-overlay');
        
        document.addEventListener('dragover', (e) => {
            e.preventDefault();
            dropOverlay.classList.add('active');
        });
        
        document.addEventListener('dragleave', (e) => {
            if (e.relatedTarget === null) {
                dropOverlay.classList.remove('active');
            }
        });
        
        document.addEventListener('drop', (e) => {
            e.preventDefault();
            dropOverlay.classList.remove('active');
            
            if (e.dataTransfer.files.length) {
                this.app.handleFileUpload(e.dataTransfer.files[0]);
            }
        });
        
        // ウェルカム画面のドロップエリア
        const welcomeDropArea = document.getElementById('welcome-drop-area');
        const welcomeFileInput = document.getElementById('welcome-file-input');
        
        welcomeDropArea.addEventListener('click', () => welcomeFileInput.click());
        
        welcomeDropArea.addEventListener('dragover', (e) => {
            e.preventDefault();
            welcomeDropArea.classList.add('active');
        });
        
        welcomeDropArea.addEventListener('dragleave', () => {
            welcomeDropArea.classList.remove('active');
        });
        
        welcomeDropArea.addEventListener('drop', (e) => {
            e.preventDefault();
            welcomeDropArea.classList.remove('active');
            
            if (e.dataTransfer.files.length) {
                this.app.handleFileUpload(e.dataTransfer.files[0]);
                this.closeWelcomeScreen();
            }
        });
        
        welcomeFileInput.addEventListener('change', (e) => {
            if (e.target.files.length) {
                this.app.handleFileUpload(e.target.files[0]);
                this.closeWelcomeScreen();
            }
        });
    }
    
    /**
     * タブ切り替えイベントの初期化
     */
    initTabEvents() {
        document.querySelectorAll('.view-tab').forEach(tab => {
            tab.addEventListener('click', () => {
                document.querySelector('.view-tab.active').classList.remove('active');
                tab.classList.add('active');
                
                const tabId = tab.getAttribute('data-tab');
                document.querySelector('.view-panel.active').classList.remove('active');
                document.getElementById(`${tabId}-panel`).classList.add('active');
                
                // 3D表示の場合はリサイズが必要
                if (tabId === 'three') {
                    this.handleResize();
                }
                
                // 分析タブの場合は分析チャートを更新
                if (tabId === 'analysis' && this.app.dataManager.data.processed) {
                    this.app.chartManager.updateAllCharts();
                }
            });
        });
    }
    
    /**
     * 設定変更イベントの初期化
     */
    initSettingsEvents() {
        // Z軸強調倍率スライダー
        const zScaleSlider = document.getElementById('z-scale');
        const zScaleValue = document.getElementById('z-scale-value');
        
        zScaleSlider.addEventListener('input', () => {
            this.app.dataManager.data.zScale = parseInt(zScaleSlider.value);
            zScaleValue.textContent = `${this.app.dataManager.data.zScale}×`;
            if (this.app.dataManager.data.processed) {
                this.app.threeVisualizer.updatePlate(); // リアルタイム更新
            }
        });
        
        // 板厚スライダー
        const plateThicknessSlider = document.getElementById('plate-thickness');
        const plateThicknessValue = document.getElementById('plate-thickness-value');
        
        plateThicknessSlider.addEventListener('input', () => {
            this.app.dataManager.data.plateThickness = parseFloat(plateThicknessSlider.value);
            plateThicknessValue.textContent = this.app.dataManager.data.plateThickness.toFixed(2);
            if (this.app.dataManager.data.processed) {
                this.app.threeVisualizer.updatePlate(); // リアルタイム更新
            }
        });
        
        // カラースキーム
        document.getElementById('color-scheme').addEventListener('change', (e) => {
            this.app.dataManager.data.colorScheme = e.target.value;
            if (this.app.dataManager.data.processed) {
                this.app.threeVisualizer.updatePlate(); // リアルタイム更新
                this.app.updateHeatmap(); // ヒートマップも更新
                this.updateColorLegend(); // レジェンドも更新
            }
        });
        
        // ヒートマップモード
        document.getElementById('heatmap-mode').addEventListener('change', (e) => {
            this.app.dataManager.data.heatmapMode = e.target.value;
            if (this.app.dataManager.data.processed) {
                this.app.updateHeatmap(); // リアルタイム更新
            }
        });
        
        // モデル品質
        document.getElementById('model-quality').addEventListener('change', (e) => {
            this.app.dataManager.data.modelQuality = e.target.value;
            if (this.app.dataManager.data.processed) {
                this.app.threeVisualizer.updatePlate(); // モデル品質変更は再描画が必要
            }
        });
        
        // プリセット選択
        document.getElementById('presets-list').addEventListener('change', (e) => {
            if (e.target.value) {
                this.applyPreset(e.target.value);
            }
        });
        
        // プリセット保存
        document.getElementById('save-preset-btn').addEventListener('click', () => {
            const name = document.getElementById('preset-name').value;
            this.createPreset(name);
        });
        
        // プリセット削除
        document.getElementById('delete-preset-btn').addEventListener('click', () => {
            const id = document.getElementById('presets-list').value;
            if (id) {
                if (confirm(`プリセット「${this.app.dataManager.data.presets[id].name}」を削除してもよろしいですか？`)) {
                    this.deletePreset(id);
                }
            } else {
                showAlert('削除するプリセットを選択してください', 'warning');
            }
        });
        
        // テーマ変更
        document.querySelectorAll('.theme-option').forEach(option => {
            option.addEventListener('click', () => {
                document.querySelector('.theme-option.active').classList.remove('active');
                option.classList.add('active');
                const theme = option.getAttribute('data-theme');
                this.app.dataManager.data.theme = theme;
                this.applyTheme(theme);
            });
        });
    }
    
    /**
     * ボタンイベントの初期化
     */
    initButtonEvents() {
        // サンプルデータボタン
        document.getElementById('sample-data-btn').addEventListener('click', () => {
            this.showSampleDataModal();
        });
        
        // ウェルカム画面のサンプルデータボタン
        document.getElementById('welcome-sample-btn').addEventListener('click', () => {
            this.showSampleDataModal();
            this.closeWelcomeScreen();
        });
        
        // ウェルカム画面閉じるボタン
        document.getElementById('welcome-close').addEventListener('click', () => {
            this.closeWelcomeScreen();
        });
        
        // エクスポートボタン
        document.getElementById('export-btn').addEventListener('click', () => {
            this.showExportModal();
        });
        
        // 分析ボタン
        document.getElementById('analyze-btn').addEventListener('click', () => {
            this.showAnalysisModal();
        });
        
        // テーマ切替ボタン
        document.getElementById('theme-toggle').addEventListener('click', () => {
            this.toggleDarkMode();
        });
        
        // ヘルプボタン
        document.getElementById('help-btn').addEventListener('click', () => {
            this.showHelpModal();
        });
        
        // サイドバー切替（モバイル用）
        document.getElementById('sidebar-toggle').addEventListener('click', () => {
            const sidebar = document.querySelector('.sidebar');
            sidebar.classList.toggle('active');
        });
    }
    
    /**
     * モーダルイベントの初期化
     */
    initModalEvents() {
        // ヘルプモーダル
        document.getElementById('help-close').addEventListener('click', () => this.hideHelpModal());
        document.getElementById('help-close-btn').addEventListener('click', () => this.hideHelpModal());
        
        // エクスポートモーダル
        document.getElementById('export-close').addEventListener('click', () => this.hideExportModal());
        document.getElementById('export-cancel').addEventListener('click', () => this.hideExportModal());
        
        // エクスポートオプション
        document.querySelectorAll('.export-option').forEach(option => {
            option.addEventListener('click', () => {
                const type = option.getAttribute('data-type');
                this.app.exportManager.export(type);
                this.hideExportModal();
            });
        });
        
        // 分析モーダル
        document.getElementById('analysis-close').addEventListener('click', () => this.hideAnalysisModal());
        document.getElementById('analysis-close-btn').addEventListener('click', () => this.hideAnalysisModal());
        document.getElementById('run-analysis-btn').addEventListener('click', () => this.runAnalysis());
        document.getElementById('analysis-type').addEventListener('change', () => this.updateAnalysisOptions());
        
        // サンプルデータモーダル
        document.getElementById('sample-data-close').addEventListener('click', () => this.hideSampleDataModal());
        document.getElementById('sample-data-cancel').addEventListener('click', () => this.hideSampleDataModal());
        document.getElementById('sample-data-load').addEventListener('click', () => {
            const sampleType = document.querySelector('.sample-data-item.active')?.getAttribute('data-sample');
            if (sampleType) {
                this.app.loadSampleData(sampleType);
                this.hideSampleDataModal();
            }
        });
        
        // サンプルデータ選択
        document.querySelectorAll('.sample-data-item').forEach(item => {
            item.addEventListener('click', () => {
                document.querySelector('.sample-data-item.active')?.classList.remove('active');
                item.classList.add('active');
                document.getElementById('sample-data-load').disabled = false;
            });
        });
    }
    
    /**
     * 3Dコントロールイベントの初期化
     */
    init3DControlEvents() {
        // ズームボタン
        document.getElementById('zoom-in-btn').addEventListener('click', () => this.app.threeVisualizer.zoom(1.2));
        document.getElementById('zoom-out-btn').addEventListener('click', () => this.app.threeVisualizer.zoom(0.8));
        
        // リセットボタン
        document.getElementById('reset-view-btn').addEventListener('click', () => this.app.threeVisualizer.resetView());
        
        // グリッド表示切替
        document.getElementById('toggle-grid-btn').addEventListener('click', () => this.app.threeVisualizer.toggleGrid());
        
        // 軸表示切替
        document.getElementById('toggle-axes-btn').addEventListener('click', () => this.app.threeVisualizer.toggleAxes());
        
        // ワイヤーフレーム切替
        document.getElementById('toggle-wireframe-btn').addEventListener('click', () => this.app.threeVisualizer.toggleWireframe());
        
        // スクリーンショット
        document.getElementById('take-screenshot-btn').addEventListener('click', () => this.app.exportManager.exportAsImage());
    }
    
    /**
     * キーボードイベントの初期化
     */
    initKeyboardEvents() {
        window.addEventListener('keydown', (e) => {
            // Space: 3Dビューをリセット
            if (e.key === ' ' && document.activeElement.tagName !== 'INPUT' && document.activeElement.tagName !== 'TEXTAREA') {
                e.preventDefault(); // スクロール防止
                this.app.threeVisualizer.resetView();
            }
            
            // G: グリッド表示切替
            if (e.key === 'g' && document.activeElement.tagName !== 'INPUT' && document.activeElement.tagName !== 'TEXTAREA') {
                this.app.threeVisualizer.toggleGrid();
            }
            
            // A: 軸表示切替
            if (e.key === 'a' && document.activeElement.tagName !== 'INPUT' && document.activeElement.tagName !== 'TEXTAREA') {
                this.app.threeVisualizer.toggleAxes();
            }
            
            // W: ワイヤーフレーム切替
            if (e.key === 'w' && document.activeElement.tagName !== 'INPUT' && document.activeElement.tagName !== 'TEXTAREA') {
                this.app.threeVisualizer.toggleWireframe();
            }
            
            // Esc: モーダルを閉じる
            if (e.key === 'Escape') {
                this.hideAllModals();
            }
        });
    }
    
    /**
     * すべてのモーダルを非表示
     */
    hideAllModals() {
        this.hideHelpModal();
        this.hideExportModal();
        this.hideAnalysisModal();
        this.hideSampleDataModal();
    }
    
    /**
     * リサイズ処理
     */
    handleResize() {
        if (this.app.threeVisualizer) {
            this.app.threeVisualizer.handleResize();
        }
    }
    
    /**
     * カラーレジェンドの更新
     */
    updateColorLegend() {
        const { minZ, maxZ, colorScheme } = this.app.dataManager.data;
        
        document.getElementById('legend-min').textContent = minZ.toFixed(1);
        document.getElementById('legend-max').textContent = maxZ.toFixed(1);
        document.getElementById('heatmap-legend-min').textContent = minZ.toFixed(1);
        document.getElementById('heatmap-legend-max').textContent = maxZ.toFixed(1);
        
        // レジェンドのグラデーションを設定
        const gradient = getGradientForColorScheme(colorScheme);
        document.querySelector('#three-panel .legend-gradient').style.background = gradient;
        document.querySelector('#heatmap-panel .legend-gradient').style.background = gradient;
    }
    
    /**
     * ウェルカム画面を閉じる
     */
    closeWelcomeScreen() {
        const welcomeOverlay = document.getElementById('welcome-overlay');
        welcomeOverlay.style.opacity = '0';
        setTimeout(() => {
            welcomeOverlay.style.display = 'none';
        }, 300);
    }
    
    /**
     * サンプルデータモーダルを表示
     */
    showSampleDataModal() {
        document.getElementById('sample-data-modal').classList.add('active');
        document.getElementById('sample-data-load').disabled = true;
        
        // デフォルト選択をクリア
        document.querySelector('.sample-data-item.active')?.classList.remove('active');
    }
    
    /**
     * サンプルデータモーダルを非表示
     */
    hideSampleDataModal() {
        document.getElementById('sample-data-modal').classList.remove('active');
    }
    
    /**
     * エクスポートモーダルを表示
     */
    showExportModal() {
        document.getElementById('export-modal').classList.add('active');
    }
    
    /**
     * エクスポートモーダルを非表示
     */
    hideExportModal() {
        document.getElementById('export-modal').classList.remove('active');
    }
    
    /**
     * 詳細分析モーダルを表示
     */
    showAnalysisModal() {
        document.getElementById('analysis-modal').classList.add('active');
        
        // 分析タイプの初期選択を設定
        const analysisType = document.getElementById('analysis-type');
        analysisType.value = 'distribution';
        
        // 分析オプションを更新
        this.updateAnalysisOptions();
        
        // 初期分析を実行
        this.runAnalysis();
    }
    
    /**
     * 詳細分析モーダルを非表示
     */
    hideAnalysisModal() {
        document.getElementById('analysis-modal').classList.remove('active');
    }
    
    /**
     * ヘルプモーダルを表示
     */
    showHelpModal() {
        document.getElementById('help-modal').classList.add('active');
    }
    
    /**
     * ヘルプモーダルを非表示
     */
    hideHelpModal() {
        document.getElementById('help-modal').classList.remove('active');
    }
    
    /**
     * ダークモードの切り替え
     */
    toggleDarkMode() {
        const appContainer = document.querySelector('.app-container');
        const themeToggleBtn = document.getElementById('theme-toggle');
        const isDarkMode = appContainer.getAttribute('data-theme') === 'dark';
        
        if (isDarkMode) {
            // ライトモードに切り替え
            appContainer.setAttribute('data-theme', this.app.dataManager.data.theme);
            themeToggleBtn.innerHTML = '<i class="fas fa-moon"></i>';
        } else {
            // ダークモードに切り替え
            appContainer.setAttribute('data-theme', 'dark');
            themeToggleBtn.innerHTML = '<i class="fas fa-sun"></i>';
        }
        
        // 3D表示の背景も更新
        if (this.app.threeVisualizer) {
            this.app.threeVisualizer.updateBackgroundColor(isDarkMode ? 'light' : 'dark');
        }
    }
    
    /**
     * テーマの適用
     * @param {string} theme テーマ名
     */
    applyTheme(theme) {
        const appContainer = document.querySelector('.app-container');
        appContainer.setAttribute('data-theme', theme);
        
        // テーマオプションも更新
        document.querySelectorAll('.theme-option').forEach(option => {
            if (option.getAttribute('data-theme') === theme) {
                option.classList.add('active');
            } else {
                option.classList.remove('active');
            }
        });
        
        // 設定を保存
        this.app.dataManager.saveSettingsToStorage();
    }
    
    /**
     * プリセットの適用
     * @param {string} presetId プリセットID
     */
    applyPreset(presetId) {
        if (!this.app.dataManager.applyPreset(presetId)) {
            showAlert('プリセットの適用に失敗しました', 'danger');
            return;
        }
        
        // UIの更新
        this.updateUIFromData();
        
        // 3D表示の更新
        if (this.app.dataManager.data.processed && this.app.threeVisualizer) {
            this.app.threeVisualizer.updatePlate();
            this.app.threeVisualizer.applyDisplaySettings();
        }
        
        // ヒートマップの更新
        if (this.app.dataManager.data.processed) {
            this.app.updateHeatmap();
        }
        
        // テーマの適用
        this.applyTheme(this.app.dataManager.data.theme);
        
        showAlert('プリセットを適用しました', 'success');
    }
    
    /**
     * 新規プリセットを作成
     * @param {string} name プリセット名
     */
    createPreset(name) {
        // 名前が空の場合はデフォルト名を使用
        if (!name || name.trim() === '') {
            name = '新しいプリセット';
        }
        
        // プリセットを作成して保存
        const presetId = this.app.dataManager.createPreset(name);
        
        // プリセットリストを更新
        this.updatePresetsList();
        
        // 作成したプリセットを選択
        document.getElementById('presets-list').value = presetId;
        
        showAlert(`プリセット「${name}」を保存しました`, 'success');
    }
    
    /**
     * プリセットを削除
     * @param {string} presetId プリセットID
     */
    deletePreset(presetId) {
        // 標準プリセットは削除不可
        if (['standard', 'presentation', 'analysis'].includes(presetId)) {
            showAlert('標準プリセットは削除できません', 'warning');
            return;
        }
        
        // プリセットを削除
        if (this.app.dataManager.deletePreset(presetId)) {
            // プリセットリストを更新
            this.updatePresetsList();
            
            // 選択をクリア
            document.getElementById('presets-list').value = '';
            
            showAlert('プリセットを削除しました', 'success');
        } else {
            showAlert('プリセットの削除に失敗しました', 'danger');
        }
    }
    
    /**
     * プリセットリストの更新
     */
    updatePresetsList() {
        const presetsList = document.getElementById('presets-list');
        const presets = this.app.dataManager.data.presets;
        
        // 既存のオプションをクリア（最初の空オプションは残す）
        while (presetsList.options.length > 1) {
            presetsList.remove(1);
        }
        
        // 標準プリセットを追加
        const standardPresets = ['standard', 'presentation', 'analysis'];
        standardPresets.forEach(id => {
            if (presets[id]) {
                const option = document.createElement('option');
                option.value = id;
                option.textContent = presets[id].name;
                presetsList.appendChild(option);
            }
        });
        
        // カスタムプリセットを追加
        Object.keys(presets).forEach(id => {
            if (!standardPresets.includes(id)) {
                const option = document.createElement('option');
                option.value = id;
                option.textContent = presets[id].name;
                presetsList.appendChild(option);
            }
        });
    }
    
    /**
     * UIをデータから更新
     */
    updateUIFromData() {
        const data = this.app.dataManager.data;
        
        // Z軸強調倍率スライダー
        const zScaleSlider = document.getElementById('z-scale');
        const zScaleValue = document.getElementById('z-scale-value');
        zScaleSlider.value = data.zScale;
        zScaleValue.textContent = `${data.zScale}×`;
        
        // 板厚スライダー
        const plateThicknessSlider = document.getElementById('plate-thickness');
        const plateThicknessValue = document.getElementById('plate-thickness-value');
        plateThicknessSlider.value = data.plateThickness;
        plateThicknessValue.textContent = data.plateThickness.toFixed(2);
        
        // カラースキーム
        document.getElementById('color-scheme').value = data.colorScheme;
        
        // ヒートマップモード
        document.getElementById('heatmap-mode').value = data.heatmapMode;
        
        // モデル品質
        document.getElementById('model-quality').value = data.modelQuality;
    }
    
    /**
     * 統計情報の更新
     */
    updateStats() {
        const data = this.app.dataManager.data;
        
        document.getElementById('point-count').textContent = data.hizumiData.length;
        document.getElementById('plate-size').textContent = 
            `${data.plateWidth.toFixed(1)} × ${data.plateLength.toFixed(1)}`;
        document.getElementById('min-z').textContent = data.minZ.toFixed(2);
        document.getElementById('max-z').textContent = data.maxZ.toFixed(2);
        document.getElementById('avg-z').textContent = data.avgZ.toFixed(2);
        document.getElementById('z-range').textContent = data.zRange.toFixed(2);
        
        // 板のサイズ表示も更新
        document.getElementById('plate-dimensions').innerHTML = 
            `<i class="fas fa-ruler-combined"></i> <span>板サイズ: ${data.plateWidth.toFixed(1)} × ${data.plateLength.toFixed(1)} mm</span>`;
        
        // ファイルステータスの更新
        if (data.fileName) {
            document.getElementById('file-status').innerHTML = 
                `<i class="fas fa-file-csv"></i> <span>${data.fileName}</span>`;
        }
        
        // 分析結果の表示
        if (data.analysisResults) {
            const { warpCoefficient, flatnessScore, qualityScore } = data.analysisResults;
            
            document.getElementById('warp-coefficient').textContent = warpCoefficient;
            document.getElementById('flatness-score').textContent = flatnessScore;
            document.getElementById('z-std-dev').textContent = data.stdDevZ.toFixed(3);
            document.getElementById('quality-score').textContent = `${qualityScore}/100`;
        }
    }
    
    /**
     * 分析オプションの更新
     * 分析タイプに応じてオプションUIを動的に生成
     */
    updateAnalysisOptions() {
        const analysisType = document.getElementById('analysis-type').value;
        const optionsContainer = document.getElementById('analysis-options-container');
        
        // コンテナをクリア
        optionsContainer.innerHTML = '';
        
        switch (analysisType) {
            case 'distribution':
                optionsContainer.innerHTML = `
                    <div class="form-group">
                        <label>ビン数</label>
                        <select id="bin-count" class="form-control">
                            <option value="5">5</option>
                            <option value="10" selected>10</option>
                            <option value="20">20</option>
                            <option value="50">50</option>
                        </select>
                    </div>
                `;
                break;
            case 'profile':
                optionsContainer.innerHTML = `
                    <div class="form-group">
                        <label>プロファイル位置</label>
                        <select id="profile-position" class="form-control">
                            <option value="middle" selected>中央</option>
                            <option value="min">最小高さに沿って</option>
                            <option value="max">最大高さに沿って</option>
                            <option value="custom">カスタム位置</option>
                        </select>
                    </div>
                    <div class="form-group" id="custom-position-container" style="display: none;">
                        <label class="control-label">
                            <span>位置 (%)</span>
                            <span class="control-value" id="position-value">50%</span>
                        </label>
                        <input type="range" id="position-slider" min="0" max="100" value="50" step="1" class="form-control">
                    </div>
                `;
                
                // カスタム位置のイベント追加
                setTimeout(() => {
                    const profilePosition = document.getElementById('profile-position');
                    const customPositionContainer = document.getElementById('custom-position-container');
                    const positionSlider = document.getElementById('position-slider');
                    const positionValue = document.getElementById('position-value');
                    
                    if (profilePosition) {
                        profilePosition.addEventListener('change', (e) => {
                            if (e.target.value === 'custom') {
                                customPositionContainer.style.display = 'block';
                            } else {
                                customPositionContainer.style.display = 'none';
                            }
                        });
                    }
                    
                    if (positionSlider && positionValue) {
                        positionSlider.addEventListener('input', () => {
                            positionValue.textContent = `${positionSlider.value}%`;
                        });
                    }
                }, 100);
                break;
            case 'trend':
                optionsContainer.innerHTML = `
                    <div class="form-group">
                        <label>表示形式</label>
                        <select id="trend-type" class="form-control">
                            <option value="bubble" selected>バブルチャート</option>
                            <option value="contour">等高線</option>
                            <option value="surface">3D表面図</option>
                        </select>
                    </div>
                    <div class="form-group">
                        <label>サンプリング率</label>
                        <select id="trend-sampling" class="form-control">
                            <option value="high">高解像度</option>
                            <option value="medium" selected>中解像度</option>
                            <option value="low">低解像度</option>
                        </select>
                    </div>
                `;
                break;
            case 'quality':
                optionsContainer.innerHTML = `
                    <div class="form-group">
                        <label>評価基準</label>
                        <select id="quality-criteria" class="form-control">
                            <option value="flatness" selected>平坦度重視</option>
                            <option value="gradient">勾配重視</option>
                            <option value="variance">バラツキ重視</option>
                            <option value="balanced">バランス型</option>
                        </select>
                    </div>
                `;
                break;
        }
    }
    
    /**
     * 詳細分析を実行
     */
    runAnalysis() {
        const analysisType = document.getElementById('analysis-type').value;
        const resultContainer = document.getElementById('analysis-result');
        
        // 結果コンテナをクリア
        resultContainer.innerHTML = '<div class="alert alert-info"><i class="fas fa-spinner fa-spin"></i> 分析実行中...</div>';
        
        // 分析オプションの取得
        let options = {};
        
        switch (analysisType) {
            case 'distribution':
                options.binCount = parseInt(document.getElementById('bin-count').value || 10);
                break;
            case 'profile':
                options.profilePosition = document.getElementById('profile-position').value || 'middle';
                if (options.profilePosition === 'custom') {
                    options.positionPercent = parseInt(document.getElementById('position-slider').value || 50);
                }
                break;
            case 'trend':
                options.trendType = document.getElementById('trend-type').value || 'bubble';
                options.sampling = document.getElementById('trend-sampling').value || 'medium';
                break;
            case 'quality':
                options.qualityCriteria = document.getElementById('quality-criteria').value || 'balanced';
                break;
        }
        
        // 分析実行
        setTimeout(() => {
            try {
                let result;
                
                switch (analysisType) {
                    case 'distribution':
                        result = this.app.analysisEngine.runDistributionAnalysis(options);
                        this.displayDistributionAnalysisResult(result);
                        break;
                    case 'profile':
                        result = this.app.analysisEngine.runProfileAnalysis(options);
                        this.displayProfileAnalysisResult(result);
                        break;
                    case 'trend':
                        result = this.app.analysisEngine.runTrendAnalysis(options);
                        this.displayTrendAnalysisResult(result, options);
                        break;
                    case 'quality':
                        result = this.app.analysisEngine.runQualityAnalysis(options);
                        this.displayQualityAnalysisResult(result);
                        break;
                }
            } catch (error) {
                console.error('分析エラー:', error);
                resultContainer.innerHTML = '<div class="alert alert-danger"><i class="fas fa-exclamation-circle"></i> 分析中にエラーが発生しました。</div>';
            }
        }, 300);
    }
    
    /**
     * 高さ分布分析結果の表示
     * @param {object} result 分析結果
     */
    displayDistributionAnalysisResult(result) {
        // グラフの作成
        this.app.chartManager.createAnalysisChart('distribution', {
            labels: result.labels,
            values: result.values,
            normalDistribution: result.normalDistribution
        });
        
        // 結果の表示
        const resultContainer = document.getElementById('analysis-result');
        resultContainer.innerHTML = `
            <div class="stats-container">
                <div class="stat-item">
                    <div class="stat-label">平均値</div>
                    <div class="stat-value">${result.stats.mean.toFixed(2)} μm</div>
                </div>
                <div class="stat-item">
                    <div class="stat-label">標準偏差</div>
                    <div class="stat-value">${result.stats.stdDev.toFixed(2)} μm</div>
                </div>
                <div class="stat-item">
                    <div class="stat-label">最大値</div>
                    <div class="stat-value">${result.stats.max.toFixed(2)} μm</div>
                </div>
                <div class="stat-item">
                    <div class="stat-label">最小値</div>
                    <div class="stat-value">${result.stats.min.toFixed(2)} μm</div>
                </div>
            </div>
            
            <p>高さ分布分析では、測定点の高さ値のヒストグラムを表示しています。青色のバーは実際のデータ分布、赤線は理論的な正規分布を示しています。</p>
            <p>この分布から、歪みの特性や平坦度を評価することができます。分布が正規分布に近いほど、均一な歪みと考えられます。</p>
        `;
    }
    
    /**
     * 断面プロファイル分析結果の表示
     * @param {object} result 分析結果
     */
    displayProfileAnalysisResult(result) {
        // グラフの作成
        this.app.chartManager.createAnalysisChart('profile', {
            positions: result.positions,
            xValues: result.xValues,
            yValues: result.yValues
        }, { fill: true });
        
        // 結果の表示
        const resultContainer = document.getElementById('analysis-result');
        resultContainer.innerHTML = `
            <div class="stats-container">
                <div class="stat-item">
                    <div class="stat-label">X軸勾配</div>
                    <div class="stat-value">${result.xSlope} μm/mm</div>
                </div>
                <div class="stat-item">
                    <div class="stat-label">Y軸勾配</div>
                    <div class="stat-value">${result.ySlope} μm/mm</div>
                </div>
                <div class="stat-item">
                    <div class="stat-label">X位置</div>
                    <div class="stat-value">${result.xPosition.toFixed(1)} mm</div>
                </div>
                <div class="stat-item">
                    <div class="stat-label">Y位置</div>
                    <div class="stat-value">${result.yPosition.toFixed(1)} mm</div>
                </div>
            </div>
            
            <p>断面プロファイル分析では、指定位置のX軸およびY軸方向の高さプロファイルを表示しています。</p>
            <p>X軸方向の傾斜は ${Math.abs(parseFloat(result.xSlope)).toFixed(4)} μm/mm、Y軸方向の傾斜は ${Math.abs(parseFloat(result.ySlope)).toFixed(4)} μm/mmです。この値が小さいほど平坦であることを示します。</p>
        `;
    }
    
    /**
     * 歪み傾向分析結果の表示
     * @param {object} result 分析結果
     * @param {object} options 分析オプション
     */
    displayTrendAnalysisResult(result, options) {
        // グラフの作成
        this.app.chartManager.createAnalysisChart('trend', {
            points: result.points,
            colors: result.colors,
            pointSizes: result.pointSizes,
            pointsData: result.pointsData
        }, { trendType: options.trendType });
        
        // 表示形式の日本語名
        const trendTypeNames = {
            'bubble': 'バブルチャート',
            'contour': '等高線',
            'surface': '3D表面図'
        };
        
        // 結果の表示
        const resultContainer = document.getElementById('analysis-result');
        resultContainer.innerHTML = `
            <div class="stats-container">
                <div class="stat-item">
                    <div class="stat-label">データ点数</div>
                    <div class="stat-value">${result.stats.pointCount}</div>
                </div>
                <div class="stat-item">
                    <div class="stat-label">表示形式</div>
                    <div class="stat-value">${trendTypeNames[options.trendType] || options.trendType}</div>
                </div>
                <div class="stat-item">
                    <div class="stat-label">X範囲</div>
                    <div class="stat-value">${result.stats.xRange[0].toFixed(1)} - ${result.stats.xRange[1].toFixed(1)}</div>
                </div>
                <div class="stat-item">
                    <div class="stat-label">Y範囲</div>
                    <div class="stat-value">${result.stats.yRange[0].toFixed(1)} - ${result.stats.yRange[1].toFixed(1)}</div>
                </div>
            </div>
            
            <p>歪み傾向分析では、板全体の歪みパターンを視覚化しています。色は高さを表し、青から赤にかけて高さが高くなります。</p>
            <p>${trendTypeNames[options.trendType] || options.trendType}表示により、歪みの空間的な分布を確認できます。集中している領域や勾配の急な部分を特定するのに役立ちます。</p>
        `;
    }
    
    /**
     * 品質評価分析結果の表示
     * @param {object} result 分析結果
     */
    displayQualityAnalysisResult(result) {
        // グラフの作成
        this.app.chartManager.createAnalysisChart('quality', {
            labels: result.labels,
            values: result.values
        });
        
        // 評価基準の日本語名
        const criteriaNames = {
            'flatness': '平坦度重視',
            'gradient': '勾配重視',
            'variance': 'バラツキ重視',
            'balanced': 'バランス型'
        };
        
        // グレードの説明
        const gradeDescriptions = {
            'S': '極めて優れた品質',
            'A': '非常に良好な品質',
            'B': '良好な品質',
            'C': '許容範囲内の品質',
            'D': '改善が必要な品質',
            'E': '大幅な改善が必要な品質'
        };
        
        // 結果の表示
        const resultContainer = document.getElementById('analysis-result');
        resultContainer.innerHTML = `
            <div class="stats-container">
                <div class="stat-item">
                    <div class="stat-label">総合評価</div>
                    <div class="stat-value">${result.scores.overall.toFixed(1)}/100</div>
                </div>
                <div class="stat-item">
                    <div class="stat-label">品質グレード</div>
                    <div class="stat-value">${result.grade}</div>
                </div>
                <div class="stat-item">
                    <div class="stat-label">評価基準</div>
                    <div class="stat-value">${criteriaNames[result.criteria] || result.criteria}</div>
                </div>
                <div class="stat-item">
                    <div class="stat-label">使用適性</div>
                    <div class="stat-value">${result.scores.usability.toFixed(1)}/100</div>
                </div>
            </div>
            
            <p>品質評価分析では、平坦度（${result.scores.flatness.toFixed(1)}）、勾配均一性（${result.scores.gradient.toFixed(1)}）、バラツキ（${result.scores.variance.toFixed(1)}）の観点から総合的な評価を行っています。</p>
            <p>総合評価は${result.scores.overall.toFixed(1)}点で、品質グレードは「${result.grade}」（${gradeDescriptions[result.grade] || '評価不能'}）です。使用適性スコアは${result.scores.usability.toFixed(1)}点となります。</p>
        `;
    }
}
