/**
 * 板歪み可視化アプリケーション
 * データ管理モジュール
 * 
 * HIZUMIデータの読み込み、解析、保存、エクスポートを行います
 */

/**
 * データ管理クラス
 */
class DataManager {
    /**
     * コンストラクタ
     */
    constructor() {
        this.resetData();
    }
    
    /**
     * データをリセット
     */
    resetData() {
        this.data = {
            hizumiData: [],       // 元の歪みデータポイント
            matrix: null,         // 2次元マトリクス
            nx: 0,                // X方向のポイント数
            ny: 0,                // Y方向のポイント数
            uniqueX: [],          // 一意のX座標値
            uniqueY: [],          // 一意のY座標値
            minZ: 0,              // Z値の最小値
            maxZ: 0,              // Z値の最大値
            avgZ: 0,              // Z値の平均値
            zRange: 0,            // Z値の範囲（最大-最小）
            stdDevZ: 0,           // Z値の標準偏差
            zScale: 100,          // Z軸強調倍率（初期値100倍）
            plateThickness: 0.1,  // 板厚 (mm)
            colorScheme: 'blue-red', // カラースキーム
            heatmapMode: 'color',    // ヒートマップ表示モード
            plateWidth: 0,        // 板の幅（X方向）
            plateLength: 0,       // 板の長さ（Y方向）
            fileContent: null,    // 読み込んだファイルの内容
            fileName: '',         // ファイル名
            
            // 表示設定
            gridDisplay: 'show',  // グリッド表示
            axisLabels: 'show',   // 軸ラベル表示
            bgColor: 'dark',      // 背景色
            modelQuality: 'medium', // 3Dモデル品質
            heatmapResolution: 'medium', // ヒートマップ解像度
            theme: 'blue',        // テーマカラー
            
            // プリセット
            presets: {},
            
            // 分析結果
            analysisResults: {},
            
            // 処理済みフラグ
            processed: false
        };
    }
    
    /**
     * データ設定を取得
     * @return {object} 現在のデータ設定
     */
    getSettings() {
        return {
            zScale: this.data.zScale,
            plateThickness: this.data.plateThickness,
            colorScheme: this.data.colorScheme,
            heatmapMode: this.data.heatmapMode,
            gridDisplay: this.data.gridDisplay,
            axisLabels: this.data.axisLabels,
            bgColor: this.data.bgColor,
            modelQuality: this.data.modelQuality,
            heatmapResolution: this.data.heatmapResolution,
            theme: this.data.theme
        };
    }
    
    /**
     * 設定を適用
     * @param {object} settings 設定オブジェクト
     */
    applySettings(settings) {
        // 各設定をデータに適用
        if (settings.zScale !== undefined) this.data.zScale = settings.zScale;
        if (settings.plateThickness !== undefined) this.data.plateThickness = settings.plateThickness;
        if (settings.colorScheme !== undefined) this.data.colorScheme = settings.colorScheme;
        if (settings.heatmapMode !== undefined) this.data.heatmapMode = settings.heatmapMode;
        if (settings.gridDisplay !== undefined) this.data.gridDisplay = settings.gridDisplay;
        if (settings.axisLabels !== undefined) this.data.axisLabels = settings.axisLabels;
        if (settings.bgColor !== undefined) this.data.bgColor = settings.bgColor;
        if (settings.modelQuality !== undefined) this.data.modelQuality = settings.modelQuality;
        if (settings.heatmapResolution !== undefined) this.data.heatmapResolution = settings.heatmapResolution;
        if (settings.theme !== undefined) this.data.theme = settings.theme;
    }
    
    /**
     * ファイルコンテンツを解析
     * @param {string} content ファイルコンテンツ
     * @return {boolean} 解析成功フラグ
     */
    parseFileContent(content) {
        try {
            this.data.fileContent = content;
            this.parseHizumiData(content);
            this.createMatrix();
            return true;
        } catch (error) {
            console.error('ファイル解析エラー:', error);
            return false;
        }
    }
    
    /**
     * HIZUMIデータの解析
     * @param {string} content CSVファイルの内容
     */
    parseHizumiData(content) {
        const lines = content.split(/\r?\n/);
        let hizumiSection = false;
        this.data.hizumiData = [];
        
        for (let i = 0; i < lines.length; i++) {
            const line = lines[i].trim();
            
            if (line === 'HIZUMI') {
                hizumiSection = true;
                continue;
            }
            
            if (hizumiSection) {
                if (line.includes(',')) {
                    // Nx,Nyの行を確認
                    if (line.split(',').length === 2 && !isNaN(parseInt(line.split(',')[0]))) {
                        const parts = line.split(',');
                        this.data.nx = parseInt(parts[0]);
                        this.data.ny = parseInt(parts[1]);
                        continue;
                    }
                    
                    // データ行を処理
                    const parts = line.split(',');
                    if (parts.length >= 4 && !isNaN(parseInt(parts[0]))) {
                        this.data.hizumiData.push({
                            id: parseInt(parts[0]),
                            x: parseFloat(parts[1]),
                            y: parseFloat(parts[2]),
                            z: parseFloat(parts[3])
                        });
                    }
                } else if (line === '' && this.data.hizumiData.length > 0) {
                    // 空行が来たらセクション終了
                    break;
                }
            }
        }
        
        // データがない場合はエラー
        if (this.data.hizumiData.length === 0) {
            throw new Error('HIZUMIデータが見つかりません。');
        }
        
        // 行列の次元を検証（指定されていない場合は測定点から計算）
        if (this.data.nx === 0 || this.data.ny === 0) {
            // X、Y座標の一意の値を取得
            const uniqueX = [...new Set(this.data.hizumiData.map(d => d.x))];
            const uniqueY = [...new Set(this.data.hizumiData.map(d => d.y))];
            
            this.data.nx = uniqueX.length;
            this.data.ny = uniqueY.length;
        }
        
        // X、Y座標の一意の値を取得し、ソート
        this.data.uniqueX = [...new Set(this.data.hizumiData.map(d => d.x))].sort((a, b) => a - b);
        this.data.uniqueY = [...new Set(this.data.hizumiData.map(d => d.y))].sort((a, b) => a - b);
        
        // 板のサイズを計算（X, Y方向の最大値と最小値の差）
        const minX = Math.min(...this.data.uniqueX);
        const maxX = Math.max(...this.data.uniqueX);
        const minY = Math.min(...this.data.uniqueY);
        const maxY = Math.max(...this.data.uniqueY);
        
        this.data.plateWidth = maxX - minX;
        this.data.plateLength = maxY - minY;
        
        // Z値の統計計算
        const zValues = this.data.hizumiData.map(d => d.z);
        this.data.minZ = Math.min(...zValues);
        this.data.maxZ = Math.max(...zValues);
        this.data.avgZ = zValues.reduce((a, b) => a + b, 0) / zValues.length;
        this.data.zRange = this.data.maxZ - this.data.minZ;
        
        // Z値の平均を0にする補正
        this.data.hizumiData.forEach(point => {
            point.z -= this.data.avgZ;
        });
        
        // 補正後のZ値で統計を再計算
        const correctedZValues = this.data.hizumiData.map(d => d.z);
        this.data.minZ = Math.min(...correctedZValues);
        this.data.maxZ = Math.max(...correctedZValues);
        this.data.avgZ = 0; // 補正後の平均は0
        this.data.zRange = this.data.maxZ - this.data.minZ;
        
        // 標準偏差を計算
        this.data.stdDevZ = Math.sqrt(
            correctedZValues.reduce((sum, z) => sum + Math.pow(z, 2), 0) / correctedZValues.length
        );
        
        // 処理済みフラグを設定
        this.data.processed = true;
    }
    
    /**
     * マトリクスの作成
     * 散在するデータポイントを2次元マトリクスに変換
     */
    createMatrix() {
        const { uniqueX, uniqueY, hizumiData } = this.data;
        
        // マトリクスの初期化
        this.data.matrix = Array(uniqueY.length).fill().map(() => Array(uniqueX.length).fill(null));
        
        // データをマトリクスに配置
        hizumiData.forEach(point => {
            const xIndex = uniqueX.indexOf(point.x);
            const yIndex = uniqueY.indexOf(point.y);
            if (xIndex !== -1 && yIndex !== -1) {
                this.data.matrix[yIndex][xIndex] = point.z;
            }
        });
    }
    
    /**
     * 設定をローカルストレージに保存
     */
    saveSettingsToStorage() {
        try {
            const settings = this.getSettings();
            localStorage.setItem('hizumiAppSettings', JSON.stringify(settings));
            return true;
        } catch (error) {
            console.error('設定の保存に失敗しました:', error);
            return false;
        }
    }
    
    /**
     * ローカルストレージから設定を読み込み
     */
    loadSettingsFromStorage() {
        try {
            const savedSettings = localStorage.getItem('hizumiAppSettings');
            if (savedSettings) {
                const settings = JSON.parse(savedSettings);
                this.applySettings(settings);
                return true;
            }
            return false;
        } catch (error) {
            console.error('設定の読み込みに失敗しました:', error);
            return false;
        }
    }
    
    /**
     * プリセットを読み込み
     */
    loadPresets() {
        try {
            const savedPresets = localStorage.getItem('hizumiAppPresets');
            if (savedPresets) {
                this.data.presets = JSON.parse(savedPresets);
                return true;
            }
            
            // デフォルトプリセットを設定
            this.data.presets = {
                standard: {
                    name: '標準設定',
                    zScale: 100,
                    plateThickness: 0.1,
                    colorScheme: 'blue-red',
                    heatmapMode: 'color',
                    gridDisplay: 'show',
                    axisLabels: 'show',
                    bgColor: 'dark',
                    modelQuality: 'medium',
                    heatmapResolution: 'medium',
                    theme: 'blue'
                },
                presentation: {
                    name: 'プレゼンテーション用',
                    zScale: 200,
                    plateThickness: 0.2,
                    colorScheme: 'rainbow',
                    heatmapMode: 'both',
                    gridDisplay: 'show',
                    axisLabels: 'show',
                    bgColor: 'gradient',
                    modelQuality: 'high',
                    heatmapResolution: 'high',
                    theme: 'blue'
                },
                analysis: {
                    name: '分析優先',
                    zScale: 150,
                    plateThickness: 0.05,
                    colorScheme: 'grayscale',
                    heatmapMode: 'numeric',
                    gridDisplay: 'show',
                    axisLabels: 'show',
                    bgColor: 'light',
                    modelQuality: 'medium',
                    heatmapResolution: 'high',
                    theme: 'blue'
                }
            };
            
            this.savePresets();
            return true;
        } catch (error) {
            console.error('プリセットの読み込みに失敗しました:', error);
            return false;
        }
    }
    
    /**
     * プリセットを保存
     */
    savePresets() {
        try {
            localStorage.setItem('hizumiAppPresets', JSON.stringify(this.data.presets));
            return true;
        } catch (error) {
            console.error('プリセットの保存に失敗しました:', error);
            return false;
        }
    }
    
    /**
     * プリセットを適用
     * @param {string} presetId プリセットID
     * @return {boolean} 適用成功フラグ
     */
    applyPreset(presetId) {
        const preset = this.data.presets[presetId];
        if (!preset) return false;
        
        this.applySettings(preset);
        return true;
    }
    
    /**
     * 新規プリセットを作成
     * @param {string} name プリセット名
     * @return {string} 生成されたプリセットID
     */
    createPreset(name) {
        if (!name) name = '新しいプリセット';
        
        // IDを生成（タイムスタンプとランダム文字列）
        const presetId = 'preset_' + Date.now() + '_' + Math.random().toString(36).substr(2, 5);
        
        // 現在の設定を取得
        const settings = this.getSettings();
        
        // プリセットに名前を追加
        settings.name = name;
        
        // プリセットを保存
        this.data.presets[presetId] = settings;
        this.savePresets();
        
        return presetId;
    }
    
    /**
     * プリセットを削除
     * @param {string} presetId プリセットID
     * @return {boolean} 削除成功フラグ
     */
    deletePreset(presetId) {
        // 標準プリセットは削除不可
        if (['standard', 'presentation', 'analysis'].includes(presetId)) {
            return false;
        }
        
        if (this.data.presets[presetId]) {
            delete this.data.presets[presetId];
            this.savePresets();
            return true;
        }
        
        return false;
    }
    
    /**
     * データをCSV形式でエクスポート
     * @return {string} CSVデータ
     */
    exportCSV() {
        const { hizumiData, nx, ny } = this.data;
        
        // ヘッダー行
        let csv = 'HIZUMI\n';
        csv += `${nx},${ny}\n`;
        
        // データ行
        hizumiData.forEach(point => {
            // 元のZ値を復元（平均値を加算）
            const originalZ = point.z + this.data.avgZ;
            csv += `${point.id},${point.x},${point.y},${originalZ}\n`;
        });
        
        return csv;
    }
    
    /**
     * データをJSON形式でエクスポート
     * @return {string} JSONデータ
     */
    exportJSON() {
        const { hizumiData, nx, ny, plateWidth, plateLength, minZ, maxZ, avgZ, zRange, stdDevZ } = this.data;
        
        // 解析情報を含めてエクスポート
        const exportData = {
            metadata: {
                type: 'HIZUMI',
                nx,
                ny,
                plateWidth,
                plateLength,
                statistics: {
                    minZ,
                    maxZ,
                    avgZ,
                    zRange,
                    stdDevZ
                },
                exportDate: new Date().toISOString()
            },
            points: hizumiData.map(point => ({
                id: point.id,
                x: point.x,
                y: point.y,
                z: point.z + this.data.avgZ // 元のZ値を復元
            }))
        };
        
        return JSON.stringify(exportData, null, 2);
    }
    
    /**
     * サンプルデータを読み込む
     * @param {string} type サンプルデータタイプ
     * @return {boolean} 読み込み成功フラグ
     */
    loadSampleData(type = 'simple') {
        try {
            let content;
            let fileName;
            
            // サンプルデータの選択
            switch (type) {
                case 'simple':
                    content = SAMPLE_CSV_DATA;
                    fileName = 'simple-sample.csv';
                    break;
                case 'detailed':
                    content = DETAILED_SAMPLE_CSV_DATA;
                    fileName = 'detailed-sample.csv';
                    break;
                case 'bowl':
                    content = BOWL_SAMPLE_CSV_DATA;
                    fileName = 'bowl-sample.csv';
                    break;
                case 'wave':
                    content = WAVE_SAMPLE_CSV_DATA;
                    fileName = 'wave-sample.csv';
                    break;
                default:
                    content = SAMPLE_CSV_DATA;
                    fileName = 'sample.csv';
            }
            
            this.data.fileName = fileName;
            
            // データを解析
            return this.parseFileContent(content);
        } catch (error) {
            console.error('サンプルデータ読み込みエラー:', error);
            return false;
        }
    }
}
