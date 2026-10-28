/**
 * 板歪み可視化アプリケーション
 * ユーティリティ関数モジュール
 */

/**
 * ファイルサイズのフォーマット
 * @param {number} bytes バイト数
 * @return {string} フォーマットされたサイズ文字列
 */
function formatFileSize(bytes) {
    if (bytes === 0) return '0 Bytes';
    
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
}

/**
 * 数値の丸め込み
 * @param {number} value 値
 * @param {number} decimals 小数点以下の桁数
 * @return {number} 丸められた値
 */
function roundTo(value, decimals = 2) {
    return Number(Math.round(value + 'e' + decimals) + 'e-' + decimals);
}

/**
 * 値を指定範囲内に収める
 * @param {number} value 値
 * @param {number} min 最小値
 * @param {number} max 最大値
 * @return {number} 範囲内に収められた値
 */
function clamp(value, min, max) {
    return Math.min(Math.max(value, min), max);
}

/**
 * 値を0～1の範囲に正規化
 * @param {number} value 値
 * @param {number} min 最小値
 * @param {number} max 最大値
 * @return {number} 正規化された値
 */
function normalize(value, min, max) {
    return (value - min) / (max - min || 1);
}

/**
 * 値のマッピング (範囲変換)
 * @param {number} value 値
 * @param {number} inMin 入力の最小値
 * @param {number} inMax 入力の最大値
 * @param {number} outMin 出力の最小値
 * @param {number} outMax 出力の最大値
 * @return {number} マッピングされた値
 */
function mapRange(value, inMin, inMax, outMin, outMax) {
    return ((value - inMin) * (outMax - outMin)) / (inMax - inMin) + outMin;
}

/**
 * 色相から RGB色を生成
 * @param {number} h 色相 (0～1)
 * @return {object} RGB色オブジェクト {r, g, b}
 */
function hueToRgb(h) {
    let r, g, b;
    
    const i = Math.floor(h * 6);
    const f = h * 6 - i;
    const q = 1 - f;
    
    switch (i % 6) {
        case 0: r = 1; g = f; b = 0; break;
        case 1: r = q; g = 1; b = 0; break;
        case 2: r = 0; g = 1; b = f; break;
        case 3: r = 0; g = q; b = 1; break;
        case 4: r = f; g = 0; b = 1; break;
        case 5: r = 1; g = 0; b = q; break;
    }
    
    return { r, g, b };
}

/**
 * カラースキームに応じた色を取得
 * @param {number} value 0～1の値
 * @param {string} colorScheme カラースキーム名
 * @return {string} CSSの色表現
 */
function getColorForValue(value, colorScheme) {
    // 0～1の範囲にクランプ
    value = clamp(value, 0, 1);
    
    let r, g, b;
    
    switch (colorScheme) {
        case 'blue-red':
            // 青(0)→赤(1)のグラデーション
            r = Math.round(mapRange(value, 0, 1, 30, 255));
            g = Math.round(mapRange(value, 0, 1, 144, 30));
            b = Math.round(mapRange(value, 0, 1, 255, 30));
            break;
            
        case 'green-red':
            // 緑(0)→赤(1)のグラデーション
            r = Math.round(mapRange(value, 0, 1, 30, 255));
            g = Math.round(mapRange(value, 0, 1, 200, 30));
            b = Math.round(mapRange(value, 0, 1, 30, 30));
            break;
            
        case 'rainbow':
            // 虹色のグラデーション (青→シアン→緑→黄→赤)
            const { r: hueR, g: hueG, b: hueB } = hueToRgb(0.7 - value * 0.7);
            r = Math.round(hueR * 255);
            g = Math.round(hueG * 255);
            b = Math.round(hueB * 255);
            break;
            
        case 'grayscale':
            // グレースケール
            r = g = b = Math.round(value * 200 + 55);
            break;
            
        default:
            // デフォルトは青→赤
            r = Math.round(mapRange(value, 0, 1, 30, 255));
            g = Math.round(mapRange(value, 0, 1, 144, 30));
            b = Math.round(mapRange(value, 0, 1, 255, 30));
    }
    
    return `rgb(${r}, ${g}, ${b})`;
}

/**
 * Three.js用の色オブジェクトを生成
 * @param {number} value 0～1の値
 * @param {string} colorScheme カラースキーム名
 * @param {number} brightness 明るさ係数 (0～1)
 * @return {object} RGB色オブジェクト {r, g, b}
 */
function getColorForThree(value, colorScheme, brightness = 1.0) {
    // 0～1の範囲にクランプ
    value = clamp(value, 0, 1);
    
    let r, g, b;
    
    switch (colorScheme) {
        case 'blue-red':
            // 青(0)→赤(1)のグラデーション
            r = mapRange(value, 0, 1, 0.12, 1.0);
            g = mapRange(value, 0, 1, 0.56, 0.12);
            b = mapRange(value, 0, 1, 1.0, 0.12);
            break;
            
        case 'green-red':
            // 緑(0)→赤(1)のグラデーション
            r = mapRange(value, 0, 1, 0.12, 1.0);
            g = mapRange(value, 0, 1, 0.8, 0.12);
            b = mapRange(value, 0, 1, 0.12, 0.12);
            break;
            
        case 'rainbow':
            // 虹色のグラデーション (青→シアン→緑→黄→赤)
            const { r: hueR, g: hueG, b: hueB } = hueToRgb(0.7 - value * 0.7);
            r = hueR;
            g = hueG;
            b = hueB;
            break;
            
        case 'grayscale':
            // グレースケール
            r = g = b = value * 0.8 + 0.2;
            break;
            
        default:
            // デフォルトは青→赤
            r = mapRange(value, 0, 1, 0.12, 1.0);
            g = mapRange(value, 0, 1, 0.56, 0.12);
            b = mapRange(value, 0, 1, 1.0, 0.12);
    }
    
    // 明るさ調整
    r *= brightness;
    g *= brightness;
    b *= brightness;
    
    return { r, g, b };
}

/**
 * カラースキームに応じたCSSグラデーション文字列を生成
 * @param {string} colorScheme カラースキーム名
 * @return {string} CSSのグラデーション表現
 */
function getGradientForColorScheme(colorScheme) {
    switch (colorScheme) {
        case 'blue-red':
            return 'linear-gradient(to right, #1e88e5, #64b5f6, #ffb74d, #ff5722)';
        case 'green-red':
            return 'linear-gradient(to right, #43a047, #8bc34a, #ffb74d, #ff5722)';
        case 'rainbow':
            return 'linear-gradient(to right, #1e88e5, #00bcd4, #4caf50, #ffeb3b, #ff5722)';
        case 'grayscale':
            return 'linear-gradient(to right, #424242, #616161, #9e9e9e, #e0e0e0)';
        default:
            return 'linear-gradient(to right, #1e88e5, #64b5f6, #ffb74d, #ff5722)';
    }
}

/**
 * 色の明度を計算（ツールチップ表示用）
 * @param {number} value 0～1の値
 * @return {number} 明度 (0～1)
 */
function getBrightness(value) {
    // 単純な実装: 値が0.5以上なら暗い色、それ以下なら明るい色と仮定
    return 1 - value;
}

/**
 * UIアラートの表示
 * @param {string} message メッセージ
 * @param {string} type アラートタイプ ('success', 'danger', 'warning', 'info')
 * @param {number} duration 表示時間（ミリ秒）
 */
function showAlert(message, type, duration = 3000) {
    const alertBox = document.getElementById('alert-box');
    const alertMessage = document.getElementById('alert-message');
    
    // アイコン設定
    let icon = '';
    switch (type) {
        case 'success':
            icon = '<i class="fas fa-check-circle"></i>';
            break;
        case 'danger':
            icon = '<i class="fas fa-exclamation-circle"></i>';
            break;
        case 'warning':
            icon = '<i class="fas fa-exclamation-triangle"></i>';
            break;
        case 'info':
        default:
            icon = '<i class="fas fa-info-circle"></i>';
            type = 'info'; // デフォルトはinfo
    }
    
    // クラス設定
    alertBox.className = 'alert alert-' + type;
    alertBox.innerHTML = icon + ' <span>' + message + '</span>';
    
    // 表示
    alertBox.style.display = 'flex';
    
    // 一定時間後に非表示
    setTimeout(() => {
        alertBox.style.opacity = '0';
        setTimeout(() => {
            alertBox.style.display = 'none';
            alertBox.style.opacity = '1';
        }, 300);
    }, duration);
}

/**
 * ファイルをダウンロード
 * @param {string} content ファイル内容
 * @param {string} fileName ファイル名
 * @param {string} mimeType MIMEタイプ
 */
function downloadFile(content, fileName, mimeType) {
    const blob = new Blob([content], { type: mimeType });
    const url = URL.createObjectURL(blob);
    
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    a.click();
    
    setTimeout(() => {
        URL.revokeObjectURL(url);
    }, 100);
}

/**
 * Canvasを画像としてダウンロード
 * @param {HTMLCanvasElement} canvas Canvasエレメント
 * @param {string} fileName ファイル名
 */
function downloadCanvasAsImage(canvas, fileName) {
    const url = canvas.toDataURL('image/png');
    
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    a.click();
}

/**
 * 平均値を計算
 * @param {Array<number>} values 数値配列
 * @return {number} 平均値
 */
function calculateMean(values) {
    return values.reduce((sum, val) => sum + val, 0) / values.length;
}

/**
 * 標準偏差を計算
 * @param {Array<number>} values 数値配列
 * @param {number} mean 平均値
 * @return {number} 標準偏差
 */
function calculateStdDev(values, mean) {
    const squareDiffs = values.map(value => {
        const diff = value - mean;
        return diff * diff;
    });
    
    const avgSquareDiff = calculateMean(squareDiffs);
    return Math.sqrt(avgSquareDiff);
}

/**
 * 配列の最小値、最大値、合計、平均、標準偏差を計算
 * @param {Array<number>} values 数値配列
 * @return {object} 統計情報
 */
function calculateStats(values) {
    const filteredValues = values.filter(v => v !== null && !isNaN(v));
    
    if (filteredValues.length === 0) {
        return {
            min: 0,
            max: 0,
            sum: 0,
            mean: 0,
            stdDev: 0,
            range: 0,
            count: 0
        };
    }
    
    const min = Math.min(...filteredValues);
    const max = Math.max(...filteredValues);
    const sum = filteredValues.reduce((a, b) => a + b, 0);
    const mean = sum / filteredValues.length;
    const stdDev = calculateStdDev(filteredValues, mean);
    
    return {
        min,
        max,
        sum,
        mean,
        stdDev,
        range: max - min,
        count: filteredValues.length
    };
}
