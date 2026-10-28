/**
 * 板歪み可視化アプリケーション
 * 分析エンジンモジュール
 * 
 * データ分析アルゴリズムを提供します
 */

/**
 * 分析エンジンクラス
 */
class AnalysisEngine {
    /**
     * コンストラクタ
     * @param {DataManager} dataManager データ管理オブジェクト
     */
    constructor(dataManager) {
        this.dataManager = dataManager;
    }
    
    /**
     * 分析データの計算
     * 基本的な統計情報および分析データを生成
     */
    calculateAnalysisData() {
        const { matrix, uniqueX, uniqueY, minZ, maxZ, avgZ } = this.dataManager.data;
        
        // 高さ分布のヒストグラムデータを作成
        const zValues = this.dataManager.data.hizumiData.map(d => d.z);
        const binCount = 10; // ヒストグラムのビン数
        const binWidth = (maxZ - minZ) / binCount;
        const heightDistribution = Array(binCount).fill(0);
        
        zValues.forEach(z => {
            const binIndex = Math.min(Math.floor((z - minZ) / binWidth), binCount - 1);
            heightDistribution[binIndex]++;
        });
        
        // X軸断面プロファイル（Y方向の中央値を使用）
        const midYIndex = Math.floor(uniqueY.length / 2);
        const xProfile = matrix[midYIndex].map((z, index) => ({
            x: uniqueX[index],
            z: z !== null ? z : avgZ
        }));
        
        // Y軸断面プロファイル（X方向の中央値を使用）
        const midXIndex = Math.floor(uniqueX.length / 2);
        const yProfile = matrix.map((row, index) => ({
            y: uniqueY[index],
            z: row[midXIndex] !== null ? row[midXIndex] : avgZ
        }));
        
        // 歪み係数の計算（Z値の勾配から）
        let totalGradient = 0;
        let gradientCount = 0;
        
        for (let y = 0; y < matrix.length - 1; y++) {
            for (let x = 0; x < matrix[y].length - 1; x++) {
                if (matrix[y][x] !== null && matrix[y+1][x] !== null) {
                    const yGradient = Math.abs(matrix[y+1][x] - matrix[y][x]);
                    totalGradient += yGradient;
                    gradientCount++;
                }
                
                if (matrix[y][x] !== null && matrix[y][x+1] !== null) {
                    const xGradient = Math.abs(matrix[y][x+1] - matrix[y][x]);
                    totalGradient += xGradient;
                    gradientCount++;
                }
            }
        }
        
        const avgGradient = gradientCount > 0 ? totalGradient / gradientCount : 0;
        const warpCoefficient = avgGradient.toFixed(4);
        
        // 平坦度評価（最大-最小をベースに0-100のスコアに）
        const flatnessRange = maxZ - minZ;
        const idealFlatness = 0; // 理想的には差がゼロ
        const worstExpectedFlatness = 10; // 最悪の期待値（経験的な値）
        const flatnessScore = Math.max(0, 100 - (flatnessRange / worstExpectedFlatness * 100));
        
        // 品質評価（平坦度と標準偏差から総合的な評価）
        const qualityScore = (flatnessScore * 0.7 + (100 - (this.dataManager.data.stdDevZ / (maxZ - minZ) * 100)) * 0.3).toFixed(1);
        
        // 分析結果をデータに保存
        this.dataManager.data.analysisResults = {
            heightDistribution,
            binWidth,
            xProfile,
            yProfile,
            warpCoefficient,
            flatnessScore: flatnessScore.toFixed(1),
            qualityScore
        };
        
        return this.dataManager.data.analysisResults;
    }
    
    /**
     * 高さ分布分析を実行
     * @param {object} options 分析オプション
     * @return {object} 分析結果
     */
    runDistributionAnalysis(options = {}) {
        const { binCount = 10 } = options;
        const { minZ, maxZ } = this.dataManager.data;
        
        // Z値を抽出
        const zValues = this.dataManager.data.hizumiData.map(d => d.z);
        
        // ビン幅を計算
        const binWidth = (maxZ - minZ) / binCount;
        
        // ヒストグラムデータを作成
        const histogramData = Array(binCount).fill(0);
        
        zValues.forEach(z => {
            const binIndex = Math.min(Math.floor((z - minZ) / binWidth), binCount - 1);
            histogramData[binIndex]++;
        });
        
        // ラベルを作成
        const labels = histogramData.map((_, index) => {
            const start = (minZ + index * binWidth).toFixed(2);
            const end = (minZ + (index + 1) * binWidth).toFixed(2);
            return `${start}-${end}`;
        });
        
        // 正規分布の理論値（簡易版）
        const normalDistribution = [];
        const mean = this.dataManager.data.avgZ;
        const stdDev = this.dataManager.data.stdDevZ;
        
        for (let i = 0; i < binCount; i++) {
            const x = minZ + (i + 0.5) * binWidth;
            const exponent = -Math.pow(x - mean, 2) / (2 * Math.pow(stdDev, 2));
            const value = (zValues.length * binWidth) * (1 / (stdDev * Math.sqrt(2 * Math.PI))) * Math.exp(exponent);
            normalDistribution.push(value);
        }
        
        // 分布の統計情報
        const stats = calculateStats(zValues);
        
        // 分析結果の作成
        const result = {
            // チャート用データ
            labels,
            values: histogramData,
            normalDistribution,
            
            // 統計情報
            stats,
            
            // メタデータ
            binWidth,
            binCount
        };
        
        return result;
    }
    
    /**
     * 断面プロファイル分析を実行
     * @param {object} options 分析オプション
     * @return {object} 分析結果
     */
    runProfileAnalysis(options = {}) {
        const { 
            profilePosition = 'middle',
            positionPercent = 50
        } = options;
        
        const { matrix, uniqueX, uniqueY, minZ, maxZ } = this.dataManager.data;
        
        let xIndex, yIndex;
        let xPositions, yPositions, xValues, yValues;
        let xProfile, yProfile;
        
        // プロファイル位置の決定
        switch (profilePosition) {
            case 'min':
                // 最小高さの位置を検索
                let minIndex = { x: 0, y: 0 };
                let minValue = Infinity;
                
                for (let y = 0; y < matrix.length; y++) {
                    for (let x = 0; x < matrix[y].length; x++) {
                        if (matrix[y][x] !== null && matrix[y][x] < minValue) {
                            minValue = matrix[y][x];
                            minIndex = { x, y };
                        }
                    }
                }
                
                xIndex = minIndex.x;
                yIndex = minIndex.y;
                break;
                
            case 'max':
                // 最大高さの位置を検索
                let maxIndex = { x: 0, y: 0 };
                let maxValue = -Infinity;
                
                for (let y = 0; y < matrix.length; y++) {
                    for (let x = 0; x < matrix[y].length; x++) {
                        if (matrix[y][x] !== null && matrix[y][x] > maxValue) {
                            maxValue = matrix[y][x];
                            maxIndex = { x, y };
                        }
                    }
                }
                
                xIndex = maxIndex.x;
                yIndex = maxIndex.y;
                break;
                
            case 'custom':
                // パーセントから位置を計算
                xIndex = Math.floor(uniqueX.length * positionPercent / 100);
                yIndex = Math.floor(uniqueY.length * positionPercent / 100);
                break;
                
            case 'middle':
            default:
                // 中央位置（デフォルト）
                xIndex = Math.floor(uniqueX.length / 2);
                yIndex = Math.floor(uniqueY.length / 2);
        }
        
        // 範囲内に収める
        xIndex = Math.max(0, Math.min(xIndex, uniqueX.length - 1));
        yIndex = Math.max(0, Math.min(yIndex, uniqueY.length - 1));
        
        // X軸方向のプロファイル（特定のY位置）
        xProfile = matrix[yIndex].map((z, index) => ({
            x: uniqueX[index],
            z: z !== null ? z : 0
        }));
        
        // Y軸方向のプロファイル（特定のX位置）
        yProfile = matrix.map((row, index) => ({
            y: uniqueY[index],
            z: row[xIndex] !== null ? row[xIndex] : 0
        }));
        
        // グラフ表示用のデータ
        xPositions = xProfile.map(p => p.x);
        yPositions = yProfile.map(p => p.y);
        xValues = xProfile.map(p => p.z);
        yValues = yProfile.map(p => p.z);
        
        // 傾斜の計算
        let xSlope = 0;
        let ySlope = 0;
        
        if (xProfile.length > 1) {
            const xFirst = xProfile[0];
            const xLast = xProfile[xProfile.length - 1];
            xSlope = (xLast.z - xFirst.z) / (xLast.x - xFirst.x);
        }
        
        if (yProfile.length > 1) {
            const yFirst = yProfile[0];
            const yLast = yProfile[yProfile.length - 1];
            ySlope = (yLast.z - yFirst.z) / (yLast.y - yFirst.y);
        }
        
        // 分析結果の作成
        const result = {
            // チャート用データ
            positions: [...xPositions, ...yPositions],
            xValues,
            yValues,
            
            // プロファイル情報
            xProfile,
            yProfile,
            xIndex,
            yIndex,
            xPosition: uniqueX[xIndex],
            yPosition: uniqueY[yIndex],
            
            // 傾斜情報
            xSlope: xSlope.toFixed(6),
            ySlope: ySlope.toFixed(6),
            absXSlope: Math.abs(xSlope).toFixed(6),
            absYSlope: Math.abs(ySlope).toFixed(6),
            
            // 統計情報
            xStats: calculateStats(xValues),
            yStats: calculateStats(yValues)
        };
        
        return result;
    }
    
    /**
     * 歪み傾向分析を実行
     * @param {object} options 分析オプション
     * @return {object} 分析結果
     */
    runTrendAnalysis(options = {}) {
        const { 
            trendType = 'bubble', 
            sampling = 'medium' 
        } = options;
        
        const { matrix, uniqueX, uniqueY, minZ, maxZ, colorScheme } = this.dataManager.data;
        
        // サンプリングレートの決定
        let sampleRate;
        switch (sampling) {
            case 'low':
                sampleRate = Math.max(1, Math.floor(uniqueX.length / 5));
                break;
            case 'high':
                sampleRate = 1;
                break;
            case 'medium':
            default:
                sampleRate = Math.max(1, Math.floor(uniqueX.length / 10));
        }
        
        // データポイントの作成
        const trendData = [];
        
        for (let y = 0; y < matrix.length; y += sampleRate) {
            for (let x = 0; x < matrix[y].length; x += sampleRate) {
                if (matrix[y][x] !== null) {
                    trendData.push({
                        x: uniqueX[x],
                        y: uniqueY[y],
                        z: matrix[y][x]
                    });
                }
            }
        }
        
        // 表示タイプに応じたデータの加工
        let chartPoints = [];
        let chartColors = [];
        let pointSizes;
        
        switch (trendType) {
            case 'contour':
                // 等高線表示用のデータ（高さごとに色分け）
                const contourLevels = 8; // 等高線のレベル数
                const zStep = (maxZ - minZ) / contourLevels;
                
                // 点のサイズを固定
                pointSizes = 4;
                
                // 等高線としてのポイント
                for (const point of trendData) {
                    const zLevel = Math.floor((point.z - minZ) / zStep);
                    const normalizedValue = zLevel / contourLevels;
                    
                    chartPoints.push({
                        x: point.x,
                        y: point.y
                    });
                    
                    chartColors.push(getColorForValue(normalizedValue, colorScheme));
                }
                break;
                
            case 'surface':
                // 3D表面図風の表示（Z値をポイントサイズで表現）
                const maxPointSize = 12;
                const minPointSize = 2;
                pointSizes = [];
                
                for (const point of trendData) {
                    const normalizedZ = (point.z - minZ) / (maxZ - minZ);
                    const pointSize = minPointSize + normalizedZ * (maxPointSize - minPointSize);
                    
                    chartPoints.push({
                        x: point.x,
                        y: point.y
                    });
                    chartColors.push(getColorForValue(normalizedZ, colorScheme));
                    pointSizes.push(pointSize);
                }
                break;
                
            case 'bubble':
            default:
                // バブルチャート（Z値をバブルサイズで表現）
                const maxBubbleSize = 8;
                const minBubbleSize = 4;
                
                for (const point of trendData) {
                    const normalizedZ = (point.z - minZ) / (maxZ - minZ);
                    const bubbleSize = minBubbleSize + normalizedZ * (maxBubbleSize - minBubbleSize);
                    
                    chartPoints.push({
                        x: point.x,
                        y: point.y,
                        r: bubbleSize
                    });
                    chartColors.push(getColorForValue(normalizedZ, colorScheme));
                }
        }
        
        // 分析結果の作成
        const result = {
            // チャート用データ
            points: chartPoints,
            colors: chartColors,
            pointSizes,
            pointsData: trendData,
            
            // メタデータ
            trendType,
            sampleRate,
            
            // 統計情報
            stats: {
                pointCount: trendData.length,
                xRange: [uniqueX[0], uniqueX[uniqueX.length - 1]],
                yRange: [uniqueY[0], uniqueY[uniqueY.length - 1]],
                zRange: [minZ, maxZ]
            }
        };
        
        return result;
    }
    
    /**
     * 品質評価分析を実行
     * @param {object} options 分析オプション
     * @return {object} 分析結果
     */
    runQualityAnalysis(options = {}) {
        const { qualityCriteria = 'balanced' } = options;
        const { zRange, stdDevZ, minZ, maxZ } = this.dataManager.data;
        const { warpCoefficient } = this.dataManager.data.analysisResults;
        
        // 平坦度評価（最大-最小をベースに0-100のスコアに）
        const flatnessRange = maxZ - minZ;
        const worstExpectedFlatness = 10; // 最悪の期待値（経験的な値）
        const flatnessScore = Math.max(0, 100 - (flatnessRange / worstExpectedFlatness * 100));
        
        // 勾配評価（平均勾配をベースに0-100のスコアに）
        const gradientValue = parseFloat(warpCoefficient);
        const worstExpectedGradient = 0.2; // 最悪の期待値（経験的な値）
        const gradientScore = Math.max(0, 100 - (gradientValue / worstExpectedGradient * 100));
        
        // バラツキ評価（標準偏差をベースに0-100のスコアに）
        const varianceValue = stdDevZ;
        const worstExpectedVariance = 2; // 最悪の期待値（経験的な値）
        const varianceScore = Math.max(0, 100 - (varianceValue / worstExpectedVariance * 100));
        
        // 総合評価（加重平均）
        let weights;
        switch (qualityCriteria) {
            case 'flatness':
                weights = { flatness: 0.7, gradient: 0.15, variance: 0.15 };
                break;
            case 'gradient':
                weights = { flatness: 0.15, gradient: 0.7, variance: 0.15 };
                break;
            case 'variance':
                weights = { flatness: 0.15, gradient: 0.15, variance: 0.7 };
                break;
            case 'balanced':
            default:
                weights = { flatness: 0.33, gradient: 0.33, variance: 0.34 };
        }
        
        const overallScore = 
            flatnessScore * weights.flatness + 
            gradientScore * weights.gradient + 
            varianceScore * weights.variance;
        
        // 品質グレードの決定
        let qualityGrade;
        if (overallScore >= 90) {
            qualityGrade = 'S';
        } else if (overallScore >= 80) {
            qualityGrade = 'A';
        } else if (overallScore >= 70) {
            qualityGrade = 'B';
        } else if (overallScore >= 60) {
            qualityGrade = 'C';
        } else if (overallScore >= 50) {
            qualityGrade = 'D';
        } else {
            qualityGrade = 'E';
        }
        
        // レーダーチャート用のデータ
        const labels = ['平坦度', '勾配均一性', 'バラツキ', '全体品質', '使用適性'];
        
        // 使用適性スコアの計算（総合スコアに基づく）
        const usabilityScore = Math.min(100, overallScore * 1.1); // 少し優遇
        
        const values = [
            roundTo(flatnessScore),
            roundTo(gradientScore),
            roundTo(varianceScore),
            roundTo(overallScore),
            roundTo(usabilityScore)
        ];
        
        // 分析結果の作成
        const result = {
            // チャート用データ
            labels,
            values,
            
            // スコア詳細
            scores: {
                flatness: roundTo(flatnessScore),
                gradient: roundTo(gradientScore),
                variance: roundTo(varianceScore),
                overall: roundTo(overallScore),
                usability: roundTo(usabilityScore)
            },
            
            // 評価結果
            grade: qualityGrade,
            
            // 基準情報
            criteria: qualityCriteria,
            weights
        };
        
        return result;
    }
}
