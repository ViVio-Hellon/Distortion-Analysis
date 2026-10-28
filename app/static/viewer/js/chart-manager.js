/**
 * 板歪み可視化アプリケーション
 * グラフ管理モジュール
 * 
 * Chart.jsを使用したグラフ描画の処理を担当します
 */

/**
 * チャート管理クラス
 */
class ChartManager {
    /**
     * コンストラクタ
     * @param {DataManager} dataManager データ管理オブジェクト
     */
    constructor(dataManager) {
        this.dataManager = dataManager;
        this.charts = {
            heightDistribution: null,
            xProfile: null,
            yProfile: null,
            warpTrend: null,
            analysisChart: null
        };
        
        // カラーパレット
        this.colors = {
            primary: '#3498db',
            secondary: '#e74c3c',
            tertiary: '#2ecc71',
            quaternary: '#f39c12',
            light: 'rgba(52, 152, 219, 0.7)',
            lightBorder: 'rgba(52, 152, 219, 1)'
        };
        
        // 基本チャートオプション
        this.baseOptions = {
            responsive: true,
            maintainAspectRatio: false,
            animation: {
                duration: 500
            }
        };
    }
    
    /**
     * チャート初期化
     */
    initCharts() {
        this.createHeightDistributionChart();
        this.createProfileCharts();
        this.createWarpTrendChart();
    }
    
    /**
     * 全チャートの更新
     */
    updateAllCharts() {
        this.updateHeightDistributionChart();
        this.updateProfileCharts();
        this.updateWarpTrendChart();
    }
    
    /**
     * 高さ分布チャートの作成
     */
    createHeightDistributionChart() {
        const heightCtx = document.getElementById('height-distribution-chart');
        if (!heightCtx) return;
        
        // 既存のチャートを破棄
        if (this.charts.heightDistribution) {
            this.charts.heightDistribution.destroy();
        }
        
        // データの取得
        const { analysisResults } = this.dataManager.data;
        if (!analysisResults || !analysisResults.heightDistribution) return;
        
        const { heightDistribution, binWidth } = analysisResults;
        const { minZ } = this.dataManager.data;
        
        // ラベルの作成
        const labels = heightDistribution.map((_, index) => {
            const start = (minZ + index * binWidth).toFixed(2);
            const end = (minZ + (index + 1) * binWidth).toFixed(2);
            return `${start}-${end}`;
        });
        
        // チャートのオプション
        const options = {
            ...this.baseOptions,
            plugins: {
                title: {
                    display: true,
                    text: '高さ分布ヒストグラム'
                },
                legend: {
                    display: false
                },
                tooltip: {
                    callbacks: {
                        title: (items) => {
                            return `高さ範囲: ${items[0].label} μm`;
                        },
                        label: (context) => {
                            return `データ点数: ${context.raw}`;
                        }
                    }
                }
            },
            scales: {
                y: {
                    beginAtZero: true,
                    title: {
                        display: true,
                        text: 'データ点数'
                    }
                },
                x: {
                    title: {
                        display: true,
                        text: '高さ (μm)'
                    }
                }
            }
        };
        
        // チャートの作成
        this.charts.heightDistribution = new Chart(heightCtx, {
            type: 'bar',
            data: {
                labels: labels,
                datasets: [{
                    label: '測定点数',
                    data: heightDistribution,
                    backgroundColor: this.colors.light,
                    borderColor: this.colors.lightBorder,
                    borderWidth: 1
                }]
            },
            options: options
        });
    }
    
    /**
     * 高さ分布チャートの更新
     */
    updateHeightDistributionChart() {
        if (!this.charts.heightDistribution) {
            this.createHeightDistributionChart();
            return;
        }
        
        // データの取得
        const { analysisResults } = this.dataManager.data;
        if (!analysisResults || !analysisResults.heightDistribution) return;
        
        const { heightDistribution, binWidth } = analysisResults;
        const { minZ } = this.dataManager.data;
        
        // ラベルの作成
        const labels = heightDistribution.map((_, index) => {
            const start = (minZ + index * binWidth).toFixed(2);
            const end = (minZ + (index + 1) * binWidth).toFixed(2);
            return `${start}-${end}`;
        });
        
        // データの更新
        this.charts.heightDistribution.data.labels = labels;
        this.charts.heightDistribution.data.datasets[0].data = heightDistribution;
        
        // チャートの更新
        this.charts.heightDistribution.update();
    }
    
    /**
     * 断面プロファイルチャートの作成
     */
    createProfileCharts() {
        const xProfileCtx = document.getElementById('x-profile-chart');
        const yProfileCtx = document.getElementById('y-profile-chart');
        if (!xProfileCtx || !yProfileCtx) return;
        
        // 既存のチャートを破棄
        if (this.charts.xProfile) {
            this.charts.xProfile.destroy();
        }
        if (this.charts.yProfile) {
            this.charts.yProfile.destroy();
        }
        
        // データの取得
        const { analysisResults, minZ, maxZ } = this.dataManager.data;
        if (!analysisResults || !analysisResults.xProfile || !analysisResults.yProfile) return;
        
        const { xProfile, yProfile } = analysisResults;
        
        // X軸断面プロファイルチャート
        this.charts.xProfile = new Chart(xProfileCtx, {
            type: 'line',
            data: {
                labels: xProfile.map(p => p.x),
                datasets: [{
                    label: '高さ (μm)',
                    data: xProfile.map(p => p.z),
                    borderColor: this.colors.secondary,
                    backgroundColor: 'rgba(231, 76, 60, 0.1)',
                    borderWidth: 2,
                    fill: true,
                    tension: 0.4
                }]
            },
            options: {
                ...this.baseOptions,
                plugins: {
                    title: {
                        display: true,
                        text: 'X軸断面プロファイル'
                    }
                },
                scales: {
                    y: {
                        min: minZ * 0.95,
                        max: maxZ * 1.05,
                        title: {
                            display: true,
                            text: '高さ (μm)'
                        }
                    },
                    x: {
                        title: {
                            display: true,
                            text: 'X位置 (mm)'
                        }
                    }
                }
            }
        });
        
        // Y軸断面プロファイルチャート
        this.charts.yProfile = new Chart(yProfileCtx, {
            type: 'line',
            data: {
                labels: yProfile.map(p => p.y),
                datasets: [{
                    label: '高さ (μm)',
                    data: yProfile.map(p => p.z),
                    borderColor: this.colors.tertiary,
                    backgroundColor: 'rgba(46, 204, 113, 0.1)',
                    borderWidth: 2,
                    fill: true,
                    tension: 0.4
                }]
            },
            options: {
                ...this.baseOptions,
                plugins: {
                    title: {
                        display: true,
                        text: 'Y軸断面プロファイル'
                    }
                },
                scales: {
                    y: {
                        min: minZ * 0.95,
                        max: maxZ * 1.05,
                        title: {
                            display: true,
                            text: '高さ (μm)'
                        }
                    },
                    x: {
                        title: {
                            display: true,
                            text: 'Y位置 (mm)'
                        }
                    }
                }
            }
        });
    }
    
    /**
     * 断面プロファイルチャートの更新
     */
    updateProfileCharts() {
        // データの取得
        const { analysisResults, minZ, maxZ } = this.dataManager.data;
        if (!analysisResults || !analysisResults.xProfile || !analysisResults.yProfile) return;
        
        const { xProfile, yProfile } = analysisResults;
        
        // X軸断面プロファイルチャートの更新
        if (this.charts.xProfile) {
            this.charts.xProfile.data.labels = xProfile.map(p => p.x);
            this.charts.xProfile.data.datasets[0].data = xProfile.map(p => p.z);
            this.charts.xProfile.options.scales.y.min = minZ * 0.95;
            this.charts.xProfile.options.scales.y.max = maxZ * 1.05;
            this.charts.xProfile.update();
        } else {
            this.createProfileCharts();
            return;
        }
        
        // Y軸断面プロファイルチャートの更新
        if (this.charts.yProfile) {
            this.charts.yProfile.data.labels = yProfile.map(p => p.y);
            this.charts.yProfile.data.datasets[0].data = yProfile.map(p => p.z);
            this.charts.yProfile.options.scales.y.min = minZ * 0.95;
            this.charts.yProfile.options.scales.y.max = maxZ * 1.05;
            this.charts.yProfile.update();
        }
    }
    
    /**
     * 歪み傾向チャートの作成
     */
    createWarpTrendChart() {
        const warpTrendCtx = document.getElementById('warp-trend-chart');
        if (!warpTrendCtx) return;
        
        // 既存のチャートを破棄
        if (this.charts.warpTrend) {
            this.charts.warpTrend.destroy();
        }
        
        // データの取得
        const { matrix, uniqueX, uniqueY, minZ, maxZ } = this.dataManager.data;
        if (!matrix || !uniqueX || !uniqueY) return;
        
        // 簡略化したデータポイントを作成（負荷軽減のため）
        const sampleRate = Math.max(1, Math.floor(uniqueX.length / 10));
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
        
        // 散布図データの作成
        const scatterData = trendData.map(point => ({
            x: point.x,
            y: point.y,
            // 正規化した値をカラーとして使用
            r: 6, // 半径を固定
            // 高さに応じた色（最小=青、最大=赤）
            backgroundColor: getColorForValue((point.z - minZ) / (maxZ - minZ || 1), this.dataManager.data.colorScheme)
        }));
        
        // チャートの作成
        this.charts.warpTrend = new Chart(warpTrendCtx, {
            type: 'bubble',
            data: {
                datasets: [{
                    label: '歪み傾向',
                    data: scatterData,
                    // 個別の点の色は各データポイントで設定
                    borderWidth: 1,
                    borderColor: 'rgba(0, 0, 0, 0.1)'
                }]
            },
            options: {
                ...this.baseOptions,
                plugins: {
                    title: {
                        display: true,
                        text: '歪み傾向 (上から見た図)'
                    },
                    tooltip: {
                        callbacks: {
                            label: (context) => {
                                const index = context.dataIndex;
                                const point = trendData[index];
                                return [
                                    `X: ${point.x} mm`,
                                    `Y: ${point.y} mm`,
                                    `高さ: ${point.z.toFixed(2)} μm`
                                ];
                            }
                        }
                    }
                },
                scales: {
                    x: {
                        title: {
                            display: true,
                            text: 'X位置 (mm)'
                        },
                        min: uniqueX[0],
                        max: uniqueX[uniqueX.length - 1]
                    },
                    y: {
                        title: {
                            display: true,
                            text: 'Y位置 (mm)'
                        },
                        min: uniqueY[0],
                        max: uniqueY[uniqueY.length - 1]
                    }
                }
            }
        });
    }
    
    /**
     * 歪み傾向チャートの更新
     */
    updateWarpTrendChart() {
        if (!this.charts.warpTrend) {
            this.createWarpTrendChart();
            return;
        }
        
        // データの取得
        const { matrix, uniqueX, uniqueY, minZ, maxZ, colorScheme } = this.dataManager.data;
        if (!matrix || !uniqueX || !uniqueY) return;
        
        // 簡略化したデータポイントを作成（負荷軽減のため）
        const sampleRate = Math.max(1, Math.floor(uniqueX.length / 10));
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
        
        // 散布図データの作成
        const scatterData = trendData.map(point => ({
            x: point.x,
            y: point.y,
            r: 6, // 半径を固定
            backgroundColor: getColorForValue((point.z - minZ) / (maxZ - minZ || 1), colorScheme)
        }));
        
        // データの更新
        this.charts.warpTrend.data.datasets[0].data = scatterData;
        
        // スケールの更新
        this.charts.warpTrend.options.scales.x.min = uniqueX[0];
        this.charts.warpTrend.options.scales.x.max = uniqueX[uniqueX.length - 1];
        this.charts.warpTrend.options.scales.y.min = uniqueY[0];
        this.charts.warpTrend.options.scales.y.max = uniqueY[uniqueY.length - 1];
        
        // チャートの更新
        this.charts.warpTrend.update();
    }
    
    /**
     * 分析チャートの作成
     * @param {string} type 分析タイプ
     * @param {object} data 分析データ
     * @param {object} options 追加オプション
     */
    createAnalysisChart(type, data, options = {}) {
        const chartCtx = document.getElementById('analysis-chart');
        if (!chartCtx) return;
        
        // 既存のチャートを破棄
        if (this.charts.analysisChart) {
            this.charts.analysisChart.destroy();
        }
        
        let chartOptions;
        let chartData;
        let chartType;
        
        switch (type) {
            case 'distribution':
                chartType = 'bar';
                chartData = {
                    labels: data.labels,
                    datasets: [
                        {
                            label: '高さ分布',
                            data: data.values,
                            backgroundColor: this.colors.light,
                            borderColor: this.colors.lightBorder,
                            borderWidth: 1
                        }
                    ]
                };
                
                // 正規分布の理論値を追加（オプション）
                if (data.normalDistribution) {
                    chartData.datasets.push({
                        label: '理論正規分布',
                        data: data.normalDistribution,
                        type: 'line',
                        borderColor: this.colors.secondary,
                        borderWidth: 2,
                        fill: false,
                        pointRadius: 0
                    });
                }
                
                chartOptions = {
                    ...this.baseOptions,
                    plugins: {
                        title: {
                            display: true,
                            text: '高さ分布分析'
                        },
                        tooltip: {
                            callbacks: {
                                title: (items) => {
                                    return `高さ範囲: ${items[0].label} μm`;
                                },
                                label: (context) => {
                                    if (context.datasetIndex === 0) {
                                        return `データ点数: ${context.raw}`;
                                    } else {
                                        return `理論値: ${context.raw.toFixed(2)}`;
                                    }
                                }
                            }
                        }
                    },
                    scales: {
                        y: {
                            beginAtZero: true,
                            title: {
                                display: true,
                                text: 'データ点数'
                            }
                        },
                        x: {
                            title: {
                                display: true,
                                text: '高さ (μm)'
                            }
                        }
                    }
                };
                break;
                
            case 'profile':
                chartType = 'line';
                chartData = {
                    labels: data.positions,
                    datasets: [
                        {
                            label: 'X軸断面',
                            data: data.xValues,
                            borderColor: this.colors.secondary,
                            backgroundColor: 'rgba(231, 76, 60, 0.1)',
                            borderWidth: 2,
                            fill: options.fill || false,
                            tension: 0.4
                        }
                    ]
                };
                
                // Y軸データを追加（オプション）
                if (data.yValues) {
                    chartData.datasets.push({
                        label: 'Y軸断面',
                        data: data.yValues,
                        borderColor: this.colors.tertiary,
                        backgroundColor: 'rgba(46, 204, 113, 0.1)',
                        borderWidth: 2,
                        fill: options.fill || false,
                        tension: 0.4
                    });
                }
                
                chartOptions = {
                    ...this.baseOptions,
                    plugins: {
                        title: {
                            display: true,
                            text: '断面プロファイル分析'
                        }
                    },
                    scales: {
                        y: {
                            title: {
                                display: true,
                                text: '高さ (μm)'
                            }
                        },
                        x: {
                            title: {
                                display: true,
                                text: '位置 (mm)'
                            }
                        }
                    }
                };
                break;
                
            case 'trend':
                if (options.trendType === 'surface') {
                    // 3D表面図（Chart.jsでは直接対応していないので、特殊な2Dビューとして実装）
                    chartType = 'scatter';
                    // データはヒートマップ風に表現
                    chartData = {
                        datasets: [
                            {
                                label: '歪み傾向',
                                data: data.points,
                                backgroundColor: data.colors,
                                borderColor: 'rgba(0, 0, 0, 0.1)',
                                borderWidth: 1,
                                pointRadius: data.pointSizes || 6
                            }
                        ]
                    };
                } else {
                    // バブルチャート（デフォルト）または等高線
                    chartType = options.trendType === 'contour' ? 'scatter' : 'bubble';
                    chartData = {
                        datasets: [
                            {
                                label: '歪み傾向',
                                data: data.points,
                                backgroundColor: data.colors,
                                borderColor: 'rgba(0, 0, 0, 0.1)',
                                borderWidth: 1,
                                pointRadius: options.trendType === 'contour' ? 3 : undefined
                            }
                        ]
                    };
                }
                
                chartOptions = {
                    ...this.baseOptions,
                    plugins: {
                        title: {
                            display: true,
                            text: '歪み傾向分析'
                        },
                        tooltip: {
                            callbacks: {
                                label: (context) => {
                                    const point = data.pointsData ? data.pointsData[context.dataIndex] : null;
                                    if (point) {
                                        return [
                                            `X: ${point.x} mm`,
                                            `Y: ${point.y} mm`,
                                            `高さ: ${point.z.toFixed(2)} μm`
                                        ];
                                    }
                                    return `(${context.parsed.x}, ${context.parsed.y})`;
                                }
                            }
                        }
                    },
                    scales: {
                        x: {
                            title: {
                                display: true,
                                text: 'X位置 (mm)'
                            }
                        },
                        y: {
                            title: {
                                display: true,
                                text: 'Y位置 (mm)'
                            }
                        }
                    }
                };
                break;
                
            case 'quality':
                // レーダーチャート
                chartType = 'radar';
                chartData = {
                    labels: data.labels,
                    datasets: [
                        {
                            label: '品質評価',
                            data: data.values,
                            backgroundColor: 'rgba(52, 152, 219, 0.2)',
                            borderColor: this.colors.primary,
                            borderWidth: 2,
                            pointBackgroundColor: this.colors.primary,
                            pointBorderColor: '#fff',
                            pointHoverBackgroundColor: '#fff',
                            pointHoverBorderColor: this.colors.primary
                        }
                    ]
                };
                
                chartOptions = {
                    ...this.baseOptions,
                    plugins: {
                        title: {
                            display: true,
                            text: '品質評価分析'
                        }
                    },
                    scales: {
                        r: {
                            angleLines: {
                                display: true
                            },
                            suggestedMin: 0,
                            suggestedMax: 100
                        }
                    }
                };
                break;
                
            default:
                return; // 未対応の分析タイプ
        }
        
        // カスタムオプションをマージ
        if (options.chartOptions) {
            chartOptions = {
                ...chartOptions,
                ...options.chartOptions
            };
        }
        
        // チャートの作成
        this.charts.analysisChart = new Chart(chartCtx, {
            type: chartType,
            data: chartData,
            options: chartOptions
        });
        
        return this.charts.analysisChart;
    }
    
    /**
     * チャートのクリーンアップ
     */
    dispose() {
        // すべてのチャートを破棄
        Object.values(this.charts).forEach(chart => {
            if (chart) {
                chart.destroy();
            }
        });
        
        // プロパティをクリア
        this.charts = {};
    }
}
