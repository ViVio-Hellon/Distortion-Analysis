/**
 * 板歪み可視化アプリケーション
 * Three.js 3D可視化モジュール
 * 
 * Three.jsを使用した3D表示の処理を担当します
 */

/**
 * Three.js可視化クラス
 */
class ThreeVisualizer {
    /**
     * コンストラクタ
     * @param {DataManager} dataManager データ管理オブジェクト
     */
    constructor(dataManager) {
        this.dataManager = dataManager;
        this.three = {
            scene: null,
            renderer: null,
            camera: null,
            controls: null,
            plate: null,
            grid: null,
            axes: null,
            axisLabels: [],
            wireframe: false
        };
        
        this.container = document.getElementById('three-container');
        this.animating = false;
        
        this.init();
    }
    
    /**
     * Three.jsの初期化
     */
    init() {
        // レンダラーの設定
        this.three.renderer = new THREE.WebGLRenderer({ antialias: true });
        this.three.renderer.setPixelRatio(window.devicePixelRatio);
        this.three.renderer.setSize(this.container.clientWidth, this.container.clientHeight);
        this.three.renderer.setClearColor(0x2a3b4c);
        this.container.appendChild(this.three.renderer.domElement);
        
        // シーンの作成
        this.three.scene = new THREE.Scene();
        
        // カメラの設定 - X-Y平面を斜め上から見下ろす
        this.three.camera = new THREE.PerspectiveCamera(
            45,
            this.container.clientWidth / this.container.clientHeight,
            0.1,
            10000
        );
        
        this.three.camera.up.set(0, 0, 1);
        this.three.camera.position.set(-500, -500, 500); // X-Y平面を斜めから見る位置
        this.three.camera.lookAt(0, 0, 0);
        
        // コントロールの設定
        this.three.controls = new THREE.OrbitControls(this.three.camera, this.three.renderer.domElement);
        this.three.controls.enableDamping = true;
        this.three.controls.dampingFactor = 0.2;
        this.three.controls.screenSpacePanning = true;
        this.three.controls.minDistance = 100;
        this.three.controls.maxDistance = 2000;
        this.three.controls.zoomSpeed = 0.5;
        
        // 光源の追加
        this.addLights();
        
        // X-Y平面のグリッドヘルパー（Z=0の平面）
        this.three.grid = new THREE.GridHelper(1000, 20, 0x666666, 0x444444);
        this.three.grid.rotation.x = Math.PI / 2; // X-Y平面に回転
        this.three.scene.add(this.three.grid);
        
        // 座標軸の追加
        this.three.axes = new THREE.AxesHelper(200);
        this.three.scene.add(this.three.axes);
        
        // 座標軸のラベルを追加
        this.addAxisLabels();
        
        // デフォルトの平らな板を作成
        this.createDefaultPlate();
        
        // アニメーションループの開始
        this.startAnimation();
    }
    
    /**
     * 光源の追加
     */
    addLights() {
        // 環境光
        const ambientLight = new THREE.AmbientLight(0xffffff, 0.5);
        this.three.scene.add(ambientLight);
        
        // 平行光源1（主光源）
        const directionalLight1 = new THREE.DirectionalLight(0xffffff, 0.8);
        directionalLight1.position.set(1, 1, 1);
        this.three.scene.add(directionalLight1);
        
        // 平行光源2（補助光源）
        const directionalLight2 = new THREE.DirectionalLight(0xffffff, 0.5);
        directionalLight2.position.set(-1, 0.5, -1);
        this.three.scene.add(directionalLight2);
    }
    
    /**
     * 座標軸ラベルの追加
     */
    addAxisLabels() {
        // 既存のラベルを削除
        this.three.axisLabels.forEach(label => {
            this.three.scene.remove(label);
        });
        this.three.axisLabels = [];
        
        // ラベル作成のヘルパー関数
        const createLabel = (text, position, color) => {
            const canvas = document.createElement('canvas');
            canvas.width = 64;
            canvas.height = 32;
            const ctx = canvas.getContext('2d');
            ctx.fillStyle = color;
            ctx.font = 'bold 28px Arial';
            ctx.textAlign = 'center';
            ctx.textBaseline = 'middle';
            ctx.fillText(text, canvas.width / 2, canvas.height / 2);
            
            const texture = new THREE.CanvasTexture(canvas);
            const material = new THREE.SpriteMaterial({ map: texture, transparent: true });
            const sprite = new THREE.Sprite(material);
            sprite.position.copy(position);
            sprite.scale.set(50, 25, 1);
            this.three.scene.add(sprite);
            
            return sprite;
        };
        
        // X軸ラベル (赤)
        const xLabel = createLabel('X', new THREE.Vector3(250, 0, 0), '#ff4444');
        this.three.axisLabels.push(xLabel);
        
        // Y軸ラベル (緑)
        const yLabel = createLabel('Y', new THREE.Vector3(0, 250, 0), '#44ff44');
        this.three.axisLabels.push(yLabel);
        
        // Z軸ラベル (青)
        const zLabel = createLabel('Z', new THREE.Vector3(0, 0, 250), '#4444ff');
        this.three.axisLabels.push(zLabel);
    }
    
    /**
     * デフォルトの平らな板を作成
     */
    createDefaultPlate() {
        // 既存のプレートを削除
        if (this.three.plate) {
            this.three.scene.remove(this.three.plate);
            this.three.plate.geometry.dispose();
            this.three.plate.material.dispose();
        }
        
        // データマネージャーからパラメータを取得
        const data = this.dataManager.data;
        
        // デフォルト値を設定
        const width = data.plateWidth || 400;
        const length = data.plateLength || 400;
        const thickness = data.plateThickness || 0.1;
        
        // ジオメトリの作成（平らな板）
        const geometry = new THREE.BoxGeometry(width, length, thickness);
        
        // マテリアルの作成
        const material = new THREE.MeshPhongMaterial({
            color: 0x4a90e2,
            side: THREE.DoubleSide,
            transparent: true,
            opacity: 0.9,
            flatShading: false
        });
        
        // メッシュの作成
        this.three.plate = new THREE.Mesh(geometry, material);
        
        // 板の位置調整（中心が原点）
        this.three.plate.position.set(0, 0, thickness / 2);
        
        // メッシュをシーンに追加
        this.three.scene.add(this.three.plate);
    }
    
    /**
     * アニメーションループを開始
     */
    startAnimation() {
        if (!this.animating) {
            this.animating = true;
            this.animate();
        }
    }
    
    /**
     * アニメーションループ
     */
    animate() {
        if (!this.animating) return;
        
        requestAnimationFrame(() => this.animate());
        
        if (this.three.controls) {
            this.three.controls.update();
        }
        
        if (this.three.renderer && this.three.scene && this.three.camera) {
            this.three.renderer.render(this.three.scene, this.three.camera);
        }
    }
    
    /**
     * アニメーションループを停止
     */
    stopAnimation() {
        this.animating = false;
    }
    
    /**
     * ウィンドウリサイズ時の処理
     */
    handleResize() {
        if (!this.container || !this.three.camera || !this.three.renderer) return;
        
        const width = this.container.clientWidth;
        const height = this.container.clientHeight;
        
        this.three.camera.aspect = width / height;
        this.three.camera.updateProjectionMatrix();
        
        this.three.renderer.setSize(width, height);
    }
    
    /**
     * 板の3Dモデルを更新
     */
    updatePlate() {
        // 既存のプレートを削除
        if (this.three.plate) {
            this.three.scene.remove(this.three.plate);
            this.three.plate.geometry.dispose();
            this.three.plate.material.dispose();
        }
        
        // データマネージャーからデータを取得
        const { 
            matrix, uniqueX, uniqueY, minZ, maxZ, zScale, 
            plateThickness, modelQuality, colorScheme
        } = this.dataManager.data;
        
        // モデル品質に応じたサンプリングレート
        let samplingRate = 1; // 高品質
        if (modelQuality === 'medium') {
            samplingRate = Math.max(1, Math.floor(uniqueX.length / 50));
        } else if (modelQuality === 'low') {
            samplingRate = Math.max(1, Math.floor(uniqueX.length / 30));
        }
        
        // 頂点座標と色の配列
        const vertices = [];
        const colors = [];
        const indices = [];
        
        // 頂点の生成
        const numVerticesX = Math.ceil(uniqueX.length / samplingRate);
        const numVerticesY = Math.ceil(uniqueY.length / samplingRate);
        
        // 板の中心をオリジンに配置するためのオフセット
        const offsetX = (uniqueX[0] + uniqueX[uniqueX.length - 1]) / 2;
        const offsetY = (uniqueY[0] + uniqueY[uniqueY.length - 1]) / 2;
        
        // 板の厚さ（mm）
        const thickness = plateThickness;
        
        // 上面の頂点
        for (let y = 0; y < uniqueY.length; y += samplingRate) {
            for (let x = 0; x < uniqueX.length; x += samplingRate) {
                const xPos = uniqueX[x] - offsetX;
                const yPos = uniqueY[y] - offsetY;
                
                // Z値（μm -> mmに変換して高さとして利用、zScaleで強調）
                const zValue = matrix[y][x] === null ? 0 : matrix[y][x];
                const zPos = (zValue * 0.001) * zScale;  // μm -> mm変換と強調
                
                // 頂点座標を追加（上面）
                vertices.push(xPos, yPos, zPos);
                
                // 頂点色を追加
                if (matrix[y][x] !== null) {
                    const normalizedValue = (matrix[y][x] - minZ) / (maxZ - minZ || 1);
                    const color = getColorForThree(normalizedValue, colorScheme);
                    colors.push(color.r, color.g, color.b);
                } else {
                    colors.push(0.7, 0.7, 0.7);  // グレー
                }
            }
        }
        
        // 下面の頂点（上面から厚み分下げる）
        for (let y = 0; y < uniqueY.length; y += samplingRate) {
            for (let x = 0; x < uniqueX.length; x += samplingRate) {
                const xPos = uniqueX[x] - offsetX;
                const yPos = uniqueY[y] - offsetY;
                
                // Z値（下面は上面から厚み分下げる）
                const zValue = matrix[y][x] === null ? 0 : matrix[y][x];
                const zPos = (zValue * 0.001) * zScale - thickness;
                
                // 頂点座標を追加（下面）
                vertices.push(xPos, yPos, zPos);
                
                // 頂点色を追加（下面は暗め）
                if (matrix[y][x] !== null) {
                    const normalizedValue = (matrix[y][x] - minZ) / (maxZ - minZ || 1);
                    const color = getColorForThree(normalizedValue, colorScheme, 0.7);  // 暗くする
                    colors.push(color.r, color.g, color.b);
                } else {
                    colors.push(0.5, 0.5, 0.5);  // 暗いグレー
                }
            }
        }
        
        // インデックスの生成（三角形ポリゴン）
        
        // 上面の頂点インデックスオフセット
        const topOffset = 0;
        
        // 上面
        for (let y = 0; y < numVerticesY - 1; y++) {
            for (let x = 0; x < numVerticesX - 1; x++) {
                const topLeft = topOffset + y * numVerticesX + x;
                const topRight = topLeft + 1;
                const bottomLeft = topOffset + (y + 1) * numVerticesX + x;
                const bottomRight = bottomLeft + 1;
                
                // 上面の三角形2つ
                indices.push(topLeft, topRight, bottomLeft);
                indices.push(bottomLeft, topRight, bottomRight);
            }
        }
        
        // 下面の頂点インデックスオフセット
        const bottomOffset = numVerticesX * numVerticesY;
        
        // 下面
        for (let y = 0; y < numVerticesY - 1; y++) {
            for (let x = 0; x < numVerticesX - 1; x++) {
                const topLeft = bottomOffset + y * numVerticesX + x;
                const topRight = topLeft + 1;
                const bottomLeft = bottomOffset + (y + 1) * numVerticesX + x;
                const bottomRight = bottomLeft + 1;
                
                // 下面の三角形2つ（裏向きになるので順序を反転）
                indices.push(topLeft, bottomLeft, topRight);
                indices.push(bottomLeft, bottomRight, topRight);
            }
        }
        
        // 側面
        for (let y = 0; y < numVerticesY; y++) {
            for (let x = 0; x < numVerticesX; x++) {
                const top = topOffset + y * numVerticesX + x;
                const bottom = bottomOffset + y * numVerticesX + x;
                
                // 右側の面
                if (x < numVerticesX - 1) {
                    const topRight = top + 1;
                    const bottomRight = bottom + 1;
                    
                    indices.push(top, bottom, topRight);
                    indices.push(bottom, bottomRight, topRight);
                }
                
                // 奥側の面
                if (y < numVerticesY - 1) {
                    const bottomFront = topOffset + (y + 1) * numVerticesX + x;
                    const bottomFrontBottom = bottomOffset + (y + 1) * numVerticesX + x;
                    
                    indices.push(top, bottomFront, bottom);
                    indices.push(bottom, bottomFront, bottomFrontBottom);
                }
            }
        }
        
        // ジオメトリの作成
        const geometry = new THREE.BufferGeometry();
        
        // 頂点座標をジオメトリに設定
        geometry.setAttribute('position', new THREE.Float32BufferAttribute(vertices, 3));
        
        // 頂点色をジオメトリに設定
        geometry.setAttribute('color', new THREE.Float32BufferAttribute(colors, 3));
        
        // インデックスをジオメトリに設定
        geometry.setIndex(indices);
        
        // 法線の自動計算
        geometry.computeVertexNormals();
        
        // マテリアルの作成
        const material = new THREE.MeshPhongMaterial({
            vertexColors: true,
            side: THREE.DoubleSide,
            shininess: 60,
            flatShading: modelQuality === 'low',
            transparent: true,
            opacity: 0.95,
            wireframe: this.three.wireframe
        });
        
        // メッシュの作成
        this.three.plate = new THREE.Mesh(geometry, material);
        
        // メッシュをシーンに追加
        this.three.scene.add(this.three.plate);
        
        // カメラの位置調整
        this.adjustCamera();
        
        // 表示設定の適用
        this.applyDisplaySettings();
    }
    
    /**
     * カメラ位置の調整
     * 板サイズに応じてカメラの位置を調整
     */
    adjustCamera() {
        const { plateWidth, plateLength } = this.dataManager.data;
        const maxDimension = Math.max(plateWidth, plateLength);
        
        // カメラの位置を調整（最大寸法に基づいて）
        const cameraDistance = maxDimension * 1.5;
        const cameraHeight = maxDimension;
        
        this.three.camera.position.set(-cameraDistance, -cameraDistance, cameraHeight);
        this.three.camera.lookAt(0, 0, 0);
        
        // コントロールのリセット
        this.three.controls.target.set(0, 0, 0);
        this.three.controls.update();
        
        // コントロールの制限を更新
        this.three.controls.minDistance = maxDimension * 0.5;
        this.three.controls.maxDistance = maxDimension * 5;
    }
    
    /**
     * 表示設定を適用
     */
    applyDisplaySettings() {
        const { gridDisplay, axisLabels, bgColor } = this.dataManager.data;
        
        // グリッド表示/非表示
        if (this.three.grid) {
            this.three.grid.visible = (gridDisplay === 'show');
        }
        
        // 軸ラベル表示/非表示
        this.three.axisLabels.forEach(label => {
            label.visible = (axisLabels === 'show');
        });
        
        if (this.three.axes) {
            this.three.axes.visible = (axisLabels === 'show');
        }
        
        // 背景色の設定
        this.updateBackgroundColor(bgColor);
    }
    
    /**
     * 背景色の更新
     * @param {string} bgColor 背景色タイプ
     */
    updateBackgroundColor(bgColor) {
        if (!this.three.renderer) return;
        
        if (bgColor === 'dark') {
            this.three.renderer.setClearColor(0x2a3b4c);
        } else if (bgColor === 'light') {
            this.three.renderer.setClearColor(0xf5f7fa);
        } else if (bgColor === 'gradient') {
            // グラデーション背景はThree.jsのレンダラーで直接設定できないため、
            // CSS背景としてコンテナに設定
            this.container.style.background = 
                'linear-gradient(to bottom, #2c3e50, #4a6d8c)';
            this.three.renderer.setClearAlpha(0);
        } else {
            this.three.renderer.setClearColor(0x2a3b4c);
        }
    }
    
    /**
     * ワイヤーフレーム表示を切り替え
     */
    toggleWireframe() {
        this.three.wireframe = !this.three.wireframe;
        
        if (this.three.plate && this.three.plate.material) {
            this.three.plate.material.wireframe = this.three.wireframe;
        }
    }
    
    /**
     * グリッド表示を切り替え
     */
    toggleGrid() {
        if (this.three.grid) {
            this.three.grid.visible = !this.three.grid.visible;
            this.dataManager.data.gridDisplay = this.three.grid.visible ? 'show' : 'hide';
        }
    }
    
    /**
     * 軸表示を切り替え
     */
    toggleAxes() {
        const visible = !this.three.axes.visible;
        
        if (this.three.axes) {
            this.three.axes.visible = visible;
        }
        
        this.three.axisLabels.forEach(label => {
            label.visible = visible;
        });
        
        this.dataManager.data.axisLabels = visible ? 'show' : 'hide';
    }
    
    /**
     * 表示をリセット
     */
    resetView() {
        this.adjustCamera();
    }
    
    /**
     * ズーム操作
     * @param {number} factor ズーム倍率
     */
    zoom(factor) {
        if (!this.three.camera || !this.three.controls) return;
        
        const cameraDir = new THREE.Vector3();
        this.three.camera.getWorldDirection(cameraDir);
        
        const currentPosition = this.three.camera.position.clone();
        const targetPosition = this.three.controls.target.clone();
        
        // カメラからターゲットへのベクトル
        const dir = targetPosition.clone().sub(currentPosition).normalize();
        
        // 現在の距離を計算
        const distance = currentPosition.distanceTo(targetPosition);
        
        // 新しい距離を計算
        const newDistance = distance / factor;
        
        // 距離制限を適用
        const clampedDistance = Math.max(
            this.three.controls.minDistance,
            Math.min(this.three.controls.maxDistance, newDistance)
        );
        
        // 新しいカメラ位置を計算
        const newPosition = targetPosition.clone().sub(dir.multiplyScalar(clampedDistance));
        
        // カメラ位置を更新
        this.three.camera.position.copy(newPosition);
        
        // コントロールを更新
        this.three.controls.update();
    }
    
    /**
     * スクリーンショットを取得
     * @return {string} 画像のデータURL
     */
    takeScreenshot() {
        if (!this.three.renderer) return null;
        
        // レンダラーから画像を生成
        this.three.renderer.render(this.three.scene, this.three.camera);
        return this.three.renderer.domElement.toDataURL('image/png');
    }
    
    /**
     * クリーンアップ
     */
    dispose() {
        // アニメーションを停止
        this.stopAnimation();
        
        // Three.jsオブジェクトの破棄
        if (this.three.plate) {
            this.three.scene.remove(this.three.plate);
            this.three.plate.geometry.dispose();
            this.three.plate.material.dispose();
        }
        
        if (this.three.grid) {
            this.three.scene.remove(this.three.grid);
        }
        
        if (this.three.axes) {
            this.three.scene.remove(this.three.axes);
        }
        
        this.three.axisLabels.forEach(label => {
            this.three.scene.remove(label);
        });
        
        if (this.three.controls) {
            this.three.controls.dispose();
        }
        
        if (this.three.renderer) {
            this.three.renderer.dispose();
            this.container.removeChild(this.three.renderer.domElement);
        }
        
        // オブジェクト参照をクリア
        this.three = null;
    }
}
