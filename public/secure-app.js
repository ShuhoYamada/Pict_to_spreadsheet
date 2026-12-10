// セキュアなメインアプリケーション
class SecurePhotoFileManagerApp {
    constructor() {
        this.isInitialized = false;
        this.processingData = null;
        this.init();
    }

    async init() {
        try {
            console.log('📋 写真ファイル管理システムの初期化中...');
            
            // 認証マネージャーが初期化されていない場合のみ初期化
            if (!authManager) {
                console.log('🔐 認証マネージャーを初期化中...');
                authManager = new SecureAuthManager();
                console.log('✅ 認証マネージャーを初期化しました');
            } else {
                console.log('✅ 認証マネージャーは既に初期化済みです');
            }
            
            // 設定を検証（バックエンド接続確認）
            const isConfigValid = await this.validateConfig();
            if (!isConfigValid) {
                console.warn('⚠️ バックエンドサーバーに接続できませんが、認証機能は利用可能です');
                return;
            }
            
            // イベントリスナーを設定
            this.setupEventListeners();
            
            this.isInitialized = true;
            console.log('✅ 写真ファイル管理システムの初期化が完了しました');
            
        } catch (error) {
            console.error('アプリケーション初期化エラー:', error);
            showError('アプリケーションの初期化に失敗しました: ' + error.message);
        }
    }

    async validateConfig() {
        try {
            const response = await fetch(`${CONFIG.API_BASE_URL}/health`);
            if (!response.ok) return false;

            const health = await response.json();
            if (health.oauthConfigured === false) {
                showConfigWarning();
            }
            return true;
        } catch (error) {
            console.error('バックエンドサーバーに接続できません:', error);
            showError('バックエンドサーバーに接続できません。開発者にお問い合わせください。');
            return false;
        }
    }

    setupEventListeners() {
        // フォルダ選択ボタン
        const selectFolderButton = document.getElementById('select-folder-button');
        if (selectFolderButton) {
            selectFolderButton.addEventListener('click', () => {
                apiManager.showFolderSelector();
            });
        } else {
            console.error('select-folder-button が見つかりません');
        }

        // スプレッドシート選択ボタン
        const selectSpreadsheetButton = document.getElementById('select-spreadsheet-button');
        if (selectSpreadsheetButton) {
            selectSpreadsheetButton.addEventListener('click', () => {
                apiManager.showSpreadsheetSelector();
            });
        } else {
            console.error('select-spreadsheet-button が見つかりません');
        }

        // データ処理ボタン
        const processDataButton = document.getElementById('process-data-button');
        if (processDataButton) {
            processDataButton.addEventListener('click', () => {
                this.processAndWriteData();
            });
        } else {
            console.error('process-data-button が見つかりません');
        }

        // ESCキーでモーダルを閉じる
        document.addEventListener('keydown', (event) => {
            if (event.key === 'Escape') {
                const folderModal = document.getElementById('folder-modal');
                const spreadsheetModal = document.getElementById('spreadsheet-modal');
                if (folderModal) folderModal.style.display = 'none';
                if (spreadsheetModal) spreadsheetModal.style.display = 'none';
                hideError();
            }
        });

        // モーダル背景クリックで閉じる
        const folderModal = document.getElementById('folder-modal');
        if (folderModal) {
            folderModal.addEventListener('click', (event) => {
                if (event.target === event.currentTarget) {
                    closeFolderModal();
                }
            });
        }

        const spreadsheetModal = document.getElementById('spreadsheet-modal');
        if (spreadsheetModal) {
            spreadsheetModal.addEventListener('click', (event) => {
                if (event.target === event.currentTarget) {
                    closeSpreadsheetModal();
                }
            });
        }
    }

    async processAndWriteData() {
        try {
            if (!authManager.isUserAuthenticated()) {
                showError('認証が必要です');
                return;
            }

            // 入力検証
            const photoFiles = apiManager.getSelectedPhotoFiles();
            const selectedFolder = apiManager.getSelectedFolder();
            const selectedSpreadsheet = apiManager.getSelectedSpreadsheet();

            if (!photoFiles || photoFiles.length === 0) {
                showError('処理する写真ファイルがありません');
                return;
            }

            if (!selectedSpreadsheet) {
                showError('スプレッドシートが選択されていません');
                return;
            }

            if (!mappingManager.isReady()) {
                showError('IDマスターが選択されていません。');
                return;
            }

            // 処理開始
            this.updateProcessingStatus('ファイル名を解析中...', 10);
            
            // 新仕様に基づく処理を実行
            const result = await apiManager.processAndWriteData(
                selectedSpreadsheet.id,
                photoFiles,
                mappingManager.materialMapping,
                mappingManager.processMapping,
                mappingManager.implementerMapping
            );

            this.updateProcessingStatus('処理が完了しました', 100);

            // 結果を表示
            this.showResults({
                folder: selectedFolder,
                spreadsheet: selectedSpreadsheet,
                result: result
            });

            setTimeout(() => {
                hideProgress();
            }, 2000);

        } catch (error) {
            console.error('データ処理エラー:', error);
            hideProgress();
            showError(error.message);
            this.updateProcessingStatus('エラーが発生しました', 0, 'error');
        }
    }

    updateProcessingStatus(message, progress, type = 'info') {
        showProgress(message, progress);
        
        const statusElement = document.getElementById('processing-status');
        statusElement.className = 'status-message';
        const statusIcon = type === 'error'
            ? icon('x-circle')
            : progress < 100 ? `<span class="loading-spinner">${icon('loader')}</span>` : icon('check-circle');
        statusElement.innerHTML = `<div class="status-${type}">${statusIcon}<span>${message}</span></div>`;
    }

    showResults(results) {
        const resultsBox = document.getElementById('results');
        const { folder, spreadsheet, result } = results;

        let resultsHTML = `
            <div class="stats-grid">
                <div class="stat-item">
                    <div class="stat-number">${result.totalCount}</div>
                    <div class="stat-label">総ファイル数</div>
                </div>
                <div class="stat-item">
                    <div class="stat-number">${result.writtenCount}</div>
                    <div class="stat-label">書き込み</div>
                </div>
                <div class="stat-item">
                    <div class="stat-number">${result.hyperlinkCount || 0}</div>
                    <div class="stat-label">写真リンク</div>
                </div>
                <div class="stat-item ${result.invalidCount > 0 ? 'is-error' : ''}">
                    <div class="stat-number">${result.invalidCount}</div>
                    <div class="stat-label">形式エラー</div>
                </div>
            </div>

            <div class="result-section">
                <dl class="kv">
                    <dt>フォルダ</dt><dd>${this.escapeHtml(folder.name)}</dd>
                    <dt>書き込み先</dt><dd>${this.escapeHtml(spreadsheet.name)}</dd>
                    <dt>写真リンク</dt><dd>「構成部品」列</dd>
                </dl>
            </div>`;

        // ハイパーリンクエラーがある場合
        if (result.hyperlinkErrors && result.hyperlinkErrors.length > 0) {
            resultsHTML += `
                <div class="result-section">
                    <h5>${icon('link')}写真リンクの設定に失敗したファイル</h5>
                    <div class="file-list">
                        ${result.hyperlinkErrors.map(error => 
                            `<div class="file-item error">
                                <strong>${icon('alert')}${this.escapeHtml(error.fileName)} (${this.escapeHtml(error.type)})</strong>
                                <div class="error-message">${this.escapeHtml(error.error)}</div>
                            </div>`
                        ).join('')}
                    </div>
                </div>`;
        }

        // エラーファイルの詳細
        if (result.invalidFiles && result.invalidFiles.length > 0) {
            resultsHTML += `
                <div class="result-section">
                    <h5>${icon('x-circle')}ファイル名の形式エラー</h5>
                    <div class="file-list">
                        ${result.invalidFiles.map(file => 
                            `<div class="file-item error">
                                <strong>${icon('image')}${this.escapeHtml(file.fileName)}</strong>
                                <div class="error-message">${this.escapeHtml(file.error)}</div>
                            </div>`
                        ).join('')}
                    </div>
                </div>`;
        }

        resultsBox.innerHTML = resultsHTML;
        resultsBox.classList.add('active');

        const statusElement = document.getElementById('processing-status');
        statusElement.className = 'status-message';
        statusElement.innerHTML = `<div class="status-success">${icon('check-circle')}<span>${result.writtenCount} 件を書き込み、写真リンクを ${result.hyperlinkCount || 0} 件設定しました</span></div>`;
    }

    escapeHtml(text) {
        const div = document.createElement('div');
        div.textContent = text;
        return div.innerHTML;
    }
}

// プロセスボタンの状態をチェックする関数
function checkProcessButtonState() {
    const processButton = document.getElementById('process-data-button');
    const hasFolder = apiManager.getSelectedFolder();
    const hasSpreadsheet = apiManager.getSelectedSpreadsheet();
    const hasMappings = mappingManager && mappingManager.isReady();
    const isAuthenticated = authManager && authManager.isUserAuthenticated();

    // アイコンを残すためラベル部分だけ書き換える
    const label = processButton.querySelector('.btn-label') || processButton;
    if (hasFolder && hasSpreadsheet && hasMappings && isAuthenticated) {
        processButton.disabled = false;
        label.textContent = 'データを処理してスプレッドシートに書き込む';
    } else {
        processButton.disabled = true;
        let reason = '次の準備が必要です: ';
        const missing = [];
        if (!isAuthenticated) missing.push('Google認証');
        if (!hasFolder) missing.push('フォルダ選択');
        if (!hasMappings) missing.push('IDマスター選択');
        if (!hasSpreadsheet) missing.push('スプレッドシート選択');
        label.textContent = reason + missing.join('、');
    }
}

// ページ読み込み完了後にセキュアアプリケーションを初期化
document.addEventListener('DOMContentLoaded', () => {
    console.log('🚀 DOM読み込み完了 - セキュアアプリケーションを初期化します');
    
    // 認証マネージャーを最優先で初期化
    if (!authManager) {
        console.log('🔐 認証マネージャーを初期化中...');
        authManager = new SecureAuthManager();
        console.log('✅ 認証マネージャーの初期化が完了しました');
    }
    
    // マッピングのイベントはアプリ初期化に依存せず登録しておく
    // （バックエンド接続検証に失敗した場合でも、ファイル選択UIは動作させたい）
    try {
        if (typeof mappingManager !== 'undefined' && mappingManager && typeof mappingManager.initialize === 'function') {
            mappingManager.initialize();
            console.log('✅ mappingManager 初期化: イベントリスナー登録済み');
        }
    } catch (err) {
        console.warn('⚠️ mappingManager.initialize() 呼び出し中にエラー:', err);
    }

    // メインアプリケーションを初期化
    window.photoFileManager = new SecurePhotoFileManagerApp();
    console.log('✅ セキュアアプリケーションの初期化が完了しました');
});

// エラーハンドリング
window.addEventListener('error', (event) => {
    console.error('グローバルエラー:', event.error);
    showError('予期しないエラーが発生しました: ' + event.error.message);
});

window.addEventListener('unhandledrejection', (event) => {
    console.error('未処理のPromise拒否:', event.reason);
    showError('処理中にエラーが発生しました: ' + event.reason);
});