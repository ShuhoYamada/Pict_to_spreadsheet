// セキュアな認証システム - バックエンド経由
class SecureAuthManager {
    constructor() {
        this.isAuthenticated = false;
        this.accessToken = null;
        this.init();
    }

    async init() {
        try {
            console.log('セキュア認証システムを初期化中...');
            this.setupEventListeners();
            await this.checkAuthStatus();
        } catch (error) {
            console.error('認証システムの初期化に失敗しました:', error);
            showError('認証システムの初期化に失敗しました: ' + error.message);
        }
    }

    setupEventListeners() {
        const authorizeButton = document.getElementById('authorize-button');
        const signoutButton = document.getElementById('signout-button');
        
        if (authorizeButton) {
            authorizeButton.addEventListener('click', () => {
                this.signIn();
            });
            console.log('✅ 認証ボタンのイベントリスナーを登録しました');
        } else {
            console.error('❌ authorize-button が見つかりません');
        }

        if (signoutButton) {
            signoutButton.addEventListener('click', () => {
                this.signOut();
            });
            console.log('✅ サインアウトボタンのイベントリスナーを登録しました');
        } else {
            console.error('❌ signout-button が見つかりません');
        }
        
        // URLパラメータから認証結果をチェック
        const urlParams = new URLSearchParams(window.location.search);
        if (urlParams.get('auth') === 'success') {
            this.handleAuthSuccess();
        } else if (urlParams.get('auth') === 'error') {
            const errorMessage = urlParams.get('message') || '認証に失敗しました';
            console.error('🔴 認証エラー:', errorMessage);
            showError(`認証エラー: ${errorMessage}`);
        }
    }

    async checkAuthStatus() {
        try {
            const response = await fetch(`${CONFIG.API_BASE_URL}/auth/status`, {
                credentials: 'include'
            });
            if (!response.ok) {
                throw new Error(`HTTP ${response.status}`);
            }

            const { authenticated } = await response.json();
            this.isAuthenticated = authenticated === true;
            this.updateAuthUI(this.isAuthenticated);
            return this.isAuthenticated;
        } catch (error) {
            this.isAuthenticated = false;
            this.updateAuthUI(false);
            console.error('認証状態の確認に失敗しました:', error);
            showError('認証状態を確認できませんでした: ' + error.message);
            return false;
        }
    }

    async signIn() {
        try {
            showStatus('認証URLを取得中...', 'info');
            
            const response = await fetch(`${CONFIG.API_BASE_URL}/auth/url`, {
                credentials: 'include'
            });
            const result = await response.json();
            if (!response.ok) {
                if (result.code === 'OAUTH_NOT_CONFIGURED') {
                    showConfigWarning();
                    showStatus('Google認証を利用できません', 'error');
                    return;
                }
                throw new Error(result.error || `HTTP ${response.status}`);
            }
            const { authUrl } = result;
            if (typeof authUrl !== 'string') {
                throw new Error('認証URLが正しくありません');
            }
            
            // 新しいウィンドウで認証ページを開く
            window.location.href = authUrl;
            
        } catch (error) {
            console.error('サインインエラー:', error);
            showError('認証の開始に失敗しました: ' + error.message);
        }
    }

    async handleAuthSuccess() {
        if (!await this.checkAuthStatus()) {
            showError('認証状態を確認できませんでした。もう一度認証してください。');
            return;
        }

        showStatus('認証が完了しました', 'success');
        
        // URLをクリーンアップ
        window.history.replaceState({}, document.title, window.location.pathname);
    }

    async signOut() {
        try {
            const response = await fetch(`${CONFIG.API_BASE_URL}/auth/logout`, {
                method: 'POST',
                credentials: 'include'
            });
            if (!response.ok) {
                throw new Error(`HTTP ${response.status}`);
            }

            this.isAuthenticated = false;
            this.updateAuthUI(false);
            showStatus('サインアウトしました', 'info');
        } catch (error) {
            console.error('サインアウトエラー:', error);
            showError('サインアウトに失敗しました: ' + error.message);
        }
    }

    updateAuthUI(isAuthenticated) {
        const authorizeButton = document.getElementById('authorize-button');
        const signoutButton = document.getElementById('signout-button');
        const mainSection = document.getElementById('main-section');
        const authStatus = document.getElementById('auth-status');

        if (isAuthenticated) {
            authorizeButton.style.display = 'none';
            signoutButton.style.display = '';
            mainSection.style.display = 'block';
            
            authStatus.innerHTML = `
                <div class="status-success">
                    ${icon('check-circle')}<span>接続済み</span>
                </div>
            `;
        } else {
            authorizeButton.style.display = '';
            signoutButton.style.display = 'none';
            mainSection.style.display = 'none';
            authStatus.innerHTML = `
                <div class="status-info">
                    <span>ログインすると、ドライブの写真とスプレッドシートを扱えます</span>
                </div>
            `;
        }
    }

    isUserAuthenticated() {
        return this.isAuthenticated;
    }
}

// グローバル関数
const STATUS_ICONS = { success: 'check-circle', error: 'x-circle', warning: 'alert', info: 'info' };

function showStatus(message, type = 'info') {
    const authStatus = document.getElementById('auth-status');
    // メッセージは textContent で設定し、HTMLとして解釈させない
    const statusElement = document.createElement('div');
    statusElement.className = `status-${type}`;
    statusElement.innerHTML = icon(STATUS_ICONS[type] || 'info');
    const text = document.createElement('span');
    text.textContent = message;
    statusElement.appendChild(text);
    authStatus.replaceChildren(statusElement);
}

// クライアントID未設定時の警告（設定してサーバーを再起動するまで表示し続ける）
function showConfigWarning() {
    const warning = document.getElementById('config-warning');
    if (warning) warning.style.display = '';

    const authorizeButton = document.getElementById('authorize-button');
    if (authorizeButton) authorizeButton.disabled = true;
}

function showError(message) {
    const errorContainer = document.getElementById('error-container');
    const errorMessage = document.getElementById('error-message');
    errorMessage.textContent = message;
    errorContainer.style.display = 'flex';
    
    setTimeout(() => {
        hideError();
    }, 10000);
}

function hideError() {
    const errorContainer = document.getElementById('error-container');
    errorContainer.style.display = 'none';
}

function showMessage(message, type = 'info') {
    // 成功メッセージやその他の情報メッセージを表示
    console.log(`[${type.toUpperCase()}] ${message}`);
    
    // ステータス表示があれば使用
    if (typeof showStatus === 'function') {
        showStatus(message, type);
    }
}

// セキュア認証マネージャーのグローバル変数（DOMContentLoadedで初期化）
let authManager = null;

