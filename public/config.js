// フロントエンド設定（機密情報は含めないこと。認証情報はサーバー側の .env で管理）
const CONFIG = {
    // 画面を配信しているサーバー自身をAPIの接続先にする
    API_BASE_URL: window.location.origin,
    // server.js の写真ファイル判定と合わせる
    PHOTO_EXTENSIONS: ['jpg', 'jpeg', 'png', 'heic']
};
