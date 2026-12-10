# 📷 写真ファイル管理システム

Googleドライブの写真ファイルを自動解析し、Googleスプレッドシートに整理するWebアプリケーションです。

- **利用者向けの操作手順** → [USER_GUIDE.md](USER_GUIDE.md)
- **セキュリティ監査・運用** → [SECURITY_CHECKLIST.md](SECURITY_CHECKLIST.md)

## 🎯 機能概要

- **ファイル名解析**: 規定の命名規則（9項目）から部品名・重量・素材・加工・実施者などを抽出
- **ID変換**: IDマスター（3シート構成のExcel / Googleスプレッドシート）で素材・加工・実施者IDを名称に変換
- **スプレッドシート書き込み**: 構成部品列の最初の空欄から、番号順に左端シートへ書き込み
- **写真ハイパーリンク**: 写真（M区分）を「構成部品」列にリンク
- **実施日の自動記録**: 書き込み実行時の年月（`yyyy/mm`）を「実施日」列に記録
- **自動リトライ**: Google API の一時的な障害時にエクスポネンシャル・バックオフで最大10回リトライ

ファイル名の形式:

```
番号_部品名_重量_単位_素材ID_加工ID_実施者ID_写真区分_特記事項.拡張子
例: 001_ねじ_10.1_g_ST01_Pr03_N01_M_0.jpg
```

写真区分は **M** のみを処理します。P区分は廃止したため、フォルダに残っていても無視されます。

各項目の詳細、IDマスターやスプレッドシートの準備方法は [USER_GUIDE.md](USER_GUIDE.md) を参照してください。

## 🚀 セットアップ

本システムは [pixi](https://pixi.sh/) で Node.js・Python の実行環境を管理します。
Node.js や Python を個別にインストールする必要はありません。

### 1. pixi のインストール（初回のみ）

```bash
# macOS / Linux
curl -fsSL https://pixi.sh/install.sh | sh
# Windows (PowerShell)
powershell -ExecutionPolicy ByPass -c "irm -useb https://pixi.sh/install.ps1 | iex"
```

### 2. Google Cloud Console の設定

1. [Google Cloud Console](https://console.cloud.google.com/) でプロジェクトを作成（または既存のものを選択）
2. 以下の API を有効化
   - Google Drive API
   - Google Sheets API
3. 「APIとサービス」→「認証情報」→「OAuth クライアント ID」を作成
   - アプリケーションの種類: **ウェブアプリケーション**
   - 承認済みの JavaScript 生成元: `http://localhost:3000`
   - 承認済みのリダイレクト URI: `http://localhost:3000/auth/callback`
4. 発行されたクライアント ID とクライアントシークレットを控える

### 3. 環境変数の設定

```bash
cp .env.template .env
```

`.env` を編集し、手順2で取得した値を設定します。

```bash
GOOGLE_CLIENT_ID=あなたのクライアントID
GOOGLE_CLIENT_SECRET=あなたのクライアントシークレット
PORT=3000
NODE_ENV=development
# 任意: 設定すると再起動後もログイン状態（セッション）が維持されます
# SESSION_SECRET=
# 任意: ブラウザでアクセスするオリジン。通常は既定値のまま使用します
# APP_ORIGIN=http://localhost:3000
```

> `SESSION_SECRET` を設定しない場合は起動ごとにランダムに作られるため、サーバーを再起動すると再ログインが必要です。

> 🚨 `.env` は絶対に Git にコミットしないでください（`.gitignore` で除外済み）。
> `PORT` を変更した場合は、OAuth の生成元・リダイレクト URI も合わせて変更してください。
>
> クライアント ID・シークレットが未設定（または `.env.template` の仮の値のまま）でも画面は起動しますが、
> 認証ボタンが無効になり、画面とサーバーのログに警告が表示されます。設定後にサーバーを再起動してください。

### 4. 起動

```bash
pixi run start    # サーバーを起動
pixi run launch   # ブラウザも自動で開く（ポート競合の自動解決付き）
```

初回実行時に Node.js 環境と npm 依存関係が自動で構築されます。
VSCode では `start_server.py` を開いて実行ボタン（▶）をクリックしても起動できます（自動的に pixi 環境で実行されます）。

起動後、ブラウザで **http://localhost:3000** にアクセスします。

## 🛠️ 開発者向け情報

### pixi タスク

| コマンド | 内容 |
|----------|------|
| `pixi run install` | npm 依存関係をインストール（`package.json` 変更時のみ実行） |
| `pixi run start` | サーバーを起動 |
| `pixi run dev` | nodemon でファイル変更を監視しながら起動 |
| `pixi run launch` | `start_server.py` による起動（ブラウザ自動起動） |
| `pixi run audit` | `npm audit` による脆弱性スキャン |
| `pixi run audit-fix` | `npm audit fix` による安全な修正 |
| `pixi run check` | JavaScript ファイルの構文チェック |
| `pixi task list` | タスク一覧を表示 |

### 構成

| パス | 役割 |
|------|------|
| `pixi.toml` / `pixi.lock` | Node.js・Python の実行環境定義（lock はコミット対象） |
| `package.json` | npm 依存関係 |
| `server.js` | Express サーバー（OAuth 認証、Drive / Sheets API の中継、Excel 解析） |
| `start_server.py` | 起動補助スクリプト（依存チェック、ポート解放、ブラウザ起動） |
| `public/index.html` | 画面 |
| `public/config.js` | フロントエンド設定（API の接続先、写真の拡張子。機密情報は置かない） |
| `public/secure-auth.js` / `secure-api.js` / `secure-app.js` | 認証・API 呼び出し・画面制御 |
| `public/file-parser.js` | ファイル名解析 |
| `public/mapping-manager.js` | IDマスターによる変換 |
| `public/styles.css` | スタイル |

### 依存関係

```json
{
  "engines": { "node": ">=24" },
  "dependencies": {
    "dotenv": "^18.0.9",
    "express": "^5.3.0",
    "express-session": "^1.18.2",
    "googleapis": "^188.0.0"
  }
}
```

IDマスターの Excel ファイルは、ブラウザ側で ExcelJS（CDN から読み込み、SRI で改ざんを検証）を使って読み込みます。サーバー側では Excel を解析しません。

### カスタマイズ

- **UI の色**: `public/styles.css` の `:root` にある `--primary-color` / `--secondary-color` を変更
- **ファイル名形式**: `public/file-parser.js` の `parseFileName` メソッドを修正

### デバッグ

- ブラウザの開発者ツール（F12）→ コンソールタブ: フロントエンドのログ、リトライ状況
- サーバーのターミナル出力: Google API 呼び出しの詳細ログ

## 🔒 セキュリティ

- OAuth クライアントシークレットはサーバー側の環境変数でのみ管理し、フロントエンドに露出しない
- Google API の呼び出しはすべてサーバー経由
- Excel 処理はブラウザ側の ExcelJS で実施（CDN の読み込みは SRI で改ざんを検証）
- セッションは1時間でタイムアウト

定期的に `pixi run audit` で脆弱性を確認してください。監査項目・インシデント対応は [SECURITY_CHECKLIST.md](SECURITY_CHECKLIST.md) を参照。

## 📚 技術仕様

- **実行環境管理**: pixi（Node.js 24 LTS / Python 3.12、conda-forge）
- **バックエンド**: Node.js + Express 5
- **フロントエンド**: HTML5, CSS3, JavaScript (ES6+)
- **API**: Google Drive API v3, Google Sheets API v4
- **認証**: OAuth 2.0
- **対応ブラウザ**: Chrome 80+ / Firefox 75+ / Safari 13+ / Edge 80+
- **推奨規模**: 1フォルダあたり1000ファイル以下

### セキュリティ
- OAuth 2.0による認証。OAuth state を検証し、トークンは利用者ごとのセッションで管理
- OAuthトークンはサーバーのメモリ内セッションで保持し、永続保存しない
- Google APIへのアクセスは認証済みセッションを介してサーバー経由で実行し、同一オリジンからの要求のみ受け付け
- localhost専用のため、公開環境へのそのままのデプロイには非対応

## 🆕 更新履歴

### v2.5.0 - P区分写真の廃止
- 🔄 スプレッドシートへの書き込みを M区分写真のファイル名から行うように変更
- 🔗 M区分写真のハイパーリンクを「構成部品」列に設定（「素材」列へのリンクは廃止）
- 🚫 P区分写真は処理対象外として無視（形式エラーにも数えない）
- ✅ M区分写真にも重量・単位・特記事項の形式チェックを適用
- 🗑️ P/M ペアの対応付け処理を削除
- 🛡️ 未使用の Excel アップロード API（`/api/process-excel`）を削除し、サーバーの依存から exceljs・multer を除去（npm audit の警告 9件 → 2件、残りは開発用 nodemon のみ）
- 🛡️ CDN から読み込む ExcelJS に SRI（integrity 属性）を追加、未使用の Google API スクリプト読み込みを削除
- ⚡ フォルダ選択を高速化（パンくずリストを画面側で保持、Google への問い合わせを並列化・統合、一覧を3分間キャッシュ、ダイアログを先に開いて読み込み中を表示）

### 2026年12月4日 - 単位換算・大容量シート・認証セキュリティ対応
- ⚖️ `oz`（オンス）と`ozt`（トロイオンス）に対応し、g・kgへ換算
- 📊 メインの書き込み経路で1000行を超えるデータに対応し、必要に応じてシートの行数を自動拡張
- 🔐 OAuth state検証、セッション単位のトークン管理、認証必須API、同一オリジン制限を追加
- 🔒 localhostのみで待ち受け、JSONリクエストを1 MB、Excelアップロードを10 MB/1ファイルに制限

### v2.4.0 (2026年10月26日) - pixi による環境管理
- 📦 **NEW**: pixi で Node.js / Python の実行環境を管理（`pixi.toml` / `pixi.lock`）
- 🚀 `pixi run start` / `pixi run launch` などのタスクを追加
- 🔁 `start_server.py` が pixi 環境外で実行された場合、自動で `pixi run` 経由に切り替え
- ⬆️ Node.js を 24 LTS に更新
- ⬆️ 依存パッケージを最新版に更新（express 5 / multer 2 / dotenv 18 / googleapis 188 / nodemon 3.1）
- 🛡️ exceljs 経由の uuid 脆弱性を `overrides` で解消（`npm audit`: 0 vulnerabilities）
- 📝 ドキュメントを README / USER_GUIDE / SECURITY_CHECKLIST の3つに整理
- 🖥️ クライアント ID 未設定でも画面を起動し、警告を表示するように変更
- 🐛 リポジトリに含まれていなかった `public/config.js` を追加（新規クローンで画面が動かない問題を修正）

### v2.3.0 (2026年1月5日) - リトライ回数の拡張
- 🔄 **UPDATED**: 最大リトライ回数を10回に拡張（より堅牢なエラー回復）
- ⚡ より長時間のAPI障害にも対応可能に

### v2.2.0 (2025年10月29日) - エクスポネンシャル・バックオフ機能
- 🔄 **NEW**: エクスポネンシャル・バックオフによる自動リトライシステム
- ⚡ API障害時の自動回復機能（最大リトライ）
- 🎯 ペア写真システムの最適化（番号ベース対応付け）
- 📈 処理速度の向上（通常時は待機時間なし）
- 🛡️ Google Sheets API障害への堅牢性強化

### v2.1.0 (2025年10月28日) - 写真ハイパーリンク機能
- ✨ **NEW**: 写真ファイルのハイパーリンク自動設定機能を追加
- 🔗 P区分写真: 構成部品列にハイパーリンクを設定
- 🔗 M区分写真: 対応するP区分行の素材列にハイパーリンクを設定
- 🛡️ セル内容保護機能（既存テキストを上書きしない）
- ⚡ Google Drive API のレート制限対応
- 🔄 エラーハンドリングとリトライ機能の強化

### v2.0.0 (2025年10月7日) - セキュリティ強化版
- 🔒 ExcelJSライブラリ採用によるセキュリティ強化
- 🚀 Pythonスクリプトによる簡単起動機能
- 📊 マッピングテーブル対応機能

## 📄 ライセンス

MIT License

---

*最終更新日: 2026年10月26日*
