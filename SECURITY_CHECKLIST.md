# セキュリティチェックリスト

## ✅ 実装済みセキュリティ対策

### 1. 入力検証・サニタイゼーション
- ✅ **XSS対策**: `escapeHtml()`関数による全HTMLエスケープ
- ✅ **ファイル名検証**: 正規表現による厳密なファイル名形式チェック
- ✅ **セルアドレス検証**: 正規表現による有効性確認
- ✅ **範囲チェック**: 行・列番号がシート範囲内かチェック
- ✅ **データ型検証**: 数値、文字列、配列などの型チェック

### 2. 認証・認可
- ✅ **OAuth 2.0**: Google公式認証フロー
- ✅ **OAuth state検証**: コールバックでセッションに保存したstateを検証
- ✅ **セッション管理**: express-sessionとHttpOnly/SameSite Cookieを使用
- ✅ **API認可**: Google認証済みセッション以外のAPIアクセスを拒否
- ✅ **オリジン制限**: APIへのクロスオリジンリクエストを拒否
- ✅ **Googleトークン**: ブラウザーへ返さず、セッションごとにサーバー側で管理

### 3. APIキー・機密情報保護
- ✅ **環境変数**: `.env`ファイルで機密情報を管理
- ✅ **サーバーサイド処理**: APIキーをクライアントに公開しない
- ✅ **.gitignore**: 機密ファイルのGit管理除外
- ✅ **バックエンド経由API**: 直接API呼び出しを排除

### 4. ライブラリ・依存関係
- ✅ **ExcelJS**: ブラウザ側でのExcel処理に使用（CDN 読み込みに SRI を設定）
- ✅ **最小限の依存**: サーバーの依存は dotenv / express / express-session / googleapis のみ
- ✅ **npm audit**: 定期的な脆弱性スキャン実施
- ⚠️ **監査結果**: 開発用 nodemon 配下の minimatch に moderate 警告 2件（実行時には使われない）
- ✅ **信頼できるパッケージ**: Google公式ライブラリ使用

### 5. エラーハンドリング
- ✅ **try-catch**: 全API呼び出しでエラーハンドリング
- ✅ **エラーメッセージ**: 詳細すぎる情報を返さない
- ✅ **ログ記録**: サーバー側でのエラーログ記録
- ✅ **フォールバック**: エラー時の安全な処理

### 6. ファイル処理
- ✅ **ExcelJS**: ブラウザ内のメモリで処理（一時ファイル不使用）
- ✅ **ファイル形式検証**: 拡張子チェック（.xlsx）
- ✅ **アップロード受付なし**: サーバーはファイルのアップロードを受け付けない（Excel は Google ドライブから取得）
- ✅ **型チェック**: ArrayBuffer、Blobの検証

### 7. Google API使用
- ✅ **権限スコープ**: 必要最小限の権限のみ要求
  - `https://www.googleapis.com/auth/drive.readonly`
  - `https://www.googleapis.com/auth/spreadsheets`
- ✅ **リトライ機構**: エクスポネンシャル・バックオフ（最大10回、7回目以降32秒固定）
- ✅ **レート制限対応**: API呼び出し頻度の制御
- ✅ **エラーハンドリング**: HTTP 500エラーの自動リトライ

### 8. データ整合性
- ✅ **トランザクション整合性**: 構成部品列を基準とした行同期
- ✅ **NULL/undefined チェック**: データ書き込み前の検証
- ✅ **インデックス範囲チェック**: 配列アクセスの安全性確認
- ✅ **ペア検証**: M区分とP区分のペアリング確認

## 🔍 セキュリティ監査項目

### 定期チェック項目

#### 1. 依存関係スキャン
```bash
pixi run audit
pixi run audit-fix
```

#### 2. 環境変数確認
```bash
# .envファイルの存在確認
ls -la .env

# .gitignoreに.envが含まれているか確認
grep ".env" .gitignore
```

#### 3. コード品質チェック
```bash
# JavaScriptファイルのエラーチェック（全ファイル）
pixi run check
```

#### 4. ログファイル確認
```bash
# サーバーログの異常検出
# エラー、警告、セキュリティ関連のログを確認
```

## 🛡️ セキュリティベストプラクティス

### 開発環境

1. **環境変数の管理**
   - `.env`ファイルを絶対にコミットしない
   - `.env.template`のみをバージョン管理
   - APIキーは定期的にローテーション

2. **依存関係の更新**
   ```bash
   pixi run npm update
   pixi run audit-fix
   pixi update   # Node.js / Python 自体の更新（pixi.lock を更新）
   ```

3. **コードレビュー**
   - 機密情報のハードコーディングがないか確認
   - XSS、SQLインジェクションなどの脆弱性チェック
   - 入力検証の実装確認

### 本番環境

1. **HTTPS必須**
   - すべての通信をHTTPSで暗号化
   - HTTP Strict Transport Security (HSTS) 有効化

2. **ファイアウォール設定**
   - 必要最小限のポートのみ開放
   - 不要なサービスの無効化

3. **アクセスログ**
   - すべてのAPI呼び出しをログ記録
   - 異常なアクセスパターンの検出

4. **バックアップ**
   - 定期的なデータバックアップ
   - .envファイルの安全な保管

## ⚠️ 既知の制限事項

### 1. ローカル開発環境
- HTTP接続（本番環境ではHTTPS必須）
- サーバーはlocalhostのみで待ち受け
- express-sessionの既定メモリストアを使用（複数台・永続運用には不適）
- OAuth認証のリダイレクトURL設定に注意

### 2. Google API制限
- APIクォータ制限（1日あたり）
- リクエスト頻度制限
- ファイルサイズ制限

### 3. ブラウザ互換性
- 最新のChrome、Firefox、Edgeで動作確認済み
- Safari、IEでは一部機能が制限される可能性

## 📋 インシデント対応手順

### セキュリティインシデント発生時

1. **即座の対応**
   - サーバーを停止
   - ネットワークから隔離
   - アクセスログを保存

2. **影響範囲の調査**
   - 漏洩した可能性のあるデータを特定
   - 影響を受けたユーザーを特定
   - 攻撃手法を分析

3. **復旧**
   - 脆弱性を修正
   - APIキーをローテーション
   - パスワードをリセット
   - システムを再起動

4. **事後対応**
   - インシデントレポート作成
   - 再発防止策の実施
   - 関係者への通知

## 🔐 パスワード・APIキー管理

### APIキーのローテーション手順

1. Google Cloud Consoleで新しいAPIキーを作成
2. `.env`ファイルを更新
3. サーバーを再起動
4. 動作確認後、古いAPIキーを無効化

### OAuth認証情報の更新

1. Google Cloud Consoleで新しいOAuthクライアントIDを作成
2. `.env`ファイルを更新
3. サーバーを再起動
4. 再認証テスト

## 📞 セキュリティ問題の報告

セキュリティ上の問題を発見した場合は、以下の手順で報告してください：

1. **非公開で報告**: 公開リポジトリのIssueは使用しない
2. **詳細情報**: 再現手順、影響範囲、修正案を含める
3. **迅速な対応**: 報告から24時間以内に初期対応

## ✅ セキュリティチェックリスト（デプロイ前）

- [x] `.env`ファイルがGit管理から除外されている
- [ ] `pixi run audit`で脆弱性がない（2026/12/10時点: 開発用 nodemon 配下に moderate 2件のみ）
- [x] すべてのAPIエンドポイントに入力検証がある
- [x] XSS対策が実装されている
- [ ] HTTPS通信が有効（本番環境）
- [x] OAuth認証が正しく設定されている
- [x] APIキーが環境変数で管理されている
- [x] APIはlocalhostのみで待ち受け、同一オリジンに制限
- [x] セッション管理が実装されている
- [x] ログ記録が有効
- [ ] バックアップ体制が整っている

### 最新脆弱性スキャン結果（2026/12/10）

```bash
$ pixi run audit
2 moderate severity vulnerabilities
# minimatch（nodemon 経由。開発時の自動再起動にのみ使用）

修正済み脆弱性（2026/12/10）:
- exceljs 配下の unzipper / archiver / glob など 7件（high 2件を含む）
  → 未使用の /api/process-excel を削除し、サーバー依存から exceljs・multer を除去して解消

修正済み脆弱性（2026/10/26）:
- uuid: <11.1.1 → 11.1.1（moderate、exceljs 経由。package.json の overrides で対応）

修正済み脆弱性（2025/01/25）:
修正済み脆弱性:
- jws: 4.0.0 → 最新版（high severity）
- qs: <6.14.1 → 6.14.1以上（high severity）
- body-parser: <=1.20.3 → 最新版（high severity）
- express: 4.0.0-4.21.2 → 4.21.2以上（high severity）
```

残る警告は開発用の nodemon が使う minimatch のみで、`pixi run start` での通常運用には含まれません。`npm audit fix --force` は nodemon を古い版へ戻すため適用していません。nodemon の更新版が出たら更新し、再監査してください。

## 📚 参考資料

- [OWASP Top 10](https://owasp.org/www-project-top-ten/)
- [Node.js Security Best Practices](https://nodejs.org/en/docs/guides/security/)
- [Google API Security Best Practices](https://cloud.google.com/docs/security)
- [Express Security Best Practices](https://expressjs.com/en/advanced/best-practice-security.html)
