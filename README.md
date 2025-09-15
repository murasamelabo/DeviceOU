# DeviceOU - Entra ID デバイス階層管理アプリケーション

このアプリケーションは、Entra ID (Azure AD) のデバイスをActive Directoryの組織単位 (OU) のような階層構造で管理するためのシングルページアプリケーション（SPA）です。

## 機能

- Entra ID 認証によるサインイン
- スキーマ拡張とルートグループの自動作成（初期化）
- 階層構造でのデバイスグループ（OU）の管理
- OUの作成・削除操作
- Microsoft Graph API を利用した動的デバイスグループの管理

## 技術スタック

- React
- TypeScript
- Microsoft Authentication Library (MSAL)
- Microsoft Graph API

## 必要条件

- Node.js と npm
- Azure Active Directory (Entra ID) テナント
- アプリケーション登録とアクセス許可の設定

## セットアップ方法

1. このリポジトリをクローンします
2. `npm install` で依存パッケージをインストールします
3. `src/config/authConfig.ts` ファイルを編集し、Azure Portal で登録したアプリケーションのクライアントIDを設定します
4. `npm start` でアプリケーションを起動します

## アプリケーション登録（Azure Portal）の設定

1. [Azure Portal](https://portal.azure.com) にサインインします
2. 「Azure Active Directory」→「アプリの登録」→「新規登録」を選択します
3. アプリケーション名を入力し、サポートされるアカウントの種類を選択します
4. リダイレクトURIを設定します（例：`http://localhost:3000`）
5. 「API のアクセス許可」で以下の許可を追加します：
   - `User.Read`
   - `Group.ReadWrite.All`
   - `Directory.ReadWrite.All`
6. クライアントIDを `src/config/authConfig.ts` ファイルに設定します

## 使用方法

1. アプリケーションにアクセスしてEntra IDでサインインします
2. 初めて使用する場合は、「初期化」ボタンをクリックして必要なスキーマ拡張とルートグループを作成します
3. 左側のツリーで組織単位（OU）を管理します：
   - OUをクリックして展開/折りたたみ
   - OUを右クリックして「OU を作成」または「OU を削除」を選択
4. 右側のパネルで選択したOUの詳細を確認します

## アーキテクチャ

- スキーマ拡張: `ou_path` (文字列型)
- ルートグループ: `D_OU=OrgRoot`
- OUパス形式: `TID=<TenantID>,D_OU=OrgRoot,D_OU=Sub1,...`
- 動的デバイスグループ: OUパスをフィルタリング条件として使用
