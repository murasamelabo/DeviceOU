<!-- Use this file to provide workspace-specific custom instructions to Copilot. For more details, visit https://code.visualstudio.com/docs/copilot/copilot-customization#_use-a-githubcopilotinstructionsmd-file -->

# DeviceOU - Copilot Instructions

このプロジェクトは、Entra ID (Azure AD) のデバイスを階層構造で管理するSPAアプリケーションです。

## コード作成のガイドライン

- **React コンポーネント**: 関数コンポーネントと React Hooks を使用してください
- **TypeScript**: 厳格な型付けを維持し、any型の使用を避けてください
- **Microsoft Graph API**: グラフAPIの呼び出しは GraphService クラスを通じて行うようにしてください
- **認証**: MSAL (Microsoft Authentication Library) を使用してください
- **エラーハンドリング**: try-catch ブロックを使用し、ユーザーにわかりやすいエラーメッセージを表示するようにしてください

## プロジェクト構造

- `src/components/`: Reactコンポーネント
- `src/services/`: サービスクラス（GraphService など）
- `src/config/`: 設定ファイル（authConfig など）
- `src/types/`: 型定義

## 重要な概念

- **OU Path**: グループのパス（例: "TID=<TenantID>,D_OU=OrgRoot,D_OU=Sales"）
- **スキーマ拡張**: ou_pathというカスタム属性をユーザー/デバイス/グループに追加
- **動的グループ**: ou_pathを条件とした動的デバイスグループ

## Microsoft Graph API の呼び出し例

```typescript
// グループを取得
const group = await graphClient.api('/groups')
  .filter(`displayName eq '${groupName}'`)
  .select(`id,displayName,${schemaExtensionId}`)
  .get();

// スキーマ拡張を作成
const extension = {
  id: `ou_path_${appId.replace(/-/g, '')}`,
  description: 'Device OU Path Extension',
  targetTypes: ['User', 'Group', 'Device'],
  properties: [{
    name: 'ou_path',
    type: 'String',
  }],
  owner: appId,
};
await graphClient.api('/schemaExtensions').post(extension);
```
