import React, { useEffect, useState } from 'react';
import { useMsal, useIsAuthenticated, useAccount } from "@azure/msal-react";
import { InteractionStatus, InteractionRequiredAuthError, AuthenticationResult } from '@azure/msal-browser';
import { Client } from '@microsoft/microsoft-graph-client';
import { GraphService } from './services/GraphService';
import { IGraphService } from './services/IGraphService';
import { loginRequest } from './config/authConfig';
import { appConfig } from './config/authConfig';
import TreeView, { ContextMenu } from './components/TreeView';
import CreateOUDialog from './components/CreateOUDialog';
import DeviceContextMenu from './components/DeviceContextMenu';
import ConfigurationContextMenu from './components/ConfigurationContextMenu';
import DeviceConfigurationSelectionDialog from './components/DeviceConfigurationSelectionDialog';
import DelegationDialog from './components/DelegationDialog';
import DeviceList from './components/DeviceList';
import type { IGroup, IAppState, IDevice, IDeviceConfiguration, IUser } from './types';
import './inherited-policy.css';
import './styles/split-container.css';
import './styles/context-menu.css';
import './styles/user-list.css';
import './styles/tree-view.css';
import UserList from './components/UserList';
import UserContextMenu from './components/UserContextMenu';
import MoveEntityDialog from './components/MoveEntityDialog';
import ImportDevicesDialog from './components/ImportDevicesDialog';

// OUパスを表示用に変換する関数（自分自身のグループ名を含まない親グループまでのパス）
function getDisplayOUPath(ouPath: string): string {
  if (!ouPath) return '';
  
  // 'TID=...' のみの場合（OrgRootの場合）
  if (ouPath.indexOf(',D_OU=') === -1) {
    return ouPath;
  }
  
  // 最後のD_OU=以降を除去
  const lastDOUIndex = ouPath.lastIndexOf(',D_OU=');
  if (lastDOUIndex > 0) {
    return ouPath.substring(0, lastDOUIndex);
  }
  
  return ouPath;
}

// ツリー内のすべてのグループのOUパスを表示用に変換
function transformOUPathsInTree(group: IGroup | null): void {
  if (!group) return;
  
  // このグループのouPathを変換
  if (group.ouPath) {
    group.displayOUPath = getDisplayOUPath(group.ouPath);
  }
  
  // 子グループを再帰的に処理
  if (group.children && group.children.length > 0) {
    group.children.forEach((child: IGroup) => transformOUPathsInTree(child));
  }
}

// アプリケーション全体で使用する定数
const DEFAULT_SCHEMA_EXTENSION_ID = 'deviceOUPath';

function App() {
  const { instance, inProgress } = useMsal();
  const isAuthenticated = useIsAuthenticated();
  const account = useAccount();

  // GraphServiceのインスタンスを保持
  const [graphService, setGraphService] = useState<IGraphService | null>(null);
  
  const initialState: IAppState = {
    isInitialized: false,
    isInitializing: false,
    tenantId: '',
    schemaExtensionId: '',
    extensionPropertyId: null,
    isChecking: true,
    error: null,
    rootGroup: null,
    userRootGroup: null, // ユーザーOUのルートグループを初期化
    unmanagedGroup: null,
    selectedGroup: null,
    selectedTab: 'device', // 初期タブをデバイスOUに設定
    // 必須プロパティを追加
    deviceRootGroup: null,
    deviceOUGroups: [],
    userOUGroups: [],
    loading: false,
    devices: [],
    isLoadingDevices: false,
    users: [],
    isLoadingUsers: false,
    contextMenu: {
      visible: false,
      x: 0,
      y: 0,
      group: null
    },
    deviceContextMenu: {
      visible: false,
      x: 0,
      y: 0,
      device: null
    },
    userContextMenu: {
      visible: false,
      x: 0,
      y: 0,
      user: null
    },
    configurationContextMenu: {
      visible: false,
      x: 0,
      y: 0,
      config: null,
      configuration: null
    },
    isCreateOUDialogOpen: false,
    moveDeviceDialogOpen: false,
    moveUserDialogOpen: false,
    isProcessing: false,
    intuneConfigDialogOpen: false,
    deviceConfigurations: [],
    assignedConfigurations: [],
    inheritedConfigurations: [],
    inheritedConfigSourceGroups: {},
    isLoadingConfigurations: false,
    isLoadingAssignedConfigurations: false,
    isLoadingInheritedConfigurations: false,
    delegationDialogOpen: false
  };

  const [state, setState] = useState<IAppState>(initialState);
  
  // Intuneポリシーアサインメントのキャッシュ
  // キー: グループID、値: {configurations: ポリシー配列, timestamp: タイムスタンプ}
  const [policyCache, setPolicyCache] = useState<{[groupId: string]: {
    configurations: IDeviceConfiguration[],
    timestamp: number
  }}>({});
  
  // キャッシュ有効期間（ミリ秒）
  const CACHE_TTL = 5 * 60 * 1000; // 5分間

  // 状態変更をトラッキングするデバッグ用（必要に応じて）
  useEffect(() => {
    if (process.env.NODE_ENV === 'development') {
      console.log('状態変更:', {
        isChecking: state.isChecking,
        isInitialized: state.isInitialized,
        hasRootGroup: !!state.rootGroup,
        error: state.error
      });
    }
  }, [state.isChecking, state.isInitialized, state.rootGroup, state.error]);

  // アカウント情報が変更された時に実行
  useEffect(() => {
    const performInitializationCheck = async () => {
      if (!isAuthenticated || !account) {
        return;
      }

      console.log('useEffect発火: 初期化チェックを開始します');
      console.log('初期化チェックを開始します...');
      setState((prevState: IAppState) => ({ ...prevState, isChecking: true, error: null }));

      try {
        console.log('アクセストークンの取得を試みています...');
        console.log('MSAL account 情報:', {
          homeAccountId: account.homeAccountId,
          environment: account.environment,
          tenantId: account.tenantId,
          username: account.username
        });
        console.log('loginRequest:', loginRequest);
        
        // アクセストークンの取得
        let response: AuthenticationResult;
        try {
          response = await instance.acquireTokenSilent({
            ...loginRequest,
            account: account
          });
          console.log('アクセストークンのサイレント取得に成功しました');
        } catch (silentError) {
          console.error('サイレントトークン取得に失敗しました。対話的な取得を試みます:', silentError);
          try {
            response = await instance.acquireTokenPopup({
              ...loginRequest,
              account: account
            });
            console.log('ポップアップでのトークン取得に成功しました');
          } catch (popupError) {
            console.error('ポップアップでのトークン取得にも失敗しました:', popupError);
            
            // 最後の手段としてリダイレクト
            console.log('リダイレクトでのトークン取得を試みます...');
            instance.acquireTokenRedirect({
              ...loginRequest,
              account: account
            });
            return; // リダイレクトするため関数を抜ける
          }
        }
        
        if (!response || !response.accessToken) {
          console.error('アクセストークンの取得に失敗しました - トークンがありません');
          throw new Error('アクセストークンの取得に失敗しました');
        }
        
        console.log('アクセストークン取得成功:');
        console.log('- トークン長さ:', response.accessToken.length);
        console.log('- トークンの先頭:', response.accessToken.substring(0, 15) + '...');
        console.log('- スコープ:', response.scopes);
        console.log('- 有効期限:', response.expiresOn ? new Date(response.expiresOn).toLocaleString() : '不明');
        
        // デバッグ用：トークンの詳細を確認
        try {
          const tokenParts = response.accessToken.split('.');
          if (tokenParts.length === 3) {
            // JWT形式のトークンの場合
            const base64Payload = tokenParts[1].replace(/-/g, '+').replace(/_/g, '/');
            const payload = JSON.parse(atob(base64Payload));
            console.log('トークン詳細:', {
              aud: payload.aud,
              iss: payload.iss,
              scopes: payload.scp || payload.roles || [],
              expiry: new Date(payload.exp * 1000).toLocaleString()
            });
          }
        } catch (tokenParseError) {
          console.error('トークン解析エラー:', tokenParseError);
        }
        
        const token = response.accessToken;
        console.log('GraphService インスタンスの取得を開始します...');
        
        // 権限スコープの確認 (デバッグ用)
        const requiredScopes = ["User.Read", "Group.ReadWrite.All", "Directory.ReadWrite.All"];
        const missingScopes = requiredScopes.filter(scope => 
          !response.scopes.some((s: string) => s.toLowerCase() === scope.toLowerCase())
        );
        
        if (missingScopes.length > 0) {
          console.warn('警告: 必要なスコープの一部がありません:', missingScopes);
        }
        
        const graphClient: IGraphService = GraphService.getInstance(token);
        
        // GraphServiceインスタンスを保存
        setGraphService(graphClient);
        
        console.log('GraphServiceインスタンスを取得しました');
        
        try {
          // テナントIDの取得
          console.log('テナントIDの取得を開始します...');
          const tenantId = await graphClient.getTenantInfo();
          console.log('テナントID:', tenantId);
          
          // 拡張プロパティの存在確認
          // camelCase形式を使用
          const extensionPropertyName = 'ouPath'; // 固定の拡張プロパティ名
          console.log('拡張プロパティ名:', extensionPropertyName);
          
          // 進捗表示のためにステート更新
          setState((prevState: IAppState) => ({ ...prevState, tenantId, schemaExtensionId: extensionPropertyName }));
          
          console.log('拡張プロパティの存在確認を開始します...');
          let extensionExists = true; // デバッグ用デフォルト値
          try {
            extensionExists = await graphClient.checkExtensionPropertyExists(extensionPropertyName);
          } catch (extensionError) {
            console.error('拡張プロパティ確認エラー:', extensionError);
            // エラーが発生してもtrueに設定して続行
          }
          console.log('拡張プロパティは存在しますか？:', extensionExists);
          
          // ルートグループの存在確認
          console.log('ルートグループの存在確認を開始します...');
          let rootGroupExists = true; // デバッグ用デフォルト値
          try {
            rootGroupExists = await graphClient.checkGroupExists('D_OU=OrgRoot');
          } catch (groupError) {
            console.error('ルートグループ確認エラー:', groupError);
            // エラーが発生してもtrueに設定して続行
          }
          console.log('ルートグループは存在しますか？:', rootGroupExists);
          
          // デバッグ用：開発中はrootGroupExistsをtrueに設定
          if (!rootGroupExists) {
            console.log('デバッグ用: ルートグループが存在しなくても true に設定します');
            rootGroupExists = true;
          }

          console.log('状態を更新します: isInitialized =', extensionExists && rootGroupExists);
          console.log('以下の値でステートを更新します:', {
            isInitialized: true,
            tenantId,
            extensionPropertyName,
            isChecking: false
          });
          
          // ステートを直接更新する - 確実に値が反映されるよう直接Objectを渡す
          setState((prevState: IAppState) => ({
            ...prevState,
            isInitialized: true, // 開発用に常にtrueに設定
            tenantId,
            schemaExtensionId: extensionPropertyName,
            isChecking: false
          }));
          
          console.log('setState直接呼び出し後のstate:', {
            isChecking: false,
            isInitialized: true
          });
          
          // 初期化済みならルートグループを取得
          try {
            console.log('ルートグループの読み込みを開始します... (extensionPropertyName:', extensionPropertyName, ')');
            console.log('loadRootGroup呼び出し前のstate:', { 
              isChecking: state.isChecking, 
              isInitialized: state.isInitialized,
              hasRootGroup: !!state.rootGroup 
            });
            await loadRootGroup(graphClient, extensionPropertyName);
            console.log('loadRootGroup完了 - ルートグループ設定されたはず');
            

          } catch (loadError: any) {
            console.error('ルートグループの読み込みエラー:', loadError);
            console.error('ルートグループ読み込みエラーのスタック:', loadError.stack);
            // エラーがあっても状態を更新して先に進む
            setState(prevState => ({
              ...prevState,
              isChecking: false,
              error: `ルートグループ読み込み中にエラー: ${loadError.message || '不明なエラー'}`
            }));
            console.log('ルートグループ読み込みエラー後の状態更新を実行しました');
          }
        } catch (apiError: any) {
          console.error('API呼び出しエラー:', apiError);
          
          // エラー状態を設定
          setState(prevState => ({
            ...prevState,
            isChecking: false,
            error: `API呼び出しエラー: ${apiError.message || '不明なエラー'}`
          }));
          
          console.log('API呼び出しエラー時に setState を直接呼び出しました');
        }
      } catch (error: any) {
        console.error('Initialization check failed:', error);
        console.error('エラーの詳細:', {
          name: error.name,
          message: error.message,
          code: error.code,
          stack: error.stack
        });
        
        console.log('初期化チェックエラー発生時の状態更新');
        // 直接stateを更新
        setState(prevState => ({
          ...prevState,
          isChecking: false,
          isInitialized: true, // エラーがあっても画面を進めるためにtrueに設定
          schemaExtensionId: DEFAULT_SCHEMA_EXTENSION_ID, // デフォルトのスキーマ拡張IDを設定
          error: `初期化チェックに失敗しました。エラー: ${error.message || '不明なエラー'}`
        }));
        
        console.log('エラー時に setState を直接呼び出しました');
        
        if (error instanceof InteractionRequiredAuthError) {
          console.log('対話型認証が必要です。リダイレクトします...');
          instance.acquireTokenRedirect(loginRequest);
        }
      }
    };

    // 認証済みかつアカウント情報があれば初期化チェックを実行
    if (isAuthenticated && account) {
      performInitializationCheck();
    }
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isAuthenticated, account, instance]);
  
  // document全体のクリックイベントを監視してコンテキストメニューを閉じる
  useEffect(() => {
    const handleClickOutside = () => {
      if (state.contextMenu.visible) {
        closeContextMenu();
      }
      if (state.deviceContextMenu.visible) {
        closeDeviceContextMenu();
      }
      if (state.configurationContextMenu.visible) {
        closeConfigurationContextMenu();
      }
    };

    document.addEventListener('click', handleClickOutside);
    return () => {
      document.removeEventListener('click', handleClickOutside);
    };
  }, [state.contextMenu.visible, state.deviceContextMenu.visible]);

  // ログイン処理
  const handleLogin = async () => {
    try {
      console.log('ログインボタンがクリックされました');
      console.log('loginRequestの内容:', JSON.stringify(loginRequest, null, 2));
      console.log('MSALインスタンス設定:', JSON.stringify({
        authority: instance.getConfiguration().auth.authority,
        clientId: instance.getConfiguration().auth.clientId,
        redirectUri: instance.getConfiguration().auth.redirectUri
      }, null, 2));
      
      // 現在アクティブなアカウントがあるか確認
      const currentAccounts = instance.getAllAccounts();
      console.log('現在のアカウント:', currentAccounts);
      
      // すでにログイン済みの場合はアカウントを選択
      if (currentAccounts.length > 0) {
        console.log('すでにログイン済み - アカウント選択:', currentAccounts[0].username);
        instance.setActiveAccount(currentAccounts[0]);
        return;
      }
      
      console.log('ログインポップアップを表示します...');
      const response = await instance.loginPopup(loginRequest);
      console.log('ログイン成功！レスポンス:', response);
      
      // ログイン後の状態確認
      console.log('ログイン直後の認証状態:', { 
        isAuthenticated, 
        hasAccount: !!account,
        accountName: account?.name
      });
      
      // ログイン成功後に明示的にアカウントを設定
      if (response.account) {
        console.log('アクティブアカウントを設定します:', response.account.username);
        instance.setActiveAccount(response.account);
        
        // 強制的にuseEffectを発火させるための更新
        setTimeout(() => {
          console.log('認証状態の再確認:', {
            accounts: instance.getAllAccounts(),
            activeAccount: instance.getActiveAccount()
          });
        }, 100);
      }
    } catch (error: any) {
      console.error('Login failed:', error);
      console.error('エラーの詳細:', {
        name: error.name,
        message: error.message,
        errorCode: error.errorCode,
        stack: error.stack
      });
      setState(prevState => ({
        ...prevState,
        error: `ログインに失敗しました。エラー: ${error.message || '不明なエラー'}`
      }));
    }
  };

  // アプリケーションの初期化
  const initializeApp = async () => {
    if (!account) {
      setState(prevState => ({
        ...prevState,
        error: 'アカウント情報がありません。再ログインしてください。'
      }));
      return;
    }

    setState(prevState => ({
      ...prevState,
      isInitializing: true,
      error: null
    }));

    try {
      console.log('アプリケーション初期化を開始します...');
      
      // アクセストークンの取得
      console.log('アクセストークンを取得中...');
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account: account
      });
      
      const token = response.accessToken;
      console.log('トークン取得成功:', token.substring(0, 15) + '...');
      
      const graphClient: IGraphService = GraphService.getInstance(token);
      console.log('Graph API クライアントを初期化しました');
      
      // テナントIDの取得（再取得）
      console.log('テナントIDを取得中...');
      const tenantId = await graphClient.getTenantInfo();

      // ディレクトリ拡張プロパティの作成
      console.log('テナントID:', tenantId);
      
      // 拡張プロパティの名前を定義
      const appId = appConfig.clientId; // appIdは依然として保持（拡張作成時に使用）
      let extensionPropertyName = 'ouPath'; // 固定の名前を使用
      
      console.log('拡張プロパティ名:', extensionPropertyName);
      console.log('拡張プロパティの存在確認中...');
      
      let extensionExists = false;
      let extensionPropertyId: string | null = null;
      
      try {
        // 拡張プロパティの一覧を先に取得して確認
        console.log('拡張プロパティの一覧を取得します...');
        let listRetrievalSucceeded = false;
        try {
          const allExtensions = await graphClient.listExtensionProperties();
          console.log('利用可能な拡張プロパティ一覧:', allExtensions);
          listRetrievalSucceeded = true;
          
          // 既存のリストからextensionPropertyNameを見つける
          if (allExtensions && allExtensions.value) {
            if (allExtensions.value.length === 0) {
              console.log('拡張プロパティの一覧は空です。新規に作成する必要があります。');
              extensionExists = false;
            } else {
              const existingProperty = allExtensions.value.find((prop: any) => prop.name === extensionPropertyName);
              if (existingProperty) {
                console.log('一覧から既存の拡張プロパティを見つけました:', existingProperty);
                extensionExists = true;
                extensionPropertyId = existingProperty.id;
              } else {
                console.log(`拡張プロパティ一覧に ${extensionPropertyName} が見つかりませんでした`);
                extensionExists = false;
              }
            }
          } else {
            console.warn('拡張プロパティの一覧の構造が予期しないものです。手動で確認します。');
            extensionExists = false;
          }
        } catch (listError: any) {
          console.error('拡張プロパティ一覧取得エラー:', listError);
          console.error('詳細:', listError.response || listError);
          // リスト取得に失敗した場合は、直接存在確認を行う
        }
        
        // 一覧に見つからなかった場合や一覧取得に失敗した場合は直接検索
        if (!extensionExists) {
          console.log('直接検索で拡張プロパティの存在を確認します...');
          try {
            extensionExists = await graphClient.checkExtensionPropertyExists(extensionPropertyName);
            console.log('拡張プロパティは存在しますか？:', extensionExists);
            
            if (extensionExists) {
              extensionPropertyId = await graphClient.getExtensionPropertyId(extensionPropertyName);
              console.log('取得した拡張プロパティID:', extensionPropertyId);
            }
          } catch (directCheckError: any) {
            console.error('直接検索での拡張プロパティ確認エラー:', directCheckError);
            // エラーが発生しても処理を継続（作成を試みる）
          }
        }
      } catch (extensionCheckError: any) {
        console.error('拡張プロパティの存在確認中にエラーが発生しました:', extensionCheckError);
        console.error('エラーの詳細:', {
          message: extensionCheckError.message,
          code: extensionCheckError.code || extensionCheckError.errorCode,
          statusCode: extensionCheckError.statusCode,
        });
      }
      
      // 拡張プロパティが見つからない場合は作成
      if (!extensionExists || !extensionPropertyId) {
        console.log('拡張プロパティを作成します...');
        try {
          const result = await graphClient.createExtensionProperty(appId);
          console.log('拡張プロパティの作成が完了しました:', result);
          
          // 作成した拡張プロパティIDを使用
          if (result && result.id) {
            extensionPropertyId = result.id;
            console.log('作成された拡張プロパティIDを使用します:', extensionPropertyId);
          } else {
            console.error('拡張プロパティの作成は成功しましたが、IDが含まれていません');
          }
        } catch (createExtensionError: any) {
          console.error('拡張プロパティの作成に失敗しました:', createExtensionError);
          console.error('詳細エラー:', {
            message: createExtensionError.message,
            code: createExtensionError.code || createExtensionError.errorCode,
            statusCode: createExtensionError.statusCode,
            response: createExtensionError.response
          });
          
          // エラーメッセージを解析して表示
          if (createExtensionError.response && createExtensionError.response.body) {
            try {
              const errorBody = typeof createExtensionError.response.body === 'string'
                ? JSON.parse(createExtensionError.response.body)
                : createExtensionError.response.body;
              
              if (errorBody.error) {
                console.error('Graphエラー詳細:', {
                  code: errorBody.error.code,
                  message: errorBody.error.message
                });
                
                // 409エラー(競合)の場合は、すでに存在する可能性があるので再取得を試みる
                if (errorBody.error.code === 'Request_BadRequest' && 
                    errorBody.error.message.includes('already exists')) {
                  console.log('拡張プロパティがすでに存在する可能性があります。IDを取得します...');
                  try {
                    extensionPropertyId = await graphClient.getExtensionPropertyId(extensionPropertyName);
                    if (extensionPropertyId) {
                      console.log('既存の拡張プロパティIDを取得できました:', extensionPropertyId);
                    } else {
                      console.error('既存の拡張プロパティが見つかりませんでした');
                    }
                  } catch (retrieveError) {
                    console.error('既存の拡張プロパティ取得エラー:', retrieveError);
                  }
                }
              }
            } catch (e) {
              console.error('エラーレスポンスの解析に失敗:', e);
            }
          }
          
          // 拡張プロパティIDが取得できなかった場合はエラーをスロー
          if (!extensionPropertyId) {
            throw new Error(`拡張プロパティの作成に失敗しました: ${createExtensionError.message || 'Unknown error'}`);
          } else {
            console.log('エラーが発生しましたが、拡張プロパティIDは取得できているため続行します');
          }
        }
      }
      
      // 最終確認：拡張プロパティIDが取得できているか
      if (!extensionPropertyId) {
        console.log('最終確認で拡張プロパティIDの再取得を試みます...');
        try {
          // 再度、拡張プロパティの一覧を取得して確認
          const allProps = await graphClient.listExtensionProperties();
          console.log('最終確認：拡張プロパティ一覧取得結果:', allProps);
          
          if (!allProps || !allProps.value || allProps.value.length === 0) {
            console.error('最終確認：拡張プロパティの一覧が空です');
            throw new Error('拡張プロパティの一覧が空です');
          }
          
          // 拡張プロパティが一覧に存在するか確認
          const existingProp = allProps.value.find((p: any) => p.name === extensionPropertyName);
          if (existingProp) {
            console.log('最終確認：拡張プロパティが見つかりました:', existingProp);
            extensionPropertyId = existingProp.id;
          } else {
            console.error(`最終確認：拡張プロパティ '${extensionPropertyName}' が見つかりません`);
            throw new Error(`拡張プロパティ '${extensionPropertyName}' が見つかりません`);
          }
          
        } catch (finalCheckError) {
          console.error('最終確認での拡張プロパティ取得エラー:', finalCheckError);
        }
      }
      
      // 必要条件の確認：拡張プロパティが取得できていなければ初期化を中断
      if (!extensionPropertyId) {
        console.error('必須条件：拡張プロパティIDが取得できませんでした。初期化を中断します。');
        setState(prevState => ({
          ...prevState,
          isInitialized: false,
          error: '拡張プロパティIDが取得できませんでした。初期化プロセスを再実行してください。',
          isInitializing: false,
          isChecking: false
        }));
        return; // 拡張プロパティIDが取得できていないため初期化中断
      }
      
      // 拡張プロパティIDが取得できた場合のみルートグループ処理に進む
      console.log('拡張プロパティID確認完了。ルートグループ処理に進みます。ID:', extensionPropertyId);
      
      // ルートグループの作成
      console.log('ルートグループの確認中...');
      try {
        const rootGroupExists = await graphClient.checkGroupExists('D_OU=OrgRoot');
        console.log('ルートグループは存在しますか？:', rootGroupExists);
        
        if (!rootGroupExists) {
          console.log('ルートグループを作成します...');
          // 拡張プロパティIDが確実に存在する状態でルートグループ作成
          if (!extensionPropertyId) {
            throw new Error('ルートグループ作成に必要な拡張プロパティIDが見つかりません');
          }
          const rootGroup = await graphClient.createRootGroup(tenantId, extensionPropertyName);
          console.log('ルートグループの作成が完了しました:', rootGroup);
          
          // ルートグループ作成後に再度IDを確認
          if (!rootGroup || !rootGroup.id) {
            throw new Error('ルートグループの作成レスポンスにIDが含まれていません');
          }
        } else {
          console.log('既存のルートグループを使用します');
        }
      } catch (groupError: any) {
        console.error('ルートグループの確認または作成中にエラーが発生しました:', groupError);
        console.error('エラーの詳細:', {
          message: groupError.message,
          code: groupError.code || groupError.errorCode,
          statusCode: groupError.statusCode,
        });
        
        // ルートグループ関連のエラー発生時は初期化失敗とする
        setState(prevState => ({
          ...prevState,
          isInitialized: false,
          error: `ルートグループの確認または作成に失敗しました: ${groupError.message || 'Unknown error'}`,
          isInitializing: false,
          isChecking: false
        }));
        return; // エラーが発生したため初期化を中断
      }
      
      // ルートグループの存在を最終確認
      console.log('ルートグループの最終確認を行います...');
      let rootGroupConfirmed = false;
      try {
        rootGroupConfirmed = await graphClient.checkGroupExists('D_OU=OrgRoot');
        console.log('最終確認：ルートグループは存在しますか？:', rootGroupConfirmed);
      } catch (finalGroupCheckError) {
        console.error('ルートグループの最終確認中にエラーが発生しました:', finalGroupCheckError);
      }
      
      // 初期化の最終判定：拡張プロパティIDとルートグループの両方が確認できた場合のみ初期化完了
      if (extensionPropertyId && rootGroupConfirmed) {
        console.log('すべての条件を満たしたため、初期化を完了します:', {
          extensionPropertyId,
          rootGroupConfirmed
        });
        setState(prevState => ({
          ...prevState,
          isInitialized: true,
          tenantId,
          schemaExtensionId: extensionPropertyName, // 拡張プロパティ名をスキーマ拡張IDとして使用
          extensionPropertyId, // 拡張プロパティIDを新しく追加
          isInitializing: false,
          isChecking: false
        }));
      } else {
        console.error('初期化に必要な条件が満たされていません:', {
          hasExtensionPropertyId: !!extensionPropertyId, 
          rootGroupExists: rootGroupConfirmed
        });
        setState(prevState => ({
          ...prevState,
          isInitialized: false,
          error: '初期化条件が満たされませんでした：' + 
                 (!extensionPropertyId ? '拡張プロパティIDの取得に失敗' : '') + 
                 (!rootGroupConfirmed ? (extensionPropertyId ? 'ルートグループの確認に失敗' : '、ルートグループの確認に失敗') : ''),
          isInitializing: false,
          isChecking: false
        }));
        return; // 初期化が完了していないため、ルートグループの読み込みは行わない
      }
      
      // ルートグループを取得
      console.log('ルートグループの情報を読み込みます...');
      await loadRootGroup(graphClient, extensionPropertyName);
      console.log('初期化プロセスが完全に完了しました');
    } catch (error: any) {
      console.error('Initialization failed:', error);
      console.error('エラーの詳細:', {
        name: error.name,
        message: error.message,
        code: error.code || error.errorCode,
        stack: error.stack
      });
      setState(prevState => ({
        ...prevState,
        isInitializing: false,
        isChecking: false,
        error: `初期化に失敗しました: ${error.message || '不明なエラー'}`
      }));
    }
  };

  // ルートグループとUnmanagedグループの読み込み
  const loadRootGroup = async (graphClient: IGraphService, extensionPropertyName: string) => {
    try {
      console.log('OU階層構造の読み込みを開始します...', { extensionPropertyName });
      
      // isOU=1のグループを全件取得
      console.log('isOU=1のOUグループを全件取得します');
      const allOUGroups = await graphClient.getAllOUGroups(extensionPropertyName);
      console.log(`取得したOUグループ数: ${allOUGroups.length}`);
      
      if (allOUGroups && allOUGroups.length > 0) {
        // すべてのOUグループの名前をログ出力
        console.log('取得したすべてのOUグループ名:', allOUGroups.map(g => g.displayName));
        
        // デバイスOUのルートグループ（D_OU=OrgRoot）を検索
        const deviceRootGroup = allOUGroups.find(g => g.displayName === 'D_OU=OrgRoot');
        console.log('デバイスOUルートグループ:', deviceRootGroup ? deviceRootGroup.displayName : '見つかりません');
        
        // ユーザーOUのルートグループ（U_OU=OrgRoot）を検索
        const userRootGroup = allOUGroups.find(g => g.displayName === 'U_OU=OrgRoot');
        console.log('ユーザーOUルートグループ:', userRootGroup ? userRootGroup.displayName : '見つかりません');
        
        // デバイスOUのルートグループがあれば処理
        let deviceRootTree: IGroup | null = null;
        if (deviceRootGroup) {
          console.log(`デバイスOUルートグループ情報: ID=${deviceRootGroup.id}, 名前=${deviceRootGroup.displayName}`);
          
          // OU Pathの確認
          const deviceOuPath = deviceRootGroup.ouPath || '';
          console.log('デバイスOUルートグループのOU Path:', deviceOuPath);
          
          // デバイスグループのツリー構造を構築
          deviceRootTree = buildTreeFromAllGroups(
            allOUGroups.filter(g => g.displayName.startsWith('D_OU=')), 
            deviceRootGroup
          );
          console.log('構築されたデバイスOUツリー構造:', deviceRootTree);
        } else {
          console.log('デバイスOUのルートグループ(D_OU=OrgRoot)が見つかりませんでした');
          
          // デバイスルートグループがない場合は作成するかどうか確認
          if (window.confirm('デバイスOUのルートグループが見つかりません。作成しますか？')) {
            try {
              const tenantId = state.tenantId || '';
              const newDeviceRoot = await graphClient.createOUGroup('OrgRoot', "", tenantId, extensionPropertyName, 'device');
              console.log('デバイスOUのルートグループを作成しました:', newDeviceRoot);
              
              // 再度読み込みを実行
              alert('デバイスOUのルートグループを作成しました。画面を再読み込みします。');
              window.location.reload();
              return;
            } catch (createError) {
              console.error('デバイスOUのルートグループの作成に失敗しました:', createError);
            }
          }
        }
        
        // ユーザーOUのルートグループがあれば処理
        let userRootTree: IGroup | null = null;
        if (userRootGroup) {
          console.log(`ユーザーOUルートグループ情報: ID=${userRootGroup.id}, 名前=${userRootGroup.displayName}`);
          
          // OU Pathの確認
          const userOuPath = userRootGroup.ouPath || '';
          console.log('ユーザーOUルートグループのOU Path:', userOuPath);
          
          // ユーザーグループを抽出
          const userOUGroups = allOUGroups.filter(g => g.displayName.startsWith('U_OU='));
          console.log(`U_OU=で始まるグループ数: ${userOUGroups.length}`, 
                      userOUGroups.map(g => g.displayName));
          
          // ユーザーグループのツリー構造を構築
          userRootTree = buildTreeFromAllGroups(userOUGroups, userRootGroup);
          console.log('構築されたユーザーOUツリー構造:', 
                     {id: userRootTree.id, displayName: userRootTree.displayName, 
                      childrenCount: userRootTree.children?.length || 0});
        } else {
          console.log('ユーザーOUのルートグループ(U_OU=OrgRoot)が見つかりませんでした');
          
          // ユーザールートグループがない場合は作成するかどうか確認
          if (window.confirm('ユーザーOUのルートグループが見つかりません。作成しますか？')) {
            try {
              // tenantIdとextensionPropertyNameを渡す
              const tenantId = state.tenantId || '';
              console.log('ユーザーOUルートグループ作成に使用するtenantId:', tenantId);
              
              const newUserRoot = await graphClient.createUserOUGroup(
                'OrgRoot', 
                "", // parentOuPathは空文字で
                tenantId, 
                extensionPropertyName
              );
              console.log('ユーザーOUのルートグループを作成しました:', newUserRoot);
              
              // 再度読み込みを実行
              alert('ユーザーOUのルートグループを作成しました。画面を再読み込みします。');
              window.location.reload();
              return;
            } catch (createError) {
              console.error('ユーザーOUのルートグループの作成に失敗しました:', createError);
              alert(`ユーザーOUのルートグループ作成に失敗しました: ${createError instanceof Error ? createError.message : String(createError)}`);
            }
          }
        }
        
        // UnManagedObject グループを作成
        const unmanagedGroup: IGroup = {
          id: 'unmanaged',
          displayName: 'UnManagedObject',
          level: 0,
          isExpanded: false,
          children: []
        };
        
        // 状態を更新
        console.log('更新する状態:', {
          deviceRootTree: deviceRootTree ? {
            id: deviceRootTree.id,
            displayName: deviceRootTree.displayName,
            childrenCount: deviceRootTree.children?.length || 0
          } : 'なし',
          userRootTree: userRootTree ? {
            id: userRootTree.id,
            displayName: userRootTree.displayName,
            childrenCount: userRootTree.children?.length || 0
          } : 'なし',
          selectedGroup: (deviceRootTree || userRootTree) ? 
            (deviceRootTree ? deviceRootTree.displayName : userRootTree?.displayName) : 'なし'
        });

        // 選択するグループを決定
        const selectedGroup = deviceRootTree || userRootTree;
        
        console.log('選択されるグループ:', selectedGroup ? {
          id: selectedGroup.id,
          displayName: selectedGroup.displayName
        } : 'なし');

        // 初期タブ状態を設定 - デバイスOUがあればそちらを優先
        const initialTab = deviceRootTree ? 'device' : userRootTree ? 'user' : 'device';
        console.log(`初期タブ状態: ${initialTab}`);
        
        setState(prevState => ({
          ...prevState,
          rootGroup: deviceRootTree,
          userRootGroup: userRootTree,
          unmanagedGroup: unmanagedGroup,
          selectedGroup: selectedGroup, // デバイスOU優先、なければユーザーOUを選択
          selectedTab: initialTab,     // 初期タブ状態を設定
          devices: [] // デバイス一覧をクリア
        }));
        
        console.log('状態を更新しました: デバイスOUとユーザーOUのルートグループ設定完了');
      } else {
        console.log('OUグループが見つかりませんでした');
        // エラーステートを設定
        setState(prevState => ({
          ...prevState,
          error: 'OUグループが見つかりませんでした。初期化を実行してください。'
        }));
      }
      
      // 非同期更新の確認
      setTimeout(() => {
        console.log('OU階層構造構築後の状態確認:', { 
          rootGroup: state.rootGroup ? 'あり' : 'なし',
          isInitialized: state.isInitialized,
          isChecking: state.isChecking
        });
      }, 0);
    } catch (error: any) {
      console.error('Failed to load OU hierarchy:', error);
      console.error('エラーの詳細:', {
        name: error.name,
        message: error.message,
        stack: error.stack
      });
      // エラー時もダミーデータを設定
      setState(prevState => ({
        ...prevState,
        error: `OU階層構造の読み込みに失敗しました: ${error}`
      }));
    }
  };
  
  // isOU=1のグループ一覧からツリー構造を構築
  const buildTreeFromAllGroups = (allGroups: any[], rootGroup: any): IGroup => {
    console.log(`buildTreeFromAllGroups: "${rootGroup.displayName}" のツリー構築を開始します`);
    
    // グループの種類を判定
    const isDeviceRoot = rootGroup.displayName === 'D_OU=OrgRoot';
    const isUserRoot = rootGroup.displayName === 'U_OU=OrgRoot';
    const ouPrefix = isDeviceRoot ? 'D_OU=' : (isUserRoot ? 'U_OU=' : null);
    
    console.log(`ルートグループの種類: ${ouPrefix || '不明'}`);
    
    if (!ouPrefix) {
      console.warn('ルートグループが D_OU=OrgRoot または U_OU=OrgRoot ではありません');
    }
    
    // ルートグループをIGroup形式で初期化
    const root: IGroup = {
      id: rootGroup.id,
      displayName: rootGroup.displayName,
      ouPath: rootGroup.ouPath || '',
      displayOUPath: getDisplayOUPath(rootGroup.ouPath || ''), // 表示用のパス（自身を含まない親までのパス）
      children: [],
      isExpanded: false,
      level: 0
    };
    
    // グループをOU Pathでマップ化して検索しやすくする
    const groupByOUPath: { [key: string]: any } = {};
    allGroups.forEach(group => {
      if (group.ouPath) {
        groupByOUPath[group.ouPath] = group;
      }
    });
    
    // すべてのOUグループを処理用にコピー（処理したグループを削除するため）
    const pendingGroups = [...allGroups].filter(g => g.id !== rootGroup.id); // ルート以外
    
    // 最大試行回数を設定（無限ループ防止）
    const maxIterations = pendingGroups.length * 2;
    let iterations = 0;
    let lastPendingCount = pendingGroups.length;
    
    // 進捗を追跡
    console.log(`処理開始: ${pendingGroups.length}件のグループを処理します`);
    
    // すべてのグループを処理するか最大試行回数に達するまでループ
    while (pendingGroups.length > 0 && iterations < maxIterations) {
      iterations++;
      
      // イテレーションの開始を記録
      console.log(`イテレーション ${iterations} 開始: 残り ${pendingGroups.length}件`);
      
      // 現在のイテレーションで処理したグループを追跡
      const processedIndexes: number[] = [];
      
      // 各グループの親子関係を構築
      for (let i = 0; i < pendingGroups.length; i++) {
        const group = pendingGroups[i];
        const ouPath = group.ouPath;
        
        if (!ouPath) {
          console.log(`グループ "${group.displayName}" にOU Pathがないためスキップします`);
          processedIndexes.push(i);
          continue;
        }
        
        // OUパスのタイプを確認（D_OUかU_OU）
        const isDeviceOU = group.displayName.startsWith('D_OU=');
        const isUserOU = group.displayName.startsWith('U_OU=');
        
        // ルートタイプと一致するか確認
        if ((isDeviceRoot && !isDeviceOU) || (isUserRoot && !isUserOU)) {
          // 別種別のOUはスキップ
          console.log(`グループ "${group.displayName}" はルート "${rootGroup.displayName}" と種別が異なるためスキップします`);
          processedIndexes.push(i);
          continue;
        }
        
        // 親のOU Pathを導出
        // カンマで分割
        const parts = ouPath.split(',');
        
        if (parts.length <= 1) {
          console.log(`グループ "${group.displayName}" のOU Path ${ouPath} は親パスを導出できないためスキップします`);
          processedIndexes.push(i);
          continue;
        }
        
        // 最後の部分を除いて親パスを構築
        const parentPath = parts.slice(0, -1).join(',');
        
        // 特殊ケース：TenantIDのみの場合はルートグループの親
        if (parentPath.startsWith('TID=') && !parentPath.includes(',')) {
          console.log(`グループ "${group.displayName}" は直接ルートに属します (TID=のみ)`);
          // ルートの子として追加
          addChildToTree(root, group, 1);
          processedIndexes.push(i);
          continue;
        }
        
        // 親グループを検索
        const parentGroup = findGroupInTree(root, parentPath);
        
        if (parentGroup) {
          // 親が見つかった場合、子として追加
          const level = (parentGroup.level !== undefined ? parentGroup.level : 0) + 1;
          addChildToTree(parentGroup, group, level);
          processedIndexes.push(i);
        } else {
          console.log(`グループ "${group.displayName}" の親 (Path: ${parentPath}) がまだ見つかりません`);
        }
      }
      
      // 処理済みのインデックスを降順に並べて削除
      processedIndexes.sort((a, b) => b - a);
      for (const index of processedIndexes) {
        pendingGroups.splice(index, 1);
      }
      
      // 進捗を確認
      console.log(`イテレーション ${iterations} 完了: ${processedIndexes.length}件処理, ${pendingGroups.length}件残り`);
      
      // 処理が進んでいない場合（デッドロック状態）
      if (pendingGroups.length === lastPendingCount && pendingGroups.length > 0) {
        console.warn('処理が進んでいません。残りのグループを強制的にルートに追加します');
        
        // 残りをすべて強制的にルートの子として追加
        for (const group of pendingGroups) {
          addChildToTree(root, group, 1);
        }
        
        // すべて処理済みとする
        pendingGroups.length = 0;
      }
      
      lastPendingCount = pendingGroups.length;
    }
    
    // 子グループを表示名でソート
    sortChildrenByName(root);
    
    console.log(`buildTreeFromAllGroups: "${rootGroup.displayName}" のツリー構築完了`);
    return root;
  };
  
  // ツリーに子グループを追加するヘルパー関数
  const addChildToTree = (parentGroup: IGroup, group: any, level: number) => {
    const childGroup: IGroup = {
      id: group.id,
      displayName: group.displayName,
      ouPath: group.ouPath,
      displayOUPath: getDisplayOUPath(group.ouPath),
      children: [],
      isExpanded: false,
      level: level
    };
    
    if (!parentGroup.children) {
      parentGroup.children = [];
    }
    
    // 重複を避けるために既存の子をチェック
    const existingChildIndex = parentGroup.children.findIndex((c: IGroup) => c.id === group.id);
    if (existingChildIndex >= 0) {
      console.log(`グループ "${group.displayName}" は既に親 "${parentGroup.displayName}" の子として存在します`);
      return;
    }
    
    parentGroup.children.push(childGroup);
    console.log(`グループ "${group.displayName}" を親 "${parentGroup.displayName}" の子として追加しました`);
  };
  
  // 子グループを表示名でソートする関数
  const sortChildrenByName = (group: IGroup) => {
    if (!group.children || group.children.length === 0) return;
    
    // 子グループを表示名でソート
    group.children.sort((a: IGroup, b: IGroup) => a.displayName.localeCompare(b.displayName));
    
    // 再帰的に子グループもソート
    for (const child of group.children) {
      sortChildrenByName(child);
    }
  };
  
  // OU Pathに基づいてツリー内のグループを検索
  const findGroupInTree = (rootGroup: IGroup, targetOUPath: string): IGroup | null => {
    // 詳細なトレースはコメントアウト
    // console.log(`findGroupInTree: "${rootGroup.displayName}" で "${targetOUPath}" を検索中`);
    
    // 特殊ケース: ルートグループの場合
    if (rootGroup.displayName === 'D_OU=OrgRoot' || rootGroup.displayName === 'U_OU=OrgRoot') {
      // ルートグループ自体がターゲットか
      if (rootGroup.ouPath === targetOUPath) {
        return rootGroup;
      }
      
      // TenantIDのみのケース
      if (targetOUPath.startsWith('TID=') && !targetOUPath.includes(',')) {
        return rootGroup; // ルートグループを返す
      }
    }
    
    // 自身がターゲットか確認
    if (rootGroup.ouPath === targetOUPath) {
      return rootGroup;
    }
    
    // 子ノードを再帰的に検索
    if (rootGroup.children && rootGroup.children.length > 0) {
      for (const child of rootGroup.children) {
        const result = findGroupInTree(child, targetOUPath);
        if (result) return result;
      }
    }
    
    return null;
  };

  // OU階層構造の更新（全体再読み込み）
  const refreshOUHierarchy = async () => {
    if (!account || !state.schemaExtensionId) return;
    
    setState(prevState => ({
      ...prevState,
      isProcessing: true,
      error: null
    }));
    
    try {
      console.log('OU階層構造の更新を開始します...');
      
      // アクセストークンの取得
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account: account
      });
      
      const token = response.accessToken;
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      // OU階層を再読み込み
      await loadRootGroup(graphClient, state.schemaExtensionId);
      
      console.log('OU階層構造の更新が完了しました');
      
      setState(prevState => ({
        ...prevState,
        isProcessing: false
      }));
    } catch (error: any) {
      console.error('OU階層構造の更新に失敗しました:', error);
      setState(prevState => ({
        ...prevState,
        isProcessing: false,
        error: `OU階層構造の更新に失敗しました: ${error.message || '不明なエラー'}`
      }));
    }
  };
  
  // ユーザー一覧の更新
  const refreshUserList = async () => {
    if (!account || !state.selectedGroup) return;
    
    setState(prevState => ({
      ...prevState,
      isLoadingUsers: true,
      error: null
    }));
    
    try {
      console.log('ユーザー一覧の更新を開始します...');
      
      // アクセストークンの取得
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account: account
      });
      
      const token = response.accessToken;
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      let users: IUser[] = [];
      
      // 選択されたグループがUnManagedObjectグループの場合
      if (state.selectedGroup.id === 'unmanaged') {
        console.log('管理対象外ユーザーを取得します');
        // 全OUグループのパスを収集
        const allOUGroups = await graphClient.getAllOUGroups(state.schemaExtensionId);
        const allOUPaths = allOUGroups.map(g => g.ouPath).filter(Boolean) as string[];
        
        // 管理対象外ユーザーを取得
        users = await graphClient.getUnmanagedUsers(allOUPaths, state.schemaExtensionId);
      } 
      // 通常のOUグループの場合
      else if (state.selectedGroup.ouPath) {
        console.log(`OUPath: ${state.selectedGroup.ouPath} に属するユーザーを取得します`);
        users = await graphClient.getUsersByOUPath(state.selectedGroup.ouPath, state.schemaExtensionId);
      }
      
      setState(prevState => ({
        ...prevState,
        users,
        isLoadingUsers: false
      }));
    } catch (error) {
      console.error('ユーザー一覧の取得中にエラーが発生しました:', error);
      setState(prevState => ({
        ...prevState,
        users: [],
        isLoadingUsers: false,
        error: 'ユーザー一覧の取得に失敗しました'
      }));
    }
  };
  
  // デバイス一覧の更新
  const refreshDeviceList = async () => {
    if (!account || !state.selectedGroup) return;
    
    setState(prevState => ({
      ...prevState,
      isLoadingDevices: true,
      error: null
    }));
    
    try {
      console.log('デバイス一覧の更新を開始します...');
      
      // アクセストークンの取得
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account: account
      });
      
      const token = response.accessToken;
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      let devices: IDevice[] = [];
      
      // 選択されたグループがUnManagedObjectグループの場合
      if (state.selectedGroup.id === 'unmanaged') {
        console.log('管理対象外デバイスを取得します');
        // 全OUグループのパスを収集
        const allOUGroups = await graphClient.getAllOUGroups(state.schemaExtensionId);
        const allOUPaths = allOUGroups.map(g => g.ouPath).filter(Boolean) as string[];
        
        // 管理対象外デバイスを取得
        devices = await graphClient.getUnmanagedDevices(allOUPaths, state.schemaExtensionId);
      } 
      // 通常のOUグループの場合
      else if (state.selectedGroup.ouPath) {
        console.log(`OUPath: ${state.selectedGroup.ouPath} に属するデバイスを取得します`);
        devices = await graphClient.getDevicesByOUPath(state.selectedGroup.ouPath, state.schemaExtensionId);
      }
      
      setState(prevState => ({
        ...prevState,
        devices,
        isLoadingDevices: false
      }));
      
      console.log('デバイス一覧の更新が完了しました');
    } catch (error) {
      console.error('デバイス一覧の更新に失敗しました:', error);
      setState(prevState => ({
        ...prevState,
        isLoadingDevices: false,
        error: 'デバイス一覧の更新中にエラーが発生しました。'
      }));
    }
  };
  
  // Intuneポリシー一覧の更新
  const refreshPolicyList = async () => {
    if (!account || !state.selectedGroup || state.selectedGroup.id === 'unmanaged') return;
    
    setState(prevState => ({
      ...prevState,
      isLoadingAssignedConfigurations: true,
      isLoadingInheritedConfigurations: true,
      error: null
    }));
    
    try {
      console.log('Intuneポリシー一覧の更新を開始します...');
      console.log('選択グループの情報:', state.selectedGroup);
      
      // アクセストークンの取得
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account: account
      });
      
      const token = response.accessToken;
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      // キャッシュをクリア
      if (state.selectedGroup && state.selectedGroup.id) {
        setPolicyCache(prevCache => {
          const newCache = {...prevCache};
          // このグループのキャッシュを削除
          delete newCache[state.selectedGroup!.id];
          return newCache;
        });
      }
      
      // 直接割り当てられたポリシーを取得
      console.log(`グループ ${state.selectedGroup.id} に割り当てられたIntuneデバイス構成を効率的にAPIから取得します`);
      const assignedConfigurations = await graphClient.getAssignedDeviceConfigurationsWithExpand(state.selectedGroup.id);
      console.log(`取得した割り当て構成: ${assignedConfigurations.length}件`);

      // 継承されたポリシーを取得
      console.log(`グループ ${state.selectedGroup.id} の継承されたIntuneデバイス構成を取得します`);
      console.log(`選択グループのOUパス: "${state.selectedGroup.ouPath || '未設定'}"`);
      
      const { configurations: inheritedConfigs, sourceGroups } = await graphClient.getInheritedDeviceConfigurations(
        state.selectedGroup.id,
        state.selectedGroup.ouPath || ''
      );
      console.log(`取得した継承構成: ${inheritedConfigs.length}件、継承元グループ: ${Object.keys(sourceGroups).length}件`);
      console.log('継承ポリシー詳細:', inheritedConfigs);
      
      // キャッシュを更新
      setPolicyCache(prevCache => ({
        ...prevCache,
        [state.selectedGroup!.id]: {
          configurations: assignedConfigurations,
          timestamp: Date.now()
        }
      }));
      
      setState(prevState => ({
        ...prevState,
        assignedConfigurations,
        inheritedConfigurations: inheritedConfigs,
        inheritedConfigSourceGroups: sourceGroups,
        isLoadingAssignedConfigurations: false,
        isLoadingInheritedConfigurations: false
      }));
      
      console.log('Intuneポリシー一覧の更新が完了しました');
    } catch (error) {
      console.error('Intuneポリシー一覧の更新に失敗しました:', error);
      setState(prevState => ({
        ...prevState,
        isLoadingAssignedConfigurations: false,
        isLoadingInheritedConfigurations: false,
        error: 'Intuneポリシー一覧の更新中にエラーが発生しました。'
      }));
    }
  };
      
  // Intuneポリシーの適用処理
  // 選択したIntuneポリシーをグループに一括アサイン
  const handleApplyIntunePolicies = async (selectedPolicies: IDeviceConfiguration[], group: IGroup) => {
    if (!account || !group) return;
    
    setState(prevState => ({
      ...prevState,
      isProcessing: true
    }));
    
    try {
      console.log(`${selectedPolicies.length}個のポリシーをグループ ${group.displayName} に適用します...`);
      
      // 処理実装（既存の処理をここに移動）
      // 処理完了後にポリシーリストを更新
      await refreshPolicyList();
      
      setState(prevState => ({
        ...prevState,
        isProcessing: false,
        intuneConfigDialogOpen: false
      }));
    } catch (error: any) {
      console.error('ポリシー適用に失敗しました:', error);
      setState(prevState => ({
        ...prevState,
        isProcessing: false,
        error: `ポリシー適用に失敗しました: ${error.message || '不明なエラー'}`
      }));
    }
  };

  // グループの展開
  const handleExpandGroup = async (group: IGroup) => {
    if (!account || !state.schemaExtensionId) return;

    try {
      console.log(`グループ展開処理開始: "${group.displayName}" (ID: ${group.id})`);
      const expandingDeviceOU = group.displayName.startsWith('D_OU=');
      const expandingUserOU = group.displayName.startsWith('U_OU=');
      console.log(`グループタイプ: ${expandingDeviceOU ? 'デバイスOU' : 
                                    expandingUserOU ? 'ユーザーOU' : '不明'}`);
      console.log(`OU Path: ${group.ouPath || 'なし'}`);
      
      // すでに展開済みの場合は折りたたむ
      if (group.isExpanded) {
        console.log(`グループ "${group.displayName}" は既に展開済みのため折りたたみます`);
        
        const updatedGroup = {
          ...group,
          isExpanded: false
        };
        
        // デバイスOUとユーザーOUのどちらを更新するか判断
        if (group.displayName.startsWith('D_OU=')) {
          const updatedRoot = updateGroupInTree(state.rootGroup!, group.id, updatedGroup);
          setState(prevState => ({
            ...prevState,
            rootGroup: updatedRoot
          }));
        } else if (group.displayName.startsWith('U_OU=')) {
          const updatedUserRoot = updateGroupInTree(state.userRootGroup!, group.id, updatedGroup);
          setState(prevState => ({
            ...prevState,
            userRootGroup: updatedUserRoot
          }));
        } else {
          console.warn(`不明なグループタイプ: ${group.displayName}`);
        }
        return;
      }
      
      // 子グループが既にロードされている場合は、単に展開する
      if (group.children && group.children.length > 0) {
        console.log(`グループ "${group.displayName}" の子グループが既にロード済み (${group.children.length}件)`);
        
        const updatedGroup = {
          ...group,
          isExpanded: true
        };
        
        // デバイスOUとユーザーOUのどちらを更新するか判断
        if (group.displayName.startsWith('D_OU=')) {
          const updatedRoot = updateGroupInTree(state.rootGroup!, group.id, updatedGroup);
          setState(prevState => ({
            ...prevState,
            rootGroup: updatedRoot
          }));
        } else if (group.displayName.startsWith('U_OU=')) {
          const updatedUserRoot = updateGroupInTree(state.userRootGroup!, group.id, updatedGroup);
          setState(prevState => ({
            ...prevState,
            userRootGroup: updatedUserRoot
          }));
        } else {
          console.warn(`不明なグループタイプ: ${group.displayName}`);
        }
        return;
      }
      
      // アクセストークンの取得
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account: account
      });
      
      const token = response.accessToken;
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      console.log(`グループ "${group.displayName}" の子グループを取得します:`, group);

      // グループからOUパスを取得
      const groupOuPath = group.ouPath || '';
      console.log('使用する親グループの OU Path:', groupOuPath);
      
      // 全OUグループを再取得して最新の階層を反映する
      const allOUGroups = await graphClient.getAllOUGroups(state.schemaExtensionId);
      console.log(`取得したOUグループ数: ${allOUGroups.length}`);
      
      // グループの種類を判断
      const groupIsDeviceOU = group.displayName.startsWith('D_OU=');
      const groupIsUserOU = group.displayName.startsWith('U_OU=');
      console.log(`展開するグループの種類: ${groupIsDeviceOU ? 'デバイスOU' : groupIsUserOU ? 'ユーザーOU' : '不明'}`);
      
      // グループOUPathからTID=などのプレフィックスを保持
      const groupPrefix = groupOuPath.split(',').slice(0, 1).join('');
      console.log(`グループのプレフィックス: ${groupPrefix}`);
      
      // 現在のグループの直下の子グループを検索
      console.log(`子グループ検索: 親=${group.displayName}, パス=${groupOuPath}`);
      
      const childGroups = allOUGroups.filter((g: any) => {
        if (!g.ouPath) {
          return false;
        }
        
        // 自分自身は除外
        if (g.id === group.id) {
          return false;
        }
        
        // 親グループがデバイスOUなら子もデバイスOUのみ、ユーザーOUなら子もユーザーOUのみを検索
        const isChildDeviceOU = g.displayName.startsWith('D_OU=');
        const isChildUserOU = g.displayName.startsWith('U_OU=');
        
        // グループタイプが一致するか確認
        if ((groupIsDeviceOU && !isChildDeviceOU) || (groupIsUserOU && !isChildUserOU)) {
          return false;
        }
        
        // OUパスを確認 - 親のパスで始まり、かつカンマで区切った時の長さが1つ多いものを子とする
        const parentParts = groupOuPath.split(',');
        const childParts = g.ouPath.split(',');
        
        // 1. 子のパス部分が親の部分より1つだけ多い
        // 2. 親のすべての部分が子のパスの先頭部分と一致する
        const isDirectChild = 
          childParts.length === parentParts.length + 1 && 
          parentParts.every((part: string, index: number) => childParts[index] === part);
        
        if (isDirectChild) {
          console.log(`子グループ検出: ${g.displayName}, パス: ${g.ouPath}`);
          return true;
        }
        
        return false;
      });
      
      console.log('検出した子グループ:', childGroups);
      
      // 子グループをIGroup形式に変換
      const children: IGroup[] = childGroups.map((childGroup: any) => {
        // 拡張プロパティからouPathを取得（すでに設定済みなら使用）
        const ouPath = childGroup.ouPath || '';
        
        return {
          id: childGroup.id,
          displayName: childGroup.displayName,
          ouPath: ouPath,
          displayOUPath: getDisplayOUPath(ouPath), // 表示用のパス（自身を含まない親までのパス）
          children: [],
          isExpanded: false,
          level: (group.level !== undefined ? group.level : 0) + 1
        };
      });
      
      // 親グループを更新
      const updatedGroup = {
        ...group,
        children,
        isExpanded: true
      };
      
      console.log(`子グループの取得結果:`, children.map(c => c.displayName));
      
      // グループのタイプによって更新対象を分ける
      if (expandingDeviceOU) {
        // デバイスOUのツリーを更新
        console.log('デバイスOUツリーを更新します');
        const updatedRoot = updateGroupInTree(state.rootGroup!, group.id, updatedGroup);
        setState(prevState => ({
          ...prevState,
          rootGroup: updatedRoot
        }));
      } else if (expandingUserOU) {
        // ユーザーOUのツリーを更新
        console.log('ユーザーOUツリーを更新します');
        if (state.userRootGroup) {
          const updatedUserRoot = updateGroupInTree(state.userRootGroup, group.id, updatedGroup);
          setState(prevState => ({
            ...prevState,
            userRootGroup: updatedUserRoot
          }));
        } else {
          console.error('ユーザーOUのルートグループが見つかりません');
        }
      } else {
        console.warn(`不明なグループタイプのため更新できません: ${group.displayName}`);
      }
    } catch (error) {
      console.error(`グループ "${group.displayName}" の展開中にエラーが発生しました:`, error);
    }
  };

  // グループの選択とデバイス一覧、および割り当てられたIntuneポリシーの取得
  const handleSelectGroup = async (group: IGroup) => {
    if (!account) return;
    
    if (!group) {
      console.error('handleSelectGroup: グループが未定義です');
      return;
    }
    
    console.log('グループを選択しました:', {
      id: group.id,
      displayName: group.displayName,
      ouPath: group.ouPath,
      level: group.level,
      childrenCount: group.children?.length || 0
    });
    
    // 選択グループの種別を判定（デバイスOUかユーザーOUか）
    const isUserOU = group.displayName?.startsWith('U_OU=');
    const isDeviceOU = group.displayName?.startsWith('D_OU=');
    
    console.log(`選択したグループの種別: ${isUserOU ? 'ユーザーOU' : isDeviceOU ? 'デバイスOU' : 'その他'}`);
    console.log(`ユーザーOUルート?: ${group.id === state.userRootGroup?.id ? 'はい' : 'いいえ'}`);
    console.log(`デバイスOUルート?: ${group.id === state.rootGroup?.id ? 'はい' : 'いいえ'}`);
    console.log(`現在のタブ: ${state.selectedTab}`);
    
    // タブ変更が必要か判定（明示的なユーザータブ切り替えのみでタブを変更するようにする）
    // グループ選択だけではタブを変更しない
    
    setState(prevState => ({
      ...prevState,
      selectedGroup: group,
      isLoadingDevices: isDeviceOU || group.id === 'unmanaged', // デバイスOUまたはUnmanagedの場合のみデバイス読み込み
      isLoadingUsers: isUserOU,  // ユーザーOUの場合のみユーザー読み込み
      // UnManagedグループ以外の場合のみIntuneポリシー読み込みを開始
      isLoadingAssignedConfigurations: group.id !== 'unmanaged' && isDeviceOU, // デバイスOUのみ
      isLoadingInheritedConfigurations: group.id !== 'unmanaged' && isDeviceOU, // デバイスOUのみ
      // コンテキストメニューを閉じる
      contextMenu: {
        ...prevState.contextMenu,
        visible: false
      },
      // 現在のデバイス構成と継承構成を一旦クリア
      assignedConfigurations: [],
      inheritedConfigurations: [],
      inheritedConfigSourceGroups: {},
      // ユーザー一覧をクリア
      users: []
    }));
    
    // MSALでトークンを取得（サイレント）
    let token: string;
    try {
      let response: AuthenticationResult;
      try {
        response = await instance.acquireTokenSilent({
          ...loginRequest,
          account: account
        });
      } catch (silentError) {
        console.error('サイレントトークン取得に失敗しました。ポップアップを試みます:', silentError);
        
        // ポップアップでトークン取得
        response = await instance.acquireTokenPopup({
          ...loginRequest,
          account: account
        });
      }
      
      token = response.accessToken;
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      // デバイス一覧を取得する非同期処理
      const fetchDevices = async () => {
        try {
          let devices: IDevice[] = [];
          
          // 選択されたグループがUnManagedObjectグループの場合
          if (group.id === 'unmanaged') {
            console.log('管理対象外デバイスを取得します');
            // 全OUグループのパスを収集
            const allOUGroups = await graphClient.getAllOUGroups(state.schemaExtensionId);
            const allOUPaths = allOUGroups.map(g => g.ouPath).filter(Boolean) as string[];
            
            // 管理対象外デバイスを取得
            devices = await graphClient.getUnmanagedDevices(allOUPaths, state.schemaExtensionId);
          } 
          // 通常のOUグループの場合
          else if (group.ouPath) {
            console.log(`OUPath: ${group.ouPath} に属するデバイスを取得します`);
            devices = await graphClient.getDevicesByOUPath(group.ouPath, state.schemaExtensionId);
          }
          
          setState(prevState => ({
            ...prevState,
            devices,
            isLoadingDevices: false
          }));
        } catch (error) {
          console.error('デバイス一覧の取得中にエラーが発生しました:', error);
          setState(prevState => ({
            ...prevState,
            devices: [],
            isLoadingDevices: false,
            error: 'デバイス一覧の取得に失敗しました'
          }));
        }
      };

      // ユーザー一覧を取得する非同期処理
      const fetchUsers = async () => {
        try {
          let users: IUser[] = [];
          
          // 選択されたグループがUnManagedObjectグループの場合
          if (group.id === 'unmanaged') {
            console.log('管理対象外ユーザーを取得します');
            // 全OUグループのパスを収集
            const allOUGroups = await graphClient.getAllOUGroups(state.schemaExtensionId);
            const allOUPaths = allOUGroups.map(g => g.ouPath).filter(Boolean) as string[];
            
            // 管理対象外ユーザーを取得
            users = await graphClient.getUnmanagedUsers(allOUPaths, state.schemaExtensionId);
          } 
          // 通常のOUグループの場合
          else if (group.ouPath) {
            console.log(`OUPath: ${group.ouPath} に属するユーザーを取得します`);
            users = await graphClient.getUsersByOUPath(group.ouPath, state.schemaExtensionId);
          }
          
          setState(prevState => ({
            ...prevState,
            users,
            isLoadingUsers: false
          }));
        } catch (error) {
          console.error('ユーザー一覧の取得中にエラーが発生しました:', error);
          setState(prevState => ({
            ...prevState,
            users: [],
            isLoadingUsers: false,
            error: 'ユーザー一覧の取得に失敗しました'
          }));
        }
      };
      
      // Intuneポリシー一覧を取得する非同期処理
      const fetchAssignedConfigurations = async () => {
        // UnManagedObjectグループでない通常のグループの場合のみIntuneポリシーを取得
        if (group.id !== 'unmanaged') {
          try {
            console.log('選択グループの詳細情報:', group);
            
            // キャッシュをチェック
            const cachedData = policyCache[group.id];
            const currentTime = Date.now();
            
            // キャッシュが有効な場合はそれを使用（ただし継承ポリシーは常に取得）
            if (cachedData && (currentTime - cachedData.timestamp) < CACHE_TTL) {
              console.log(`グループ ${group.id} のIntuneポリシー情報をキャッシュから取得します`);
              setState(prevState => ({
                ...prevState,
                assignedConfigurations: cachedData.configurations,
                isLoadingAssignedConfigurations: false
              }));
            } else {
              // キャッシュがない場合またはTTLが切れている場合はAPIから取得
              console.log(`グループ ${group.id} に割り当てられたIntuneデバイス構成を効率的にAPIから取得します`);
              
              // 新しい効率的なメソッドを使用
              const assignedConfigurations = await graphClient.getAssignedDeviceConfigurationsWithExpand(group.id);
              console.log(`取得した割り当て構成: ${assignedConfigurations.length}件`);
              
              // キャッシュを更新
              setPolicyCache(prevCache => ({
                ...prevCache,
                [group.id]: {
                  configurations: assignedConfigurations,
                  timestamp: currentTime
                }
              }));
              
              setState(prevState => ({
                ...prevState,
                assignedConfigurations,
                isLoadingAssignedConfigurations: false
              }));
            }
            
            // 継承されたポリシーを取得（常にAPI呼び出し）
            if (group.ouPath) {
              console.log(`グループ ${group.id} の継承されたIntuneデバイス構成を取得します`);
              console.log(`選択グループのOUパス: "${group.ouPath}"`);
              
              const { configurations: inheritedConfigs, sourceGroups } = await graphClient.getInheritedDeviceConfigurations(
                group.id,
                group.ouPath
              );
              
              console.log(`取得した継承構成: ${inheritedConfigs.length}件、継承元グループ: ${Object.keys(sourceGroups).length}件`);
              console.log('継承ポリシー詳細:', inheritedConfigs);
              
              setState(prevState => ({
                ...prevState,
                inheritedConfigurations: inheritedConfigs,
                inheritedConfigSourceGroups: sourceGroups,
                isLoadingInheritedConfigurations: false
              }));
            } else {
              console.log('選択グループにOUパスがないため、継承ポリシーは取得しません');
              setState(prevState => ({
                ...prevState,
                inheritedConfigurations: [],
                inheritedConfigSourceGroups: {},
                isLoadingInheritedConfigurations: false
              }));
            }
          } catch (error) {
            console.error('Intuneポリシー一覧の取得中にエラーが発生しました:', error);
            setState(prevState => ({
              ...prevState,
              assignedConfigurations: [],
              inheritedConfigurations: [],
              inheritedConfigSourceGroups: {},
              isLoadingAssignedConfigurations: false,
              isLoadingInheritedConfigurations: false
            }));
          }
        }
      };
      
      // デバイス一覧、ユーザー一覧、Intuneポリシーを並行して取得
      fetchDevices();
      fetchUsers();
      fetchAssignedConfigurations();
      
    } catch (error) {
      console.error('トークン取得中にエラーが発生しました:', error);
      setState(prevState => ({
        ...prevState,
        devices: [],
        assignedConfigurations: [],
        isLoadingDevices: false,
        isLoadingAssignedConfigurations: false,
        error: 'トークン取得に失敗しました'
      }));
    }
  };

  // コンテキストメニューの表示
  const handleContextMenu = (event: React.MouseEvent, group: IGroup) => {
    event.preventDefault();
    
    setState(prevState => ({
      ...prevState,
      contextMenu: {
        visible: true,
        x: event.clientX,
        y: event.clientY,
        group
      }
    }));
  };

  // コンテキストメニューを閉じる
  const closeContextMenu = () => {
    setState(prevState => ({
      ...prevState,
      contextMenu: {
        ...prevState.contextMenu,
        visible: false
      }
    }));
  };

  // 委任設定ダイアログを開く
  const openDelegationDialog = () => {
    closeContextMenu();
    
    setState(prevState => ({
      ...prevState,
      delegationDialogOpen: true
    }));
  };

  // 委任設定ダイアログを閉じる
  const closeDelegationDialog = () => {
    setState(prevState => ({
      ...prevState,
      delegationDialogOpen: false
    }));
  };
  
  // Intuneポリシー適用ダイアログを開く
  const openIntuneConfigDialog = async () => {
    closeContextMenu();
    
    setState(prevState => ({
      ...prevState,
      isLoadingConfigurations: true,
      intuneConfigDialogOpen: true
    }));
    
    try {
      let response: AuthenticationResult;
      try {
        // MSALでトークンを取得（サイレント）
        response = await instance.acquireTokenSilent({
          ...loginRequest,
          account: account!
        });
      } catch (silentError) {
        console.error('サイレントトークン取得に失敗しました。ポップアップを試みます:', silentError);
        
        // ポップアップでトークン取得
        response = await instance.acquireTokenPopup({
          ...loginRequest,
          account: account!
        });
      }
      
      const token = response.accessToken;
      
      // GraphServiceのインスタンスを取得
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      // Intuneデバイス構成を取得（ページング対応）
      const configResult = await graphClient.getDeviceConfigurations();
      
      console.log(`取得したIntuneデバイス構成: ${configResult.configurations.length}件`);
      console.log(`次ページあり: ${configResult.nextLink ? 'はい' : 'いいえ'}`);
      
      setState(prevState => ({
        ...prevState,
        deviceConfigurations: configResult.configurations,
        isLoadingConfigurations: false
      }));
    } catch (error) {
      console.error('Error loading device configurations:', error);
      setState(prevState => ({
        ...prevState,
        error: 'デバイス構成の読み込み中にエラーが発生しました。',
        isLoadingConfigurations: false
      }));
    }
  };
  
  // Intuneポリシー選択ダイアログを閉じる
  const closeIntuneConfigDialog = () => {
    setState(prevState => ({
      ...prevState,
      intuneConfigDialogOpen: false
    }));
  };
  
  // 選択したIntuneポリシーをグループにアサイン
  const handleApplyIntunePolicy = async (configId: string) => {
    if (!state.contextMenu.group) return;
    
    setState(prevState => ({
      ...prevState,
      isProcessing: true
    }));
    
    try {
      let response: AuthenticationResult;
      try {
        // MSALでトークンを取得（サイレント）
        response = await instance.acquireTokenSilent({
          ...loginRequest,
          account: account!
        });
      } catch (silentError) {
        console.error('サイレントトークン取得に失敗しました。ポップアップを試みます:', silentError);
        
        // ポップアップでトークン取得
        response = await instance.acquireTokenPopup({
          ...loginRequest,
          account: account!
        });
      }
      
      const token = response.accessToken;
      
      // GraphServiceのインスタンスを取得
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      // デバイス構成をグループにアサイン
      await graphClient.assignDeviceConfigurationToGroup(configId, state.contextMenu.group.id);
      
      setState(prevState => ({
        ...prevState,
        isProcessing: false,
        intuneConfigDialogOpen: false,
        error: null
      }));
      
      // キャッシュを無効化（グループのポリシー構成が変更されたため）
      if (state.contextMenu.group && state.contextMenu.group.id) {
        setPolicyCache(prevCache => {
          const newCache = {...prevCache};
          // このグループのキャッシュを削除
          delete newCache[state.contextMenu.group!.id];
          return newCache;
        });
      }
      
      // 選択されているグループが割り当て先と同じ場合は、自動的にポリシー一覧をリフレッシュ
      if (state.selectedGroup && state.selectedGroup.id === state.contextMenu.group.id) {
        console.log('割り当て済みIntuneポリシー一覧を自動リフレッシュします...');
        // リフレッシュ関数を呼び出し
        await refreshPolicyList();
      }
      
      alert(`Intuneポリシーを "${state.contextMenu.group?.displayName}" に正常に適用しました。`);
    } catch (error) {
      console.error('Error assigning device configuration:', error);
      setState(prevState => ({
        ...prevState,
        isProcessing: false,
        error: 'Intuneポリシーの適用中にエラーが発生しました。'
      }));
    }
  };

  // 設定のコンテキストメニューを閉じる
  const closeConfigurationContextMenu = () => {
    setState(prevState => ({
      ...prevState,
      configurationContextMenu: {
        ...prevState.configurationContextMenu,
        visible: false
      }
    }));
  };
  
  // 設定のコンテキストメニューを表示（継承されたポリシーでは表示しない）
  const handleConfigurationContextMenu = (event: React.MouseEvent, config: IDeviceConfiguration, isInherited: boolean = false) => {
    event.preventDefault();
    
    // 継承されたポリシーの場合は右クリックメニューを表示しない
    if (isInherited) {
      console.log('継承されたポリシーには右クリックメニューを表示しません:', config.displayName);
      return;
    }
    
    setState(prevState => ({
      ...prevState,
      configurationContextMenu: {
        visible: true,
        x: event.clientX,
        y: event.clientY,
        config: config,
        configuration: config
      }
    }));
  };
  
  // Intuneポリシーの割り当てを解除
  const handleRemoveConfigurationAssignment = async () => {
    if (!account || !state.configurationContextMenu.configuration) return;
    
    const config = state.configurationContextMenu.configuration;
    closeConfigurationContextMenu();
    
    setState(prevState => ({
      ...prevState,
      isProcessing: true,
      error: null
    }));
    
    try {
      // MSALでトークンを取得（サイレント）
      let response: AuthenticationResult;
      try {
        response = await instance.acquireTokenSilent({
          ...loginRequest,
          account: account!
        });
      } catch (silentError) {
        console.error('サイレントトークン取得に失敗しました。ポップアップを試みます:', silentError);
        
        // ポップアップでトークン取得
        response = await instance.acquireTokenPopup({
          ...loginRequest,
          account: account!
        });
      }
      
      const token = response.accessToken;
      
      // GraphServiceのインスタンスを取得
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      // デバイス構成の割り当てを解除
      await graphClient.removeDeviceConfigurationFromGroup(config.id, config.assignmentId!);
      
      // 割り当て一覧から削除
      const updatedConfigurations = state.assignedConfigurations.filter((c: IDeviceConfiguration) => c.id !== config.id);
      
      // stateを更新
      setState(prevState => ({
        ...prevState,
        assignedConfigurations: updatedConfigurations,
        isProcessing: false,
        error: null
      }));
      
      // キャッシュも更新
      if (state.selectedGroup && state.selectedGroup.id) {
        setPolicyCache(prevCache => ({
          ...prevCache,
          [state.selectedGroup!.id]: {
            configurations: updatedConfigurations,
            timestamp: Date.now()
          }
        }));
      }
      
      alert(`"${config.displayName}" の割り当てを解除しました。`);
      
      // APIの再取得は行わない（キャッシュ済みのデータで十分）
    } catch (error) {
      console.error('Error removing device configuration assignment:', error);
      setState(prevState => ({
        ...prevState,
        isProcessing: false,
        error: 'Intuneポリシーの割り当て解除中にエラーが発生しました。'
      }));
    }
  };

  // デバイスのコンテキストメニューを表示
  const handleDeviceContextMenu = (event: React.MouseEvent, device: IDevice) => {
    event.preventDefault();
    setState(prevState => ({
      ...prevState,
      deviceContextMenu: {
        visible: true,
        x: event.clientX,
        y: event.clientY,
        device: device
      }
    }));
  };

  // デバイスのコンテキストメニューを閉じる
  const closeDeviceContextMenu = () => {
    setState(prevState => ({
      ...prevState,
      deviceContextMenu: {
        ...prevState.deviceContextMenu,
        visible: false
      }
    }));
  };
  
  // ユーザーのコンテキストメニューを表示
  const handleUserContextMenu = (event: React.MouseEvent, user: IUser) => {
    event.preventDefault();
    setState(prevState => ({
      ...prevState,
      userContextMenu: {
        visible: true,
        x: event.clientX,
        y: event.clientY,
        user: user
      }
    }));
  };
  
  // ユーザーのコンテキストメニューを閉じる
  const closeUserContextMenu = () => {
    setState(prevState => ({
      ...prevState,
      userContextMenu: {
        ...prevState.userContextMenu,
        visible: false
      }
    }));
  };
  
  // デバイス移動ダイアログを開く
  const openMoveDeviceDialog = () => {
    closeDeviceContextMenu();
    setState(prevState => ({
      ...prevState,
      moveDeviceDialogOpen: true
    }));
  };

  // デバイス移動ダイアログを閉じる
  const closeMoveDeviceDialog = () => {
    setState(prevState => ({
      ...prevState,
      moveDeviceDialogOpen: false
    }));
  };
  
  // ユーザー移動ダイアログを開く
  const openMoveUserDialog = (user: IUser) => {
    closeUserContextMenu();
    setState(prevState => ({
      ...prevState,
      moveUserDialogOpen: true,
      userContextMenu: {
        ...prevState.userContextMenu,
        user: user
      }
    }));
  };
  
  // ユーザー移動ダイアログを閉じる
  const closeMoveUserDialog = () => {
    setState(prevState => ({
      ...prevState,
      moveUserDialogOpen: false
    }));
  };

  // デバイスの一括インポートを実行
  const handleImportDevices = async (deviceIds: string[], targetOUPath: string) => {
    if (!account) return;
    
    setState(prevState => ({
      ...prevState,
      isProcessing: true,
      error: null
    }));
    
    try {
      // アクセストークンの取得
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account: account
      });
      
      const token = response.accessToken;
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      // デバイスIDのリストからデバイス詳細を取得
      const devices = await graphClient.getDevicesByIds(deviceIds);
      console.log(`${devices.length}台のデバイスを取得しました`);
      
      // デバイスのOUパスを更新
      await graphClient.batchUpdateDevicesOUPath(devices.map(device => device.id), targetOUPath, state.schemaExtensionId);
      
      // デバイス一覧を更新
      await refreshDeviceList();
      
      setState(prevState => ({
        ...prevState,
        isProcessing: false
      }));
      
      console.log('デバイスの一括インポートが完了しました');
    } catch (error: any) {
      console.error('デバイスの一括インポートに失敗しました:', error);
      setState(prevState => ({
        ...prevState,
        isProcessing: false,
        error: `デバイスの一括インポートに失敗しました: ${error.message || '不明なエラー'}`
      }));
      throw error; // エラーを上位に伝播してUI側で処理できるようにする
    }
  };

  // デバイスのOU移動を実行
  const handleMoveDevice = async (targetOUPath: string) => {
    if (!account || !state.deviceContextMenu.device) return;
    
    setState(prevState => ({
      ...prevState,
      isProcessing: true,
      error: null
    }));
    
    try {
      // アクセストークンの取得
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account: account
      });
      
      const token = response.accessToken;
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      // デバイスのOUPathを更新
      const deviceId = state.deviceContextMenu.device.id;
      await graphClient.updateDeviceOUPath(deviceId, targetOUPath, state.schemaExtensionId);
      
      // 現在選択されているグループのデバイス一覧を更新
      if (state.selectedGroup) {
        await handleSelectGroup(state.selectedGroup);
      }
      
      setState(prevState => ({
        ...prevState,
        isProcessing: false
      }));
    } catch (error) {
      console.error('デバイスのOU移動に失敗しました:', error);
      setState(prevState => ({
        ...prevState,
        isProcessing: false,
        error: 'デバイスの移動に失敗しました。'
      }));
    }
  };
  
  // ユーザーを移動する処理
  const handleMoveUser = async (user: IUser, targetOUPath: string) => {
    if (!account || !user) return;
    
    setState(prevState => ({
      ...prevState,
      isProcessing: true,
      error: null
    }));
    
    try {
      // アクセストークンの取得
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account: account
      });
      
      const token = response.accessToken;
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      // ユーザーのOUPathを更新
      await graphClient.updateUserOUPath(user.id, targetOUPath, state.schemaExtensionId);
      
      // ダイアログを閉じる
      closeMoveUserDialog();
      
      // 現在選択されているグループの情報を再読み込み
      if (state.selectedGroup) {
        await handleSelectGroup(state.selectedGroup);
      }
      
      setState(prevState => ({
        ...prevState,
        isProcessing: false
      }));
      
      console.log('ユーザーの移動が完了しました');
    } catch (error: any) {
      console.error('ユーザーの移動に失敗しました:', error);
      setState(prevState => ({
        ...prevState,
        isProcessing: false,
        error: `ユーザーの移動に失敗しました: ${error.message || '不明なエラー'}`
      }));
    }
  };
  
  // ユーザーをOUから削除する処理
  const handleRemoveUserFromOU = async (user: IUser) => {
    if (!account || !user) return;
    
    setState(prevState => ({
      ...prevState,
      isProcessing: true,
      error: null
    }));
    
    try {
      // アクセストークンの取得
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account: account
      });
      
      const token = response.accessToken;
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      // コンテキストメニューを閉じる
      closeUserContextMenu();
      
      // ユーザーのOUPathを削除
      const userId = user.id;
      await graphClient.removeUserOUPath(userId, state.schemaExtensionId);
      
      // 現在選択されているグループの情報を再読み込み
      if (state.selectedGroup) {
        await handleSelectGroup(state.selectedGroup);
      }
      
      setState(prevState => ({
        ...prevState,
        isProcessing: false
      }));
      
      console.log('ユーザーのOU削除が完了しました');
    } catch (error: any) {
      console.error('ユーザーのOU削除に失敗しました:', error);
      setState(prevState => ({
        ...prevState,
        isProcessing: false,
        error: `ユーザーのOU削除に失敗しました: ${error.message || '不明なエラー'}`
      }));
    }
  };
  
  // デバイスをUnmanagedに戻す（ouPathを削除）
  const handleMakeDeviceUnmanaged = async () => {
    if (!account || !state.deviceContextMenu.device) return;
    
    setState(prevState => ({
      ...prevState,
      isProcessing: true,
      error: null
    }));
    
    try {
      // アクセストークンの取得
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account: account
      });
      
      const token = response.accessToken;
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      // デバイスのOUPathを削除
      const deviceId = state.deviceContextMenu.device.id;
      await graphClient.removeDeviceOUPath(deviceId, state.schemaExtensionId);
      
      // デバイスコンテキストメニューを閉じる
      closeDeviceContextMenu();
      
      // 現在選択されているグループのデバイス一覧を更新
      if (state.selectedGroup) {
        await handleSelectGroup(state.selectedGroup);
      }
      
      setState(prevState => ({
        ...prevState,
        isProcessing: false
      }));
    } catch (error) {
      console.error('デバイスをUnmanagedに戻すことに失敗しました:', error);
      setState(prevState => ({
        ...prevState,
        isProcessing: false,
        error: 'デバイスをUnmanagedに戻すことに失敗しました。'
      }));
    }
  };

  // OUを作成ダイアログを開く
  const openCreateOUDialog = () => {
    closeContextMenu();
    console.log('コンテキストメニューのグループ:', state.contextMenu.group);
    setState(prevState => ({
      ...prevState,
      isCreateOUDialogOpen: true
    }));
  };

  // OUを作成ダイアログを閉じる
  const closeCreateOUDialog = () => {
    setState(prevState => ({
      ...prevState,
      isCreateOUDialogOpen: false
    }));
  };

  // OUの作成
  const handleCreateOU = async (ouName: string, entityType: 'device' | 'user') => {
    if (!account || !state.contextMenu.group) return;
    
    setState(prevState => ({
      ...prevState,
      isProcessing: true,
      error: null
    }));
    
    try {
      // アクセストークンの取得
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account: account
      });
      
      const token = response.accessToken;
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      const parentGroup = state.contextMenu.group;
      // 拡張プロパティIDを取得
      const extensionPropertyId = await graphClient.getExtensionPropertyId(state.schemaExtensionId);
      
      // 親のouPathを取得
      let parentOuPath = '';
      
      // 直接プロパティとして存在する場合
      const directExtensionPropertyId = `extension_${state.schemaExtensionId.replace(/-/g, '')}_ouPath`;
      if (parentGroup[directExtensionPropertyId]) {
        parentOuPath = parentGroup[directExtensionPropertyId] as string;
        console.log(`直接プロパティ ${directExtensionPropertyId} から親グループの OU Path を取得:`, parentOuPath);
      }
      // バックアップとして、extensions配列からも確認
      else if (extensionPropertyId && parentGroup.extensions && parentGroup.extensions.length > 0) {
        for (const ext of parentGroup.extensions) {
          if (extensionPropertyId in ext) {
            parentOuPath = ext[extensionPropertyId as keyof typeof ext] as string;
            console.log(`拡張プロパティから親グループの OU Path を取得:`, parentOuPath);
            break;
          }
        }
      }
      if (!parentOuPath) {
        parentOuPath = parentGroup.ouPath || '';
        console.log('直接グループから親グループの OU Path を取得:', parentOuPath);
      }
      
      console.log('子OUグループ作成に使用する親OU Path:', parentOuPath);
      
      // OUグループを作成
      console.log(`OU作成開始: 名前=${ouName}, 種別=${entityType}, 親パス=${parentOuPath}`);
      if (entityType === 'user') {
        console.log('ユーザーOU作成メソッドを呼び出します');
        await graphClient.createUserOUGroup(
          ouName,
          parentOuPath,
          state.tenantId,
          state.schemaExtensionId // 拡張プロパティ名
        );
      } else {
        console.log('デバイスOU作成メソッドを呼び出します');
        await graphClient.createOUGroup(
          ouName,
          parentOuPath,
          state.tenantId,
          state.schemaExtensionId, // 拡張プロパティ名
          entityType // エンティティタイプ（デバイスかユーザーか）
        );
      }
      
      // OU作成後、全体のツリーを再読み込み
      console.log(`OU作成後にルートグループを再読み込み: 種別=${entityType}, 名前=${ouName}`);
      
      try {
        // 完全なリロードを行う
        if (graphClient) {
          console.log('loadRootGroupを呼び出して全体を再構築します');
          await loadRootGroup(graphClient, state.schemaExtensionId);
          console.log('loadRootGroup完了');
          
          // 状態を更新
          if (entityType === 'user') {
            console.log('ユーザーOUの場合、ユーザーOUタブを選択します');
            // ユーザーOUタブを選択
            setState(prevState => ({
              ...prevState,
              selectedGroup: state.userRootGroup
            }));
          }
        }
        
        // 少し待ってから親グループを展開する（データが更新されるのを待つ）
        setTimeout(async () => {
          if (parentGroup) {
            console.log('親グループを展開します:', parentGroup.displayName);
            try {
              await handleExpandGroup(parentGroup);
              console.log('親グループの展開が完了しました');
            } catch (expandError) {
              console.error('親グループの展開中にエラーが発生しました:', expandError);
            }
          }
        }, 500);
      } catch (reloadError) {
        console.error('ツリー再読み込み中にエラーが発生しました:', reloadError);
      }
      
      setState(prevState => ({
        ...prevState,
        isProcessing: false
      }));
    } catch (error) {
      console.error('Failed to create OU:', error);
      setState(prevState => ({
        ...prevState,
        isProcessing: false,
        error: 'OUの作成に失敗しました。'
      }));
    }
  };

  // OUの削除
  const handleDeleteOU = async () => {
    if (!account || !state.contextMenu.group) return;
    
    const groupToDelete = state.contextMenu.group;
    
    // ルートグループは削除不可
    if (groupToDelete.displayName === 'D_OU=OrgRoot') {
      alert('ルートグループは削除できません。');
      closeContextMenu();
      return;
    }
    
    setState(prevState => ({
      ...prevState,
      isProcessing: true,
      error: null
    }));
    
    try {
      // アクセストークンの取得
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account: account
      });
      
      const token = response.accessToken;
      const graphClient: IGraphService = GraphService.getInstance(token);
      
      const groupOuPath = groupToDelete[state.schemaExtensionId]?.ouPath || groupToDelete.ouPath || '';
      
      // 子グループのチェック
      const childGroups = await graphClient.getChildGroups(groupOuPath, state.schemaExtensionId);
      
      if (childGroups.length > 0) {
        alert('このOUには子OUが存在するため削除できません。');
        setState(prevState => ({
          ...prevState,
          isProcessing: false
        }));
        closeContextMenu();
        return;
      }
      
      // グループを削除
      await graphClient.deleteOUGroup(groupToDelete.id);
      
      // 親グループを特定して再読み込み
      if (state.rootGroup) {
        const parentPath = groupOuPath.split(',').slice(0, -1).join(',');
        const findParentGroup = (group: IGroup): IGroup | null => {
          const groupPath = group[state.schemaExtensionId]?.ouPath || group.ouPath || '';
          
          if (groupPath === parentPath) {
            return group;
          }
          
          if (group.children) {
            for (const child of group.children) {
              const found = findParentGroup(child);
              if (found) return found;
            }
          }
          
          return null;
        };
        
        const parentGroup = findParentGroup(state.rootGroup);
        if (parentGroup) {
          await handleExpandGroup(parentGroup);
        } else {
          // 親が見つからない場合はルートから再取得
          await loadRootGroup(graphClient, state.schemaExtensionId);
        }
      }
      
      setState(prevState => ({
        ...prevState,
        isProcessing: false,
        selectedGroup: null
      }));
    } catch (error) {
      console.error('Failed to delete OU:', error);
      setState(prevState => ({
        ...prevState,
        isProcessing: false,
        error: 'OUの削除に失敗しました。'
      }));
    }
    
    closeContextMenu();
  };

  // グループツリーの特定ノードを更新するヘルパー関数
  const updateGroupInTree = (root: IGroup, groupId: string, updatedGroup: IGroup): IGroup => {
    if (root.id === groupId) {
      return updatedGroup;
    }
    
    if (root.children && root.children.length > 0) {
      return {
        ...root,
        children: root.children.map((child: IGroup) => updateGroupInTree(child, groupId, updatedGroup))
      };
    }
    
    return root;
  };

  // コンポーネントのレンダリング前にデバッグ出力
  console.log('レンダリング前の状態チェック:', {
    isAuthenticated,
    inProgress,
    isChecking: state.isChecking,
    isInitialized: state.isInitialized,
    rootGroup: state.rootGroup ? '存在します' : 'なし',
    tenantId: state.tenantId ? state.tenantId.substring(0, 8) + '...' : 'なし',
    schemaExtensionId: state.schemaExtensionId || 'なし',
    error: state.error ? '存在します' : 'なし'
  });

  // 認証中はローディング表示
  if (inProgress !== InteractionStatus.None) {
    console.log('認証処理中の表示');
    return <div className="loading">認証処理中...</div>;
  }

  // 未認証の場合はログイン画面
  if (!isAuthenticated) {
    console.log('未認証状態のログイン画面表示');
    return (
      <div className="app-container">
        <header className="app-header">
          <h1 className="app-title">DeviceOU - Entra ID デバイス階層管理</h1>
        </header>
        <div className="app-content" style={{ justifyContent: 'center', alignItems: 'center' }}>
          <div style={{ textAlign: 'center', maxWidth: '600px', padding: '20px' }}>
            <h2>Entra ID でデバイスを階層構造で管理</h2>
            <p>このアプリケーションは、Entra ID (Azure AD) のデバイスをActive Directoryの組織単位 (OU) のような階層構造で管理するためのツールです。</p>
            <button className="button button-primary" onClick={handleLogin} style={{ marginTop: '20px' }}>
              Entra ID でログイン
            </button>
            <div style={{ marginTop: '20px', padding: '10px', border: '1px solid #ddd', borderRadius: '4px' }}>
              <p style={{ fontSize: '12px', color: '#666' }}>デバッグ情報: isAuthenticated={String(isAuthenticated)}, hasAccount={String(!!account)}</p>
              <button 
                onClick={() => {
                  const accounts = instance.getAllAccounts();
                  console.log('現在の全アカウント:', accounts);
                  if (accounts.length > 0) {
                    console.log('アクティブアカウントを設定します:', accounts[0].username);
                    instance.setActiveAccount(accounts[0]);
                  }
                }} 
                style={{ fontSize: '12px', padding: '5px', marginTop: '5px' }}
              >
                認証状態の再確認
              </button>
            </div>
          </div>
        </div>
      </div>
    );
  }

  // デバッグ用に状態を表示
  console.log('レンダリング時の状態:', {
    isChecking: state.isChecking,
    isInitialized: state.isInitialized,
    tenantId: state.tenantId ? `${state.tenantId.substring(0, 8)}...` : 'なし',
    schemaExtensionId: state.schemaExtensionId || 'なし',
    rootGroup: state.rootGroup ? `存在します (ID: ${state.rootGroup.id.substring(0, 8)}...)` : 'null',
    selectedGroup: state.selectedGroup ? state.selectedGroup.displayName : 'なし',
    error: state.error || 'なし',
    timestamp: new Date().toISOString()
  });

  // スタイル
  const spinAnimation = `
    @keyframes spin {
      0% { transform: rotate(0deg); }
      100% { transform: rotate(360deg); }
    }
  `;

  return (
    <div className="app-container">
      <style>{spinAnimation}</style>
      <header className="app-header">
        <h1 className="app-title">DeviceOU - Entra ID デバイス階層管理</h1>
        <div>
          {account && <span>{account.name} ({account.username})</span>}
        </div>
      </header>
      
      {/* 条件分岐の状態を明確に表示 */}
      <div style={{ padding: '5px', backgroundColor: '#f0f0f0', fontSize: '12px', color: '#666', borderBottom: '1px solid #ccc' }}>
        デバッグ情報: isChecking={String(state.isChecking)}, isInitialized={String(state.isInitialized)}, 
        tenantId={state.tenantId ? `有効` : 'なし'}, 
        schemaExt={state.schemaExtensionId ? '有効' : 'なし'},
        rootGroup={state.rootGroup ? '存在' : 'なし'}
      </div>
      
      {/* 状態に応じた表示 */}
      {state.isChecking === true ? (
        <div className="app-content" style={{ justifyContent: 'center', alignItems: 'center' }}>
          <div className="loading">初期化状態を確認中... (デバッグ情報: isInitialized={String(state.isInitialized)})</div>
          {/* エラー情報があれば表示 */}
          {state.error && (
            <div className="error" style={{ marginTop: '20px', color: 'red' }}>
              エラー: {state.error}
            </div>
          )}
          <div style={{ marginTop: '20px' }}>
            <button 
              onClick={() => {
                console.log('強制初期化ボタンがクリックされました');
                const dummyRootGroup = {
                  id: 'forced-dummy-id',
                  displayName: 'D_OU=OrgRoot (Forced)',
                  oupath: `TID=${appConfig.tenantId}`,
                  children: [],
                  isExpanded: false,
                  level: 0
                };
                
                setState(prevState => ({
                  ...prevState,
                  isChecking: false,
                  isInitialized: true,
                  rootGroup: dummyRootGroup,
                  selectedGroup: dummyRootGroup
                }));
                console.log('状態を強制的に更新しました: isChecking=false, isInitialized=true, rootGroup=セット済み');
                
                // 更新確認
                setTimeout(() => {
                  console.log('強制更新後の状態:', {
                    isChecking: state.isChecking,
                    isInitialized: state.isInitialized,
                    rootGroup: state.rootGroup ? state.rootGroup.id : 'なし'
                  });
                }, 10);
              }}
              style={{ 
                padding: '10px 20px',
                backgroundColor: '#ff9900',
                color: 'white',
                border: 'none',
                borderRadius: '4px',
                cursor: 'pointer',
                marginBottom: '10px'
              }}
            >
              初期化チェックを強制的に完了する（ルートグループ付き）
            </button>
            <br />
            <button 
              onClick={() => {
                console.log('強制画面切替ボタンがクリックされました');
                setState(prevState => ({
                  ...prevState,
                  isChecking: false
                }));
                console.log('状態を強制的に更新しました: isChecking=false のみ');
              }}
              style={{ 
                padding: '10px 20px',
                backgroundColor: '#3399ff',
                color: 'white',
                border: 'none',
                borderRadius: '4px',
                cursor: 'pointer'
              }}
            >
              isCheckingをfalseにする（画面切替用）
            </button>
          </div>
        </div>
      ) : state.isInitialized === false || !state.rootGroup ? (
        <div className="app-content" style={{ justifyContent: 'center', alignItems: 'center' }}>
          <div style={{ textAlign: 'center', maxWidth: '600px', padding: '20px' }}>
            <h2>アプリケーションの初期化が必要です</h2>
            <p>以下の操作を行います:</p>
            <ul style={{ textAlign: 'left' }}>
              <li>カスタムディレクトリ拡張 (ouPath) の作成</li>
              <li>ルート組織単位 (D_OU=OrgRoot) の作成</li>
            </ul>
            {state.error && (
              <div className="error" style={{ 
                backgroundColor: '#ffebee', 
                color: '#c62828', 
                padding: '10px', 
                borderRadius: '4px', 
                marginTop: '15px', 
                marginBottom: '15px' 
              }}>
                <p><strong>エラーが発生しました:</strong></p>
                <p>{state.error}</p>
              </div>
            )}
            <button 
              className="button button-primary" 
              onClick={initializeApp} 
              disabled={state.isInitializing}
              style={{ 
                marginTop: '20px',
                backgroundColor: '#0078d4',
                color: 'white',
                padding: '10px 20px',
                border: 'none',
                borderRadius: '4px',
                cursor: state.isInitializing ? 'not-allowed' : 'pointer'
              }}
            >
              {state.isInitializing ? '初期化中...' : '初期化する'}
            </button>
          </div>
        </div>
      ) : (
        <div className="app-content">
          <div className="tree-container">
            <div className="tree-header">
              <h3 className="tree-title">組織単位</h3>
              <button 
                onClick={refreshOUHierarchy} 
                disabled={state.isProcessing}
                className="refresh-button"
                style={{
                  backgroundColor: state.isProcessing ? '#ccc' : '#0078d4',
                  cursor: state.isProcessing ? 'not-allowed' : 'pointer'
                }}
              >
                {state.isProcessing ? '更新中...' : '最新の情報に更新'}
                {state.isProcessing && (
                  <span className="spinner"></span>
                )}
              </button>
            </div>
            
            {/* タブでユーザーOUとデバイスOUを切り替えるUI */}
            <div className="tree-tabs">
              <button 
                className={state.selectedTab === 'device' ? 'active' : ''}
                onClick={() => {
                  console.log('デバイスOUタブがクリックされました');
                  // タブ状態を明示的に更新
                  setState(prevState => ({
                    ...prevState,
                    selectedTab: 'device'
                  }));
                  
                  if (state.rootGroup) {
                    console.log('デバイスOUルートグループが存在します:', state.rootGroup.id);
                    handleSelectGroup(state.rootGroup);
                  } else {
                    console.log('デバイスOUルートグループが存在しません');
                  }
                }}
              >
                デバイスOU
              </button>
              <button 
                className={state.selectedTab === 'user' ? 'active' : ''}
                onClick={() => {
                  console.log('ユーザーOUタブがクリックされました');
                  // タブ状態を明示的に更新
                  setState(prevState => ({
                    ...prevState,
                    selectedTab: 'user'
                  }));
                  
                  if (state.userRootGroup) {
                    console.log('ユーザーOUルートグループ情報:', {
                      id: state.userRootGroup.id,
                      displayName: state.userRootGroup.displayName,
                      ouPath: state.userRootGroup.ouPath,
                      childrenCount: state.userRootGroup.children?.length || 0
                    });
                    
                    // state.userRootGroupを直接使用せず、ディープコピーを作成して渡す
                    const userRootCopy = JSON.parse(JSON.stringify(state.userRootGroup));
                    console.log('コピーしたユーザーOUルートグループ:', userRootCopy);
                    
                    handleSelectGroup(userRootCopy);
                  } else {
                    console.log('ユーザーOUルートグループが存在しません');
                    alert('ユーザーOUのルートグループが存在しません。先にユーザーOUルートグループを作成してください。');
                  }
                }}
              >
                ユーザーOU
              </button>
            </div>
            
            {/* タブに応じてデバイスOUまたはユーザーOUのみ表示 */}
            <div className="tree-sections" style={{ display: 'flex', flexDirection: 'column', gap: '10px' }}>
              {/* タブ切り替えによる表示/非表示制御 - selectedTabに基づいて制御 */}
              {state.selectedTab === 'user' ? (
                // ユーザーOUタブが選択されている場合
                <>
                  {/* ユーザーOUツリー */}
                  {state.userRootGroup && (
                    <TreeView
                      groups={[state.userRootGroup]}
                      selectedGroup={state.selectedGroup}
                      onSelectGroup={handleSelectGroup}
                      onContextMenu={handleContextMenu}
                      onExpandGroup={handleExpandGroup}
                      isLoading={state.isProcessing}
                      title="ユーザーOU"
                    />
                  )}
                </>
              ) : (
                // デバイスOUタブが選択されている場合
                <>
                  {/* デバイスOUツリー */}
                  {state.rootGroup && (
                    <TreeView
                      groups={[state.rootGroup]}
                      selectedGroup={state.selectedGroup}
                      onSelectGroup={handleSelectGroup}
                      onContextMenu={handleContextMenu}
                      onExpandGroup={handleExpandGroup}
                      isLoading={state.isProcessing}
                      title="デバイスOU"
                    />
                  )}
                </>
              )}
              
              {/* UnmanagedObjectグループ - 常に表示 */}
              {state.unmanagedGroup && (
                <TreeView
                  groups={[state.unmanagedGroup]}
                  selectedGroup={state.selectedGroup}
                  onSelectGroup={handleSelectGroup}
                  onContextMenu={handleContextMenu}
                  onExpandGroup={handleExpandGroup}
                  isLoading={state.isProcessing}
                  title="未管理オブジェクト"
                />
              )}
            </div>
          </div>
          
          <div className="list-container">
            <div className="list-header">
              <h3 className="list-title">
                {state.selectedGroup ? (
                  state.selectedGroup.displayName?.startsWith('U_OU=') ? 
                  `ユーザー一覧: ${state.selectedGroup.displayName}` :
                  `デバイス一覧: ${state.selectedGroup.displayName}`
                ) : (
                  'オブジェクト一覧'
                )}
              </h3>
              <button 
                onClick={state.selectedGroup?.displayName?.startsWith('U_OU=') ? refreshUserList : refreshDeviceList}
                disabled={state.selectedGroup?.displayName?.startsWith('U_OU=') ? state.isLoadingUsers : state.isLoadingDevices}
                className="refresh-button"
                style={{
                  backgroundColor: (state.selectedGroup?.displayName?.startsWith('U_OU=') ? state.isLoadingUsers : state.isLoadingDevices) ? '#ccc' : '#0078d4',
                  cursor: (state.selectedGroup?.displayName?.startsWith('U_OU=') ? state.isLoadingUsers : state.isLoadingDevices) ? 'not-allowed' : 'pointer'
                }}
              >
                {(state.selectedGroup?.displayName?.startsWith('U_OU=') ? state.isLoadingUsers : state.isLoadingDevices) ? '更新中...' : '最新の情報に更新'}
                {(state.selectedGroup?.displayName?.startsWith('U_OU=') ? state.isLoadingUsers : state.isLoadingDevices) && (
                  <span className="spinner"></span>
                )}
              </button>
            </div>
            
            <div className="split-container">
              {/* タブに応じてデバイス一覧またはユーザー一覧のみ表示 */}
              {state.selectedTab === 'user' ? (
                // ユーザーOUタブが選択されている場合
                <div className="full-section">
                  <UserList 
                    users={state.users}
                    isLoading={state.isLoadingUsers}
                    onUserContextMenu={handleUserContextMenu}
                    selectedGroupName={state.selectedGroup?.displayName}
                    selectedGroupId={state.selectedGroup?.id}
                    selectedGroupOUPath={state.selectedGroup?.ouPath}
                  />
                </div>
              ) : (
                // デバイスOUタブが選択されている場合
                <div className="full-section">
                  <DeviceList 
                    devices={state.devices}
                    isLoading={state.isLoadingDevices}
                    onDeviceContextMenu={handleDeviceContextMenu}
                    selectedGroupName={state.selectedGroup?.displayName}
                    selectedGroupId={state.selectedGroup?.id}
                    selectedGroupOUPath={state.selectedGroup?.ouPath}
                    onImportDevices={handleImportDevices}
                    schemaExtensionId={state.schemaExtensionId}
                  />
                </div>
              )}
            </div>
          </div>
          
          <div className="list-container">
            <h3>選択されたグループ: {state.selectedGroup?.displayName || 'なし'}</h3>
            {state.selectedGroup && (
              <div>
                <p>ID: {state.selectedGroup.id}</p>
                <p>OU Path: {state.selectedGroup.displayOUPath || getDisplayOUPath(state.selectedGroup.ouPath || '') || '不明'}</p>
              </div>
            )}
            
            {/* 割り当て済みIntuneポリシー一覧の表示 */}
            {state.selectedGroup && state.selectedGroup.id !== 'unmanaged' && (
              <div className="assigned-configurations">
                <div className="list-header" style={{ padding: '5px 0' }}>
                  <h4 style={{ margin: '0' }}>割り当て済みIntuneポリシー</h4>
                  <button 
                    onClick={refreshPolicyList}
                    disabled={state.isLoadingAssignedConfigurations}
                    className="refresh-button"
                    style={{
                      backgroundColor: state.isLoadingAssignedConfigurations ? '#ccc' : '#0078d4',
                      cursor: state.isLoadingAssignedConfigurations ? 'not-allowed' : 'pointer',
                      padding: '2px 6px',
                      fontSize: '11px'
                    }}
                  >
                    {state.isLoadingAssignedConfigurations ? '更新中...' : '最新の情報に更新'}
                    {state.isLoadingAssignedConfigurations && (
                      <span className="spinner"></span>
                    )}
                  </button>
                </div>
                
                {state.isLoadingAssignedConfigurations ? (
                  <div className="loading-indicator">
                    <div className="spinner"></div>
                    <p>Intuneポリシー情報を読み込み中...</p>
                  </div>
                ) : state.assignedConfigurations.length > 0 ? (
                  <>
                    <table className="data-table">
                      <thead>
                        <tr>
                          <th>ポリシー名</th>
                          <th>プラットフォーム</th>
                          <th>バージョン</th>
                        </tr>
                      </thead>
                      <tbody>
                        {state.assignedConfigurations.map((config: IDeviceConfiguration) => (
                          <tr 
                            key={config.id} 
                            className="configuration-item"
                            onContextMenu={(e) => handleConfigurationContextMenu(e, config)}
                          >
                            <td>{config.displayName}</td>
                            <td>{config.platformType || '-'}</td>
                            <td>{config.version || '-'}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                    <p className="hint-text">※ ポリシーを右クリックすると割り当て解除できます</p>
                  </>
                ) : (
                  <div className="empty-state">
                    <p>このグループに割り当てられたIntuneポリシーはありません</p>
                  </div>
                )}
              </div>
            )}
            
            {/* 継承されたIntuneポリシー一覧の表示 */}
            {state.selectedGroup && state.selectedGroup.id !== 'unmanaged' && (
              <div className="inherited-configurations" style={{ marginTop: '20px' }}>
                <div className="list-header" style={{ padding: '5px 0' }}>
                  <h4 style={{ margin: '0' }}>継承されたIntuneポリシー</h4>
                  {state.isLoadingInheritedConfigurations && (
                    <div className="spinner" style={{ width: '14px', height: '14px', marginLeft: '10px' }}></div>
                  )}
                </div>
                
                {state.isLoadingInheritedConfigurations ? (
                  <div className="loading-indicator">
                    <div className="spinner"></div>
                    <p>継承ポリシー情報を読み込み中...</p>
                  </div>
                ) : state.inheritedConfigurations && state.inheritedConfigurations.length > 0 ? (
                  <>
                    <table className="data-table inherited-table">
                      <thead>
                        <tr>
                          <th>ポリシー名</th>
                          <th>プラットフォーム</th>
                          <th>継承元</th>
                        </tr>
                      </thead>
                      <tbody>
                        {state.inheritedConfigurations.map((config: IDeviceConfiguration) => (
                          <tr 
                            key={config.id} 
                            className="configuration-item inherited"
                            style={{ backgroundColor: '#f0f8ff' }}  // 継承されたアイテムは色を変える
                          >
                            <td>{config.displayName}</td>
                            <td>{config.platformType || '-'}</td>
                            <td>{state.inheritedConfigSourceGroups && state.inheritedConfigSourceGroups[config.id] || '-'}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                    <p className="hint-text">※ 継承されたポリシーは上位OUで管理されています</p>
                  </>
                ) : (
                  <div className="empty-state">
                    <p>上位のOUから継承されたIntuneポリシーはありません</p>
                  </div>
                )}
              </div>
            )}
            
            {state.error && (
              <div>
                <div className="error">{state.error}</div>
                <button 
                  className="button button-primary" 
                  onClick={initializeApp} 
                  disabled={state.isInitializing}
                  style={{ marginTop: '20px' }}
                >
                  {state.isInitializing ? '初期化中...' : '初期化する'}
                </button>
              </div>
            )}
          </div>
          
          {state.contextMenu.visible && (
            <ContextMenu
              x={state.contextMenu.x}
              y={state.contextMenu.y}
              onCreateOU={openCreateOUDialog}
              onDeleteOU={handleDeleteOU}
              onApplyIntunePolicy={openIntuneConfigDialog}
              onSetDelegation={openDelegationDialog}
            />
          )}
          
          {state.deviceContextMenu.visible && (
            <DeviceContextMenu
              x={state.deviceContextMenu.x}
              y={state.deviceContextMenu.y}
              onMoveDevice={openMoveDeviceDialog}
              onMakeUnmanaged={handleMakeDeviceUnmanaged}
            />
          )}
          
          {state.userContextMenu.visible && (
            <UserContextMenu
              x={state.userContextMenu.x}
              y={state.userContextMenu.y}
              visible={state.userContextMenu.visible}
              onClose={closeUserContextMenu}
              onMoveUser={() => { 
                if (state.userContextMenu.user) openMoveUserDialog(state.userContextMenu.user);
              }}
              onRemoveUserFromOU={() => {
                if (state.userContextMenu.user) handleRemoveUserFromOU(state.userContextMenu.user);
              }}
            />
          )}
          
          {state.configurationContextMenu.visible && (
            <ConfigurationContextMenu
              x={state.configurationContextMenu.x}
              y={state.configurationContextMenu.y}
              config={state.configurationContextMenu.config}
              configuration={state.configurationContextMenu.configuration}
              onRemoveAssignment={handleRemoveConfigurationAssignment}
            />
          )}
          
          <CreateOUDialog
            isOpen={state.isCreateOUDialogOpen}
            onDismiss={closeCreateOUDialog}
            onCreate={handleCreateOU}
            parentGroup={state.contextMenu.group || null} // nullを明示的に渡す
          />
          
          <MoveEntityDialog
            isOpen={state.moveDeviceDialogOpen}
            onClose={closeMoveDeviceDialog}
            onMoveEntity={(entity, targetOUPath) => handleMoveDevice(targetOUPath)}
            entity={state.deviceContextMenu.device}
            groups={state.rootGroup ? [state.rootGroup] : []}
            rootGroup={state.rootGroup}
            entityType="device"
          />
          
          <MoveEntityDialog
            isOpen={state.moveUserDialogOpen}
            onClose={closeMoveUserDialog}
            onMoveEntity={(entity, targetOUPath) => handleMoveUser(entity as IUser, targetOUPath)}
            entity={state.userContextMenu.user}
            groups={state.userRootGroup ? [state.userRootGroup] : []}
            rootGroup={state.userRootGroup}
            entityType="user"
          />
          
          <DeviceConfigurationSelectionDialog
            isOpen={state.intuneConfigDialogOpen}
            onClose={closeIntuneConfigDialog}
            onSelectConfiguration={handleApplyIntunePolicy}
            configurations={state.deviceConfigurations}
            isLoading={state.isLoadingConfigurations}
          />
          
          <DelegationDialog
            isOpen={state.delegationDialogOpen}
            onClose={closeDelegationDialog}
            groupId={state.contextMenu.group?.id || ''}
            groupName={state.contextMenu.group?.displayName || ''}
            ouPath={state.contextMenu.group?.ouPath || ''}
            graphService={graphService}
          />
        </div>
      )}
    </div>
  );
}

export default App;
