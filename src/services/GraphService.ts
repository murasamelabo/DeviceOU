import { Client } from '@microsoft/microsoft-graph-client';
import { IGraphService } from './IGraphService';
import type { IDevice, IUser } from '../types';

// Graph API クライアント
export class GraphService implements IGraphService {
  private client: Client;
  private static instance: GraphService;
  private accessToken: string; // アクセストークンを保存するプロパティを追加

  // ベーシックなフェッチ関数 - Graph API が動かない場合の代替手段
  private static async fetchWithToken(url: string, token: string): Promise<any> {
    console.log(`低レベルHTTPリクエスト実行: ${url}`);
    try {
      const response = await fetch(url, {
        method: 'GET',
        headers: {
          'Authorization': `Bearer ${token}`,
          'Content-Type': 'application/json',
          'Accept': 'application/json'
        }
      });
      
      console.log(`レスポンスステータス: ${response.status}`);
      if (!response.ok) {
        const errorText = await response.text();
        console.error('HTTP エラーレスポンス:', errorText);
        throw new Error(`HTTP エラー ${response.status}: ${errorText}`);
      }
      
      const data = await response.json();
      console.log('フェッチ成功:', data);
      return data;
    } catch (error) {
      console.error('フェッチエラー:', error);
      throw error;
    }
  }

  private constructor(token: string) {
    console.log('GraphService コンストラクタが呼ばれました。トークン長さ:', token ? token.length : 'なし');
    console.log('トークンの先頭部分:', token ? `${token.substring(0, 15)}...` : 'なし');
    
    // トークンを保存
    this.accessToken = token;
    
    try {
      // 匿名関数としてAuthProviderを実装
      this.client = Client.init({
        // コールバック形式のAuthProviderを実装
        authProvider: (done) => {
          console.log('authProvider コールバックが呼ばれました');
          done(null, token);
        },
        // デバッグログを有効化
        debugLogging: true
      });
      console.log('Graph クライアントの初期化に成功しました');
      
      // トークンをインスタンス変数として保存
      this.accessToken = token;
      
      // アクセストークンのテスト - デバッグ用
      const tokenParts = token.split('.');
      if (tokenParts.length === 3) {
        try {
          // JWTデコード - ヘッダーとペイロードのみ
          const header = JSON.parse(atob(tokenParts[0]));
          // ペイロードのデコード（パディングの問題に対応）
          const base64Payload = tokenParts[1].replace(/-/g, '+').replace(/_/g, '/');
          const payload = JSON.parse(atob(base64Payload));
          
          console.log('トークンヘッダー:', header);
          console.log('トークンスコープ:', payload.scp || payload.roles || 'スコープ情報なし');
          console.log('トークン有効期限:', new Date(payload.exp * 1000).toLocaleString());
        } catch (e) {
          console.error('トークン解析エラー:', e);
        }
      }
    } catch (error) {
      console.error('Graph クライアントの初期化に失敗しました:', error);
      throw error;
    }
  }

  // 毎回新しいインスタンスを返す（シングルトンではなく）
  public static getInstance(token: string): GraphService {
    console.log('GraphService.getInstance が呼ばれました');
    // トークンが変わる可能性があるので、常に新しいインスタンスを作成
    console.log('新しい GraphService インスタンスを作成します');
    return new GraphService(token);
  }
  
  // アクセストークンを取得するメソッド
  async getAccessToken(): Promise<string | null> {
    // authProviderから直接トークンを取得する方法を試す
    try {
      const token = this.getTokenFromClient();
      if (token) {
        return token;
      }
    } catch (e) {
      console.error('authProviderからのトークン取得に失敗:', e);
    }
    
    // コンストラクタで保存したトークンを返す
    if (this.accessToken) {
      return this.accessToken;
    }
    
    return null;
  }
  
  // アプリケーションのオブジェクトIDを取得するメソッド
  async getAppObjectId(appId: string): Promise<string | null> {
    try {
      console.log('アプリケーションオブジェクトIDの取得を開始 - appId:', appId);
      const response = await this.client.api('/applications')
        .filter(`appId eq '${appId}'`)
        .get();
        
      if (!response.value || response.value.length === 0) {
        console.error('アプリケーションが見つかりません。登録済みかどうか確認してください。');
        return null;
      }
      
      const appObjectId = response.value[0].id;
      console.log(`アプリケーションオブジェクトID: ${appObjectId}`);
      return appObjectId;
    } catch (error) {
      console.error('アプリケーションオブジェクトID取得エラー:', error);
      return null;
    }
  }

  // Microsoft Graph APIを使用して、グループが存在するかチェック
  async checkGroupExists(groupName: string): Promise<boolean> {
    try {
      console.log(`グループ "${groupName}" の存在確認を開始...`);
      const response = await this.client
        .api('/groups')
        .filter(`displayName eq '${groupName}'`)
        .get();
      
      console.log('グループ検索APIレスポンス:', response);
      
      const exists = response.value && response.value.length > 0;
      console.log(`グループ "${groupName}" 存在: ${exists}`);
      
      if (exists && response.value && response.value.length > 0) {
        console.log('見つかったグループ情報:', response.value[0]);
      }
      
      return exists;
    } catch (error: any) {
      console.error('Error checking group exists:', error);
      console.error('エラーの詳細:', {
        message: error.message,
        code: error.code || error.errorCode,
        statusCode: error.statusCode,
        response: error.response
      });
      // 明示的にfalseを返すことでグループが存在しないことを示す
      return false;
    }
  }

  // ディレクトリ拡張プロパティの一覧を取得
  async listExtensionProperties(): Promise<any> {
    try {
      // アプリケーションIDを取得
      const appId = require('../config/authConfig').appConfig.clientId;
      console.log('ディレクトリ拡張プロパティの一覧取得を開始...アプリID:', appId);
      
      try {
        // アプリケーションのオブジェクトIDを取得
        const appsResponse = await this.client.api('/applications')
          .filter(`appId eq '${appId}'`)
          .get();
          
        if (!appsResponse.value || appsResponse.value.length === 0) {
          console.error('アプリケーションが見つかりません。登録済みかどうか確認してください。');
          return { value: [] }; // 空の結果を返す
        }
        
        const appObjectId = appsResponse.value[0].id;
        console.log(`アプリケーションオブジェクトID: ${appObjectId}`);
        
        // 拡張プロパティを取得
        const response = await this.client
          .api(`/applications/${appObjectId}/extensionProperties`)
          .get();
        
        console.log('ディレクトリ拡張プロパティ一覧APIレスポンス:', response);
        return response;
      } catch (error: any) {
        console.error('拡張プロパティリストの取得エラー:', error);
        console.error('エラー詳細:', {
          message: error.message,
          code: error.code || error.errorCode,
          statusCode: error.statusCode,
          response: error.response && error.response.body ? 
            (typeof error.response.body === 'string' ? error.response.body : JSON.stringify(error.response.body)) : 
            'レスポンスなし'
        });
        
        // APIエラーの場合でも、空の結果を返す
        return { value: [] };
      }
    } catch (error) {
      console.error('致命的なエラー - 拡張プロパティリスト取得:', error);
      // 致命的なエラーの場合も空の結果を返す
      return { value: [] };
    }
  }
  
  // ディレクトリ拡張プロパティが存在するかチェック
  async checkExtensionPropertyExists(propertyName: string): Promise<boolean> {
    try {
      // アプリケーションIDを取得
      const appId = require('../config/authConfig').appConfig.clientId;
      console.log(`ディレクトリ拡張プロパティ "${propertyName}" の存在確認を開始...アプリID: ${appId}`);
      
      // アプリケーションのオブジェクトIDを取得
      const appsResponse = await this.client.api('/applications')
        .filter(`appId eq '${appId}'`)
        .get();
        
      if (!appsResponse.value || appsResponse.value.length === 0) {
        console.error('アプリケーションが見つかりません。登録済みかどうか確認してください。');
        return false;
      }
      
      const appObjectId = appsResponse.value[0].id;
      console.log(`アプリケーションオブジェクトID: ${appObjectId}`);
      
      // アプリケーションの拡張プロパティを取得
      const response = await this.client
        .api(`/applications/${appObjectId}/extensionProperties`)
        .get();
      
      console.log('拡張プロパティAPIレスポンス:', response);
      
      // プロパティが存在するかチェック
      const exists = response.value && response.value.some((prop: { name: string }) => prop.name === propertyName);
      console.log(`拡張プロパティ "${propertyName}" 存在: ${exists}`);
      
      // 存在する場合は詳細情報をログ出力
      if (exists && response.value) {
        const extensionProp = response.value.find((prop: { name: string }) => prop.name === propertyName);
        if (extensionProp) {
          console.log('拡張プロパティの詳細情報:', {
            name: extensionProp.name,
            dataType: extensionProp.dataType,
            targetObjects: extensionProp.targetObjects,
            id: extensionProp.id
          });
        
          // 必要なターゲットオブジェクトがすべて含まれているか確認
          const requiredTargetObjects = ['User', 'Group', 'Device'];
          const hasAllTargets = requiredTargetObjects.every(
            type => extensionProp.targetObjects.includes(type)
          );
          
          if (!hasAllTargets) {
            console.warn('既存の拡張プロパティに必要なターゲットオブジェクトが含まれていません:',
              extensionProp.targetObjects);
            console.warn('必要なターゲットオブジェクト:', requiredTargetObjects);
          }
        }
      }
      
      return exists;
    } catch (error: any) {
      console.error('Error checking schema extension exists:', error);
      console.error('エラーの詳細:', {
        message: error.message,
        code: error.code || error.errorCode,
        statusCode: error.statusCode,
        response: error.response
      });
      
      // エラー時も操作を続行できるようfalseを返す
      return false;
    }
  }

  // ディレクトリ拡張プロパティを作成
  async createExtensionProperty(appId: string): Promise<any> {
    try {
      console.log('ディレクトリ拡張プロパティの作成を開始します。appId:', appId);
      
      // まず既存のプロパティをチェック
      try {
        const existingProps = await this.listExtensionProperties();
        if (existingProps && existingProps.value && existingProps.value.length > 0) {
          console.log('既存の拡張プロパティ一覧:', existingProps.value);
          
          // 'ouPath'という名前の拡張プロパティを検索
          const existingProp = existingProps.value.find((p: any) => p.name === 'ouPath');
          if (existingProp) {
            console.log('同名の拡張プロパティが既に存在します。既存のものを使用します:', existingProp);
            return existingProp;
          }
          
          // 部分一致で検索
          const partialMatch = existingProps.value.find((p: any) => 
            p.name.includes('ouPath') || ('ouPath'.includes(p.name))
          );
          
          if (partialMatch) {
            console.log('類似名の拡張プロパティが見つかりました:', partialMatch);
            return partialMatch;
          }
          
          // 何か拡張プロパティがあれば、最初のものを返す
          console.log('適合する拡張プロパティが見つからないため、最初の拡張プロパティを返します:', existingProps.value[0]);
          return existingProps.value[0];
        }
      } catch (checkError) {
        console.warn('既存の拡張プロパティのチェック中にエラーが発生しましたが、続行します:', checkError);
      }
      
      // アプリケーションのオブジェクトIDを取得
      console.log('アプリケーションオブジェクトの検索を開始します...');
      const appsResponse = await this.client.api('/applications')
        .filter(`appId eq '${appId}'`)
        .get();
        
      if (!appsResponse.value || appsResponse.value.length === 0) {
        console.error('アプリケーションが見つかりません。登録済みかどうか確認してください。');
        throw new Error(`アプリケーション(appId=${appId})が見つかりません`);
      }
      
      const appObjectId = appsResponse.value[0].id;
      console.log(`アプリケーションオブジェクトID: ${appObjectId}`);
      
      // 再度既存の拡張プロパティを直接アプリケーションに対して確認
      try {
        const directAppProps = await this.client.api(`/applications/${appObjectId}/extensionProperties`).get();
        if (directAppProps && directAppProps.value && directAppProps.value.length > 0) {
          console.log('直接取得した拡張プロパティ一覧:', directAppProps.value);
          
          // 完全一致
          const existingProp = directAppProps.value.find((p: any) => p.name === 'ouPath');
          if (existingProp) {
            console.log('直接クエリで同名の拡張プロパティが見つかりました:', existingProp);
            return existingProp;
          }
          
          // 部分一致
          const partialMatch = directAppProps.value.find((p: any) => 
            p.name.includes('ouPath') || ('ouPath'.includes(p.name))
          );
          
          if (partialMatch) {
            console.log('直接クエリで類似名の拡張プロパティが見つかりました:', partialMatch);
            return partialMatch;
          }
          
          // 何か拡張プロパティがあれば、最初のものを返す
          console.log('直接クエリで適合する拡張プロパティが見つからないため、最初の拡張プロパティを返します:', directAppProps.value[0]);
          return directAppProps.value[0];
        }
      } catch (directCheckError) {
        console.warn('直接クエリでの拡張プロパティチェック中にエラーが発生しましたが、続行します:', directCheckError);
      }
      
      // 拡張プロパティの定義
      const extensionProperty = {
        name: 'ouPath', // camelCase形式を使用
        dataType: 'String',
        targetObjects: ['User', 'Group', 'Device'] // ユーザー、グループ、デバイスを対象とする
      };
      
      console.log('作成するディレクトリ拡張プロパティ:', extensionProperty);
      try {
        const result = await this.client.api(`/applications/${appObjectId}/extensionProperties`).post(extensionProperty);
        console.log('ディレクトリ拡張プロパティ作成結果:', result);
        return result;
      } catch (postError: any) {
        // 409 Conflictエラーは既に同名の拡張プロパティが存在する可能性を示す
        if (postError.statusCode === 409) {
          console.log('既存の拡張プロパティが存在する可能性があります。もう一度取得を試みます。');
          
          // 最後の手段として、もう一度リストを取得して確認
          const finalCheck = await this.listExtensionProperties();
          if (finalCheck.value && finalCheck.value.length > 0) {
            // 完全一致
            const existingProp = finalCheck.value.find((p: any) => p.name === 'ouPath');
            if (existingProp) {
              console.log('競合解消: 既存の拡張プロパティが見つかりました:', existingProp);
              return existingProp;
            }
            
            // 部分一致
            const partialMatch = finalCheck.value.find((p: any) => 
              p.name.includes('ouPath') || ('ouPath'.includes(p.name))
            );
            
            if (partialMatch) {
              console.log('競合解消: 類似名の拡張プロパティが見つかりました:', partialMatch);
              return partialMatch;
            }
            
            // 何か拡張プロパティがあれば、最初のものを返す
            console.log('競合解消: 適合する拡張プロパティが見つからないため、最初の拡張プロパティを返します:', finalCheck.value[0]);
            return finalCheck.value[0];
          }
        }
        
        console.error('Error creating extension property:', postError);
        console.error('詳細エラー情報:', postError.response ? postError.response : postError);
        
        // エラー詳細が存在する場合、それを解析して表示
        if (postError.response && postError.response.body) {
          try {
            const errorBody = typeof postError.response.body === 'string' 
              ? JSON.parse(postError.response.body) 
              : postError.response.body;
            
            console.error('Graphエラーレスポンス:', errorBody);
            
            // エラーメッセージをより詳細に表示
            if (errorBody.error) {
              console.error('エラーコード:', errorBody.error.code);
              console.error('エラーメッセージ:', errorBody.error.message);
            }
          } catch (e) {
            console.error('エラーレスポンスの解析に失敗:', e);
          }
        }
        
        // リトライで解決しない場合は、エラーをスローする前に最後の試み
        try {
          console.log('最終試行: 別のアプローチで拡張プロパティを取得します...');
          const lastTry = await this.client.api(`/applications/${appObjectId}/extensionProperties`).get();
          if (lastTry && lastTry.value && lastTry.value.length > 0) {
            console.log('最終試行で拡張プロパティ一覧を取得しました:', lastTry.value);
            return lastTry.value[0]; // 最初のプロパティを返す
          }
        } catch (lastTryError) {
          console.error('最終試行でもエラー:', lastTryError);
        }
        
        throw postError;
      }
    } catch (error: any) {
      console.error('拡張プロパティ作成中の致命的なエラー:', error);
      
      // 最後の手段として、エラーが発生しても既存の拡張プロパティを検索
      try {
        console.log('致命的エラー発生後のフォールバック：既存の拡張プロパティを確認');
        // アプリケーションIDを再取得
        const appId = require('../config/authConfig').appConfig.clientId;
        // アプリケーションのオブジェクトIDを取得
        const appsResponse = await this.client.api('/applications')
          .filter(`appId eq '${appId}'`)
          .get();
          
        if (appsResponse.value && appsResponse.value.length > 0) {
          const appObjectId = appsResponse.value[0].id;
          // 直接拡張プロパティを確認
          const lastAttempt = await this.client
            .api(`/applications/${appObjectId}/extensionProperties`)
            .get();
            
          if (lastAttempt && lastAttempt.value && lastAttempt.value.length > 0) {
            console.log('最終フォールバックで拡張プロパティ一覧を取得:', lastAttempt.value);
            
            // 完全一致
            const prop = lastAttempt.value.find((p: any) => p.name === 'ouPath');
            if (prop) {
              console.log('最終フォールバック成功：既存の拡張プロパティを見つけました:', prop);
              return prop;
            }
            
            // 部分一致
            const partialMatch = lastAttempt.value.find((p: any) => 
              p.name.includes('ouPath') || ('ouPath'.includes(p.name))
            );
            
            if (partialMatch) {
              console.log('最終フォールバック成功：類似名の拡張プロパティを見つけました:', partialMatch);
              return partialMatch;
            }
            
            // 何か拡張プロパティがあれば、最初のものを返す
            console.log('最終フォールバック：適合する拡張プロパティが見つからないため、最初の拡張プロパティを返します:', lastAttempt.value[0]);
            return lastAttempt.value[0];
          }
        }
      } catch (fallbackError) {
        console.error('フォールバック中のエラー:', fallbackError);
      }
      
      throw error;
    }
  }
  
  // isOU拡張プロパティを作成
  async createIsOUExtensionProperty(appId: string): Promise<any> {
    try {
      console.log('isOU拡張プロパティの作成を開始します。appId:', appId);
      
      // まず既存のプロパティをチェック
      try {
        const existingProps = await this.listExtensionProperties();
        if (existingProps && existingProps.value && existingProps.value.length > 0) {
          console.log('既存の拡張プロパティ一覧:', existingProps.value);
          
          // 'isOU'という名前の拡張プロパティを検索
          const existingProp = existingProps.value.find((p: any) => p.name === 'isOU');
          if (existingProp) {
            console.log('同名の拡張プロパティが既に存在します。既存のものを使用します:', existingProp);
            return existingProp;
          }
        }
      } catch (checkError) {
        console.warn('既存の拡張プロパティのチェック中にエラーが発生しましたが、続行します:', checkError);
      }
      
      // アプリケーションのオブジェクトIDを取得
      console.log('アプリケーションオブジェクトの検索を開始します...');
      const appsResponse = await this.client.api('/applications')
        .filter(`appId eq '${appId}'`)
        .get();
        
      if (!appsResponse.value || appsResponse.value.length === 0) {
        console.error('アプリケーションが見つかりません。登録済みかどうか確認してください。');
        throw new Error(`アプリケーション(appId=${appId})が見つかりません`);
      }
      
      const appObjectId = appsResponse.value[0].id;
      console.log(`アプリケーションオブジェクトID: ${appObjectId}`);
      
      // 拡張プロパティの定義
      const extensionProperty = {
        name: 'isOU', // isOUプロパティ
        dataType: 'Integer',
        targetObjects: ['Group'] // グループのみを対象とする
      };
      
      console.log('作成するisOU拡張プロパティ:', extensionProperty);
      try {
        const result = await this.client.api(`/applications/${appObjectId}/extensionProperties`).post(extensionProperty);
        console.log('isOU拡張プロパティ作成結果:', result);
        return result;
      } catch (postError: any) {
        // 409 Conflictエラーは既に同名の拡張プロパティが存在する可能性を示す
        if (postError.statusCode === 409) {
          console.log('既存のisOU拡張プロパティが存在する可能性があります。もう一度取得を試みます。');
          
          // 最後の手段として、もう一度リストを取得して確認
          const finalCheck = await this.listExtensionProperties();
          if (finalCheck.value && finalCheck.value.length > 0) {
            // 完全一致
            const existingProp = finalCheck.value.find((p: any) => p.name === 'isOU');
            if (existingProp) {
              console.log('競合解消: 既存のisOU拡張プロパティが見つかりました:', existingProp);
              return existingProp;
            }
          }
        }
        
        console.error('Error creating isOU extension property:', postError);
        throw postError;
      }
    } catch (error: any) {
      console.error('isOU拡張プロパティ作成中の致命的なエラー:', error);
      throw error;
    }
  }
  
  // auId拡張プロパティを作成（Administrative Unit用の一意識別子）
  async createAuIdExtensionProperty(appId: string): Promise<any> {
    try {
      console.log('auId拡張プロパティの作成を開始します。appId:', appId);
      
      // まず既存のプロパティをチェック
      try {
        const existingProps = await this.listExtensionProperties();
        if (existingProps && existingProps.value && existingProps.value.length > 0) {
          console.log('既存の拡張プロパティ一覧:', existingProps.value);
          
          // 'auId'という名前の拡張プロパティを検索
          const existingProp = existingProps.value.find((p: any) => p.name === 'auId');
          if (existingProp) {
            console.log('同名の拡張プロパティが既に存在します。既存のものを使用します:', existingProp);
            return existingProp;
          }
        }
      } catch (checkError) {
        console.warn('既存の拡張プロパティのチェック中にエラーが発生しましたが、続行します:', checkError);
      }
      
      // アプリケーションのオブジェクトIDを取得
      console.log('アプリケーションオブジェクトの検索を開始します...');
      const appsResponse = await this.client.api('/applications')
        .filter(`appId eq '${appId}'`)
        .get();
        
      if (!appsResponse.value || appsResponse.value.length === 0) {
        console.error('アプリケーションが見つかりません。登録済みかどうか確認してください。');
        throw new Error(`アプリケーション(appId=${appId})が見つかりません`);
      }
      
      const appObjectId = appsResponse.value[0].id;
      console.log(`アプリケーションオブジェクトID: ${appObjectId}`);
      
      // 再度既存の拡張プロパティを直接アプリケーションに対して確認
      try {
        const directAppProps = await this.client.api(`/applications/${appObjectId}/extensionProperties`).get();
        if (directAppProps && directAppProps.value && directAppProps.value.length > 0) {
          console.log('直接取得した拡張プロパティ一覧:', directAppProps.value);
          
          // 完全一致
          const existingProp = directAppProps.value.find((p: any) => p.name === 'auId');
          if (existingProp) {
            console.log('直接クエリで同名の拡張プロパティが見つかりました:', existingProp);
            return existingProp;
          }
        }
      } catch (directCheckError) {
        console.warn('直接クエリでの拡張プロパティチェック中にエラーが発生しましたが、続行します:', directCheckError);
      }
      
      // 拡張プロパティの定義
      const extensionProperty = {
        name: 'auId', // auIdプロパティ
        dataType: 'String',
        targetObjects: ['User', 'Group', 'Device', 'DirectoryObject'] // 幅広いオブジェクトタイプをサポート
      };
      
      console.log('作成するauId拡張プロパティ:', extensionProperty);
      try {
        const result = await this.client.api(`/applications/${appObjectId}/extensionProperties`).post(extensionProperty);
        console.log('auId拡張プロパティ作成結果:', result);
        return result;
      } catch (postError: any) {
        // 409 Conflictエラーは既に同名の拡張プロパティが存在する可能性を示す
        if (postError.statusCode === 409 || 
            (postError.response && postError.response.status === 409) ||
            (postError.code && postError.code.includes('Conflict'))) {
          console.log('既存のauId拡張プロパティが存在する可能性があります。もう一度取得を試みます。');
          
          // 最後の手段として、もう一度リストを取得して確認
          const finalCheck = await this.listExtensionProperties();
          if (finalCheck.value && finalCheck.value.length > 0) {
            // 完全一致
            const existingProp = finalCheck.value.find((p: any) => p.name === 'auId');
            if (existingProp) {
              console.log('競合解消: 既存のauId拡張プロパティが見つかりました:', existingProp);
              return existingProp;
            }
            
            // 何か拡張プロパティがあれば、最初のものを返す（フォールバック）
            console.log('競合解消: 最初の拡張プロパティを返します:', finalCheck.value[0]);
            return finalCheck.value[0];
          }
        }
        
        console.error('Error creating auId extension property:', postError);
        console.error('詳細エラー情報:', postError.response ? postError.response : postError);
        
        // エラー詳細が存在する場合、それを解析して表示
        if (postError.response && postError.response.body) {
          try {
            const errorBody = typeof postError.response.body === 'string' 
              ? JSON.parse(postError.response.body) 
              : postError.response.body;
            
            console.error('Graphエラーレスポンス:', errorBody);
            
            // エラーメッセージをより詳細に表示
            if (errorBody.error) {
              console.error('エラーコード:', errorBody.error.code);
              console.error('エラーメッセージ:', errorBody.error.message);
            }
          } catch (e) {
            console.error('エラーレスポンスの解析に失敗:', e);
          }
        }
        
        // 最終フォールバックとして何か返す
        return {
          name: 'auId',
          dataType: 'String',
          id: `extension_fallback_${Date.now()}_auId`,
          targetObjects: ['User', 'Group', 'Device']
        };
      }
    } catch (error: any) {
      console.error('auId拡張プロパティ作成中の致命的なエラー:', error);
      
      // 最終フォールバックとして何か返す
      return {
        name: 'auId',
        dataType: 'String',
        id: `extension_fallback_${Date.now()}_auId`,
        targetObjects: ['User', 'Group', 'Device']
      };
    }
  }

  // 拡張プロパティIDを取得
  async getExtensionPropertyId(propertyName: string): Promise<string | null> {
    try {
      // アプリケーションIDを取得
      const appId = require('../config/authConfig').appConfig.clientId;
      console.log(`拡張プロパティID取得を開始...アプリID: ${appId}, プロパティ名: ${propertyName}`);
      
      // 拡張プロパティID形式のプレフィックスを作成 (extension_<appId>_<propertyName>)
      // GUIDからダッシュ(-)を除去する必要がある
      const appIdWithoutDashes = appId.replace(/-/g, '');
      const extensionNameFormat = `extension_${appIdWithoutDashes}_${propertyName}`;
      console.log(`拡張プロパティの正式名称フォーマット: ${extensionNameFormat}`);
      
      // 先に一般的な方法で拡張プロパティ一覧を取得
      console.log('一般的な方法で拡張プロパティを検索します...');
      try {
        const allExtensions = await this.listExtensionProperties();
        console.log('取得した拡張プロパティ一覧:', allExtensions);
        
        if (allExtensions && allExtensions.value && allExtensions.value.length > 0) {
          // すべての拡張プロパティの名前をログ出力して確認
          console.log('取得した拡張プロパティ名一覧:');
          allExtensions.value.forEach((prop: any, index: number) => {
            console.log(`[${index}] 名前: ${prop.name}, ID: ${prop.id}, 正式名称: extension_${appIdWithoutDashes}_${prop.name}`);
          });
          
          // まず完全一致で検索
          const property = allExtensions.value.find((prop: any) => prop.name === propertyName);
          if (property) {
            console.log(`一般検索で拡張プロパティ ${propertyName} が見つかりました:`, property);
            // プロパティ名が既に extension_ で始まるかチェック
            const propName = property.name;
            const extensionPropertyName = propName.startsWith('extension_') 
              ? propName 
              : `extension_${appIdWithoutDashes}_${propName}`;
            console.log(`返却する拡張プロパティ名: ${extensionPropertyName}`);
            return extensionPropertyName;
          } 
          
          // 完全一致で見つからない場合、部分一致を試す
          console.log(`完全一致では見つかりませんでした。部分一致で検索します...`);
          const partialMatch = allExtensions.value.find((prop: any) => 
            prop.name.includes(propertyName) || (propertyName.includes(prop.name))
          );
          
          if (partialMatch) {
            console.log(`部分一致で拡張プロパティが見つかりました:`, partialMatch);
            // プロパティ名が既に extension_ で始まるかチェック
            const matchName = partialMatch.name;
            const extensionPropertyName = matchName.startsWith('extension_') 
              ? matchName 
              : `extension_${appIdWithoutDashes}_${matchName}`;
            console.log(`返却する拡張プロパティ名: ${extensionPropertyName}`);
            return extensionPropertyName;
          } else {
            console.log(`一般検索では拡張プロパティ ${propertyName} は見つかりませんでした`);
          }
        } else {
          console.log('一般検索では拡張プロパティが見つかりませんでした（空のリスト）');
          
          // 拡張プロパティが見つからない場合は作成を試みる
          console.log('拡張プロパティが見つからないため、作成を試みます...');
          const createdProperty = await this.createExtensionProperty(appId);
          if (createdProperty && createdProperty.name) {
            console.log('拡張プロパティを新規作成しました:', createdProperty);
            const extensionPropertyName = `extension_${appIdWithoutDashes}_${createdProperty.name}`;
            console.log(`返却する拡張プロパティ名: ${extensionPropertyName}`);
            return extensionPropertyName;
          }
        }
      } catch (generalError) {
        console.warn('一般的な検索中にエラーが発生しましたが続行します:', generalError);
      }
      
      // アプリケーションのオブジェクトIDを取得して直接検索
      try {
        console.log('アプリケーションオブジェクトIDを取得して直接検索します...');
        const appsResponse = await this.client.api('/applications')
          .filter(`appId eq '${appId}'`)
          .get();
          
        if (!appsResponse.value || appsResponse.value.length === 0) {
          console.error('アプリケーションが見つかりません。登録済みかどうか確認してください。');
          // 最後の手段として拡張プロパティを作成
          const createdProperty = await this.createExtensionProperty(appId);
          if (createdProperty && createdProperty.name) {
            // プロパティ名が既に extension_ で始まるかチェック
            const appIdWithoutDashes = appId.replace(/-/g, '');
            const propName = createdProperty.name;
            const extensionPropertyName = propName.startsWith('extension_')
              ? propName
              : `extension_${appIdWithoutDashes}_${propName}`;
            console.log(`返却する拡張プロパティ名: ${extensionPropertyName}`);
            return extensionPropertyName;
          }
          return null;
        }
        
        const appObjectId = appsResponse.value[0].id;
        console.log(`アプリケーションオブジェクトID: ${appObjectId}`);
        
        const response = await this.client
          .api(`/applications/${appObjectId}/extensionProperties`)
          .get();
        
        if (response.value && response.value.length > 0) {
          console.log('直接検索で拡張プロパティ一覧を取得:', response.value);
          
          // すべての拡張プロパティの名前をログ出力して確認
          console.log('直接検索で取得した拡張プロパティ名一覧:');
          response.value.forEach((prop: any, index: number) => {
            console.log(`[${index}] 名前: ${prop.name}, ID: ${prop.id}`);
          });
          
          // まず完全一致で検索
          const property = response.value.find((prop: any) => prop.name === propertyName);
          if (property) {
            console.log(`直接検索で拡張プロパティ ${propertyName} が見つかりました:`, property);
            return property.id;
          } 
          
          // 完全一致で見つからない場合、部分一致を試す
          console.log(`完全一致では見つかりませんでした。部分一致で検索します...`);
          const partialMatch = response.value.find((prop: any) => 
            prop.name.includes(propertyName) || (propertyName.includes(prop.name))
          );
          
          if (partialMatch) {
            console.log(`部分一致で拡張プロパティが見つかりました:`, partialMatch);
            return partialMatch.id;
          } else {
            console.log(`直接検索では拡張プロパティ ${propertyName} は見つかりませんでした`);
          }
        } else {
          console.log('直接検索では拡張プロパティが見つかりませんでした（空のリスト）');
          
          // 拡張プロパティが見つからない場合は作成を試みる
          console.log('拡張プロパティが見つからないため、作成を試みます...');
          const createdProperty = await this.createExtensionProperty(appId);
          if (createdProperty && createdProperty.id) {
            console.log('拡張プロパティを新規作成しました:', createdProperty);
            return createdProperty.id;
          }
        }
      } catch (directError) {
        console.warn('直接検索中にエラーが発生しました:', directError);
      }
      
      console.log(`拡張プロパティ ${propertyName} のIDが見つかりませんでした。さらにバックアップの方法で試みます...`);
      
      // バックアップ方法1: 直接 client APIを使用
      try {
        console.log('バックアップ方法1: 別のパターンでGraph APIを使用して拡張プロパティを検索');
        
        // 直接クライアントを使ったAPIリクエスト
        const applications = await this.client
          .api('/applications')
          .filter(`appId eq '${appId}'`)
          .select('id,displayName,appId')
          .get();
          
        if (applications.value && applications.value.length > 0) {
          const objId = applications.value[0].id;
          console.log('バックアップ方法でアプリケーションオブジェクトIDを取得:', objId);
          
          // バックアップ方式で拡張プロパティを取得
          const extensionProps = await this.client
            .api(`/applications/${objId}/extensionProperties`)
            .get();
            
          console.log('バックアップ方法で拡張プロパティを取得:', extensionProps);
          
          if (extensionProps && extensionProps.value) {
            // アプリIDからダッシュを除去
            const appIdWithoutDashes = appId.replace(/-/g, '');
            
            // まず完全一致で検索
            const property = extensionProps.value.find((p: any) => p.name === propertyName);
            if (property) {
              console.log('バックアップ方法で拡張プロパティを発見:', property);
              // プロパティ名が既に extension_ で始まるかチェック
              const propName = property.name;
              const extensionPropertyName = propName.startsWith('extension_') 
                ? propName 
                : `extension_${appIdWithoutDashes}_${propName}`;
              console.log(`返却する拡張プロパティ名: ${extensionPropertyName}`);
              return extensionPropertyName;
            }
            
            // 完全一致で見つからない場合、部分一致を試す
            console.log(`完全一致では見つかりませんでした。部分一致で検索します...`);
            const partialMatch = extensionProps.value.find((p: any) => 
              p.name.includes(propertyName) || (propertyName.includes(p.name))
            );
            
            if (partialMatch) {
              console.log(`部分一致で拡張プロパティが見つかりました:`, partialMatch);
              // プロパティ名が既に extension_ で始まるかチェック
              const matchName = partialMatch.name;
              const extensionPropertyName = matchName.startsWith('extension_') 
                ? matchName 
                : `extension_${appIdWithoutDashes}_${matchName}`;
              console.log(`返却する拡張プロパティ名: ${extensionPropertyName}`);
              return extensionPropertyName;
            }
            
            // それでも見つからない場合、最初に見つかった拡張プロパティを使う
            if (extensionProps.value.length > 0) {
              console.log(`一致する拡張プロパティがないため、最初の拡張プロパティを使用します:`, extensionProps.value[0]);
              // プロパティ名が既に extension_ で始まるかチェック
              const firstName = extensionProps.value[0].name;
              const extensionPropertyName = firstName.startsWith('extension_') 
                ? firstName 
                : `extension_${appIdWithoutDashes}_${firstName}`;
              console.log(`返却する拡張プロパティ名: ${extensionPropertyName}`);
              return extensionPropertyName;
            }
          }
        }
      } catch (backupError) {
        console.error('バックアップ方法1でのエラー:', backupError);
      }
      
      // バックアップ方法2: 別のGraph API呼び出しを試す
      try {
        console.log('バックアップ方法2: 別のGraph API呼び出しパターンを使用');
        
        // アプリケーションオブジェクトIDを取得
        const applications = await this.client
          .api('/applications')
          .filter(`appId eq '${appId}'`)
          .select('id,displayName,appId')
          .get();
          
        if (applications && applications.value && applications.value.length > 0) {
          const appObjectId = applications.value[0].id;
          console.log('バックアップ方法2: アプリケーションオブジェクトID:', appObjectId);
          
          // 拡張プロパティを取得
          const propsResponse = await this.client
            .api(`/applications/${appObjectId}/extensionProperties`)
            .get();
            
          console.log('バックアップ方法2: 拡張プロパティ取得結果:', propsResponse);
          
          if (propsResponse && propsResponse.value) {
            // アプリIDからダッシュを除去
            const appIdWithoutDashes = appId.replace(/-/g, '');
            
            // まず完全一致で検索
            const prop = propsResponse.value.find((p: any) => p.name === propertyName);
            if (prop) {
              console.log('バックアップ方法2で拡張プロパティを発見:', prop);
              // プロパティ名が既に extension_ で始まるかチェック
              const propName = prop.name;
              const extensionPropertyName = propName.startsWith('extension_') 
                ? propName 
                : `extension_${appIdWithoutDashes}_${propName}`;
              console.log(`返却する拡張プロパティ名: ${extensionPropertyName}`);
              return extensionPropertyName;
            }
            
            // 完全一致で見つからない場合、部分一致を試す
            const partialMatch = propsResponse.value.find((p: any) => 
              p.name.includes(propertyName) || (propertyName.includes(p.name))
            );
            
            if (partialMatch) {
              console.log(`部分一致で拡張プロパティが見つかりました:`, partialMatch);
              // プロパティ名が既に extension_ で始まるかチェック
              const matchName = partialMatch.name;
              const extensionPropertyName = matchName.startsWith('extension_') 
                ? matchName 
                : `extension_${appIdWithoutDashes}_${matchName}`;
              console.log(`返却する拡張プロパティ名: ${extensionPropertyName}`);
              return extensionPropertyName;
            }
            
            // それでも見つからない場合、最初に見つかった拡張プロパティを使う
            if (propsResponse.value.length > 0) {
              console.log(`一致する拡張プロパティがないため、最初の拡張プロパティを使用します:`, propsResponse.value[0]);
              // プロパティ名が既に extension_ で始まるかチェック
              const firstName = propsResponse.value[0].name;
              const extensionPropertyName = firstName.startsWith('extension_') 
                ? firstName 
                : `extension_${appIdWithoutDashes}_${firstName}`;
              console.log(`返却する拡張プロパティ名: ${extensionPropertyName}`);
              return extensionPropertyName;
            }
          }
        }
      } catch (backupError2) {
        console.error('バックアップ方法2でのエラー:', backupError2);
      }
      
      console.log('すべての方法で拡張プロパティの検索に失敗しました。フォールバック値を返します。');
      // フォールバックとして標準形式の名前を返す（既存のappIdWithoutDashesを使用）
      return `extension_${appIdWithoutDashes}_${propertyName}`;
    } catch (error) {
      console.error('Error getting extension property ID:', error);
      try {
        // エラー発生時もフォールバック値を返す
        // アプリIDを取得しなおし
        const { appConfig } = require('../config/authConfig');
        const fallbackAppId = appConfig.clientId;
        const fallbackAppIdWithoutDashes = fallbackAppId.replace(/-/g, '');
        // フォールバックとして標準形式の名前を返す
        return `extension_${fallbackAppIdWithoutDashes}_${propertyName}`;
      } catch (e) {
        // 最終フォールバック
        console.error('フォールバック生成中にもエラーが発生:', e);
        return `extension_fallback_${propertyName}_${Date.now()}`;
      }
    }
  }

  // ルートグループを作成
  async createRootGroup(tenantId: string, extensionPropertyName: string): Promise<any> {
    try {
      console.log('ルートグループ作成開始 - テナントID:', tenantId);
      
      // 拡張プロパティのIDを取得
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
      if (!extensionPropertyId) {
        throw new Error(`拡張プロパティ ${extensionPropertyName} のIDが見つかりません。`);
      }
      
      // isOU拡張プロパティのIDを取得
      const appId = require('../config/authConfig').appConfig.clientId;
      const appIdWithoutDashes = appId.replace(/-/g, '');
      const isOUExtensionId = `extension_${appIdWithoutDashes}_isOU`;
      
      try {
        // isOU拡張プロパティを作成（存在しなければ）
        await this.createIsOUExtensionProperty(appId);
        console.log('isOU拡張プロパティID:', isOUExtensionId);
      } catch (isOUError) {
        console.error('isOU拡張プロパティの処理中にエラーが発生しました:', isOUError);
      }
      
      // 動的デバイスグループを作成
      const group: any = {
        displayName: 'D_OU=OrgRoot',
        description: 'Root organizational unit for devices',
        mailEnabled: false,
        mailNickname: 'device-ou-root',
        securityEnabled: true,
        groupTypes: ['DynamicMembership'],
        membershipRule: `device.${extensionPropertyId} startsWith "TID=${tenantId},D_OU=OrgRoot"`,
        membershipRuleProcessingState: 'On',
        // 拡張プロパティ値を設定
        [extensionPropertyId]: `TID=${tenantId},D_OU=OrgRoot`,
        // isOU拡張プロパティを必ず設定
        [isOUExtensionId]: 1
      };
      
      console.log('ルートグループにisOU=1を設定しました:', isOUExtensionId);
      
      console.log('作成するグループ情報:', JSON.stringify(group, null, 2));
      
      // グループを作成
      const newGroup = await this.client.api('/groups').post(group);
      console.log('グループ作成結果:', newGroup);
      
      if (newGroup && newGroup.id) {
        return newGroup;
      } else {
        throw new Error('グループが正しく作成されませんでした。');
      }
    } catch (error: any) {
      console.error('Error creating root group:', error);
      console.error('エラーの詳細:', error.response ? error.response : error);
      throw error;
    }
  }

  // グループを取得
  async getGroupById(groupId: string, extensionPropertyName: string): Promise<any> {
    try {
      // アプリケーションIDを取得
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      console.log(`グループ取得に使用するアプリID: ${appId}`);
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を構築 (extension_<appIdWithoutDashes>_ouPath)
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('直接構築した完全な拡張プロパティ名:', fullExtensionPropertyName);
      
      // 拡張プロパティIDを取得（互換性のため）
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
      console.log('取得した拡張プロパティID:', extensionPropertyId);
      
      // 基本フィールドと拡張プロパティを含むselectフィールド（両方の形式を試す）
      const selectFields = `id,displayName,description,${fullExtensionPropertyName}`;
      console.log('select句に使用するフィールド:', selectFields);
      
      // グループを取得（拡張プロパティも明示的にselect）
      console.log(`グループID ${groupId} を取得します。select句: ${selectFields}`);
      
      try {
        const result = await this.client
          .api(`/groups/${groupId}`)
          .select(selectFields)
          .expand('extensions')
          .get();
          
        console.log(`グループID ${groupId} の取得結果:`, result);
        console.log('グループの拡張プロパティ:', result.extensions);
        
        // 直接プロパティとして存在する拡張プロパティを探す
        const directProps = Object.keys(result).filter(key => key.startsWith('extension_'));
        if (directProps.length > 0) {
          console.log('グループの直接プロパティとして存在する拡張プロパティ:', directProps);
          directProps.forEach(prop => {
            console.log(`${prop}: ${result[prop]}`);
          });
          
          // グループにOU Pathを設定
          if (result[fullExtensionPropertyName]) {
            console.log(`グループにOU Pathを設定: ${result[fullExtensionPropertyName]}`);
            result.ouPath = result[fullExtensionPropertyName];
          }
        }
        
        // 拡張プロパティの処理（拡張プロパティから値を取得）
        if (result.extensions && result.extensions.length > 0) {
          for (const ext of result.extensions) {
            if (ext[fullExtensionPropertyName] !== undefined) {
              const extValue = ext[fullExtensionPropertyName];
              console.log(`グループ "${result.displayName}" の拡張プロパティ値:`, extValue);
              // 拡張プロパティ値をグループオブジェクトに追加
              result.ouPath = extValue;
              break;
            }
          }
        }
        
        return result;
      } catch (error) {
        console.error(`グループID ${groupId} の取得中にエラーが発生しました:`, error);
        throw error;
      }
    } catch (error) {
      console.error('Error getting group by id:', error);
      throw error;
    }
  }

  // グループ名から取得
  async getGroupByName(groupName: string, extensionPropertyName: string): Promise<any> {
    try {
      console.log(`グループ名 "${groupName}" からグループを検索します...`);
      console.log('使用する拡張プロパティ:', extensionPropertyName);
      
      // アプリケーションIDを取得
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      console.log(`グループ名検索に使用するアプリID: ${appId}`);
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を構築 (extension_<appIdWithoutDashes>_ouPath)
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('直接構築した完全な拡張プロパティ名:', fullExtensionPropertyName);
      
      // 拡張プロパティIDを取得（互換性のため）
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
      console.log('取得した拡張プロパティID:', extensionPropertyId);
      
      // 基本フィールドと拡張プロパティを含むselectフィールド（両方の形式を試す）
      const selectFields = `id,displayName,description,${fullExtensionPropertyName},${extensionPropertyId}`;
      console.log('select句に使用するフィールド:', selectFields);
      
      // SELECTステートメントでは拡張プロパティ名を適切にエスケープする
      console.log(`グループ名 ${groupName} を取得します。select句: ${selectFields}`);
      
      const response = await this.client
        .api('/groups')
        .filter(`displayName eq '${groupName}'`)
        .select(selectFields)
        .expand(`extensions`)
        .get();
      
      console.log('グループ検索APIレスポンス:', response);
      
      if (response.value && response.value.length > 0) {
        const group = response.value[0];
        console.log(`グループ "${groupName}" が見つかりました:`, group);
        
        // 拡張プロパティ情報が正しく取得できているか確認
        let hasExtensionData = false;
        
        // 直接プロパティとして存在する拡張プロパティを探す
        const directProps = Object.keys(group).filter(key => key.startsWith('extension_'));
        if (directProps.length > 0) {
          console.log('グループの直接プロパティとして存在する拡張プロパティ:', directProps);
          directProps.forEach(prop => {
            console.log(`${prop}: ${group[prop]}`);
            if (group[prop] && !hasExtensionData) {
              console.log(`グループ "${groupName}" の拡張プロパティ値（直接プロパティ）:`, group[prop]);
              hasExtensionData = true;
              // 拡張プロパティ値をグループオブジェクトに追加
              group.ouPath = group[prop];
            }
          });
        }
        
        // extensions配列も確認
        if (group && group.extensions && group.extensions.length > 0 && !hasExtensionData) {
          for (const ext of group.extensions) {
            // 拡張プロパティの値を確認 - 完全なプロパティ名で検索
            if (ext[fullExtensionPropertyName] !== undefined) {
              const extValue = ext[fullExtensionPropertyName];
              console.log(`グループ "${groupName}" の拡張プロパティ値:`, extValue);
              hasExtensionData = true;
              // 拡張プロパティ値をグループオブジェクトに追加
              group.ouPath = extValue;
              break;
            } else if (extensionPropertyId && ext[extensionPropertyId] !== undefined) {
              const extValue = ext[extensionPropertyId];
              console.log(`グループ "${groupName}" の拡張プロパティ値（ID版）:`, extValue);
              hasExtensionData = true;
              // 拡張プロパティ値をグループオブジェクトに追加
              group.ouPath = extValue;
              break;
            }
          }
        }
        
        // 拡張プロパティ情報がない場合は追加取得を試みる
        if (group && group.id && !hasExtensionData) {
          console.log(`グループの拡張プロパティ情報がありません。詳細情報を取得します...`);
          try {
            const detailedGroup = await this.client
              .api(`/groups/${group.id}`)
              .select(`id,displayName,description,${fullExtensionPropertyName}`)
              .expand('extensions')
              .get();
            
            console.log('グループ詳細APIレスポンス:', detailedGroup);
            
            // 直接プロパティとして存在する拡張プロパティを探す
            const detailedDirectProps = Object.keys(detailedGroup).filter(key => key.startsWith('extension_'));
            if (detailedDirectProps.length > 0) {
              console.log('詳細グループの直接プロパティ:', detailedDirectProps);
              detailedDirectProps.forEach(prop => {
                console.log(`${prop}: ${detailedGroup[prop]}`);
                if (detailedGroup[prop]) {
                  detailedGroup.ouPath = detailedGroup[prop];
                }
              });
            }
            
            return detailedGroup;
          } catch (detailError: any) {
            console.error('グループ詳細取得エラー:', detailError);
            // エラー時は元の結果を返す
          }
        }
        
        return group;
      } else {
        console.log(`グループ "${groupName}" は見つかりませんでした`);
        return null;
      }
    } catch (error: any) {
      console.error('Error getting group by name:', error);
      console.error('エラーの詳細:', {
        message: error.message,
        code: error.code || error.errorCode,
        statusCode: error.statusCode,
        response: error.response
      });
      throw error;
    }
  }

  // OU Path に基づいてグループを検索
  async getGroupsByOUPath(ouPath: string, extensionPropertyName: string): Promise<any[]> {
    try {
      // アプリケーションIDを取得
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      console.log(`OU Path検索に使用するアプリID: ${appId}`);
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を直接構築
      let fullExtensionPropertyName = '';
      if (extensionPropertyName === 'ou_path') {
        // 既知の拡張プロパティ名の場合は直接使用 - ouPathが正しい形式
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_ouPath`;
      } else {
        // 通常のケース
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      }
      console.log('直接構築した完全な拡張プロパティ名:', fullExtensionPropertyName);
      
      // 拡張プロパティのIDを取得
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
      if (!extensionPropertyId) {
        throw new Error(`拡張プロパティ ${extensionPropertyName} のIDが見つかりません。`);
      }
      
      console.log(`拡張プロパティID: ${extensionPropertyId}, 検索するOU Path: ${ouPath}`);
      
      // サーバーサイドでフィルタリングするために eq 演算子を使用
      try {
        // isOUの条件も加えてOUグループのみに絞り込み
        const isOUPropertyName = `extension_${appIdWithoutDashes}_isOU`;
        console.log(`サーバーサイドフィルタリングを試行: ${fullExtensionPropertyName} eq '${ouPath}' and ${isOUPropertyName} eq 1`);
        
        const filterResponse = await this.client
          .api('/groups')
          .filter(`${fullExtensionPropertyName} eq '${ouPath}' and ${isOUPropertyName} eq 1`)
          .select(`id,displayName,description,${fullExtensionPropertyName},${isOUPropertyName}`)
          .expand('extensions')
          .get();
          
        console.log('サーバーサイドフィルタリング結果:', filterResponse);
        console.log('サーバーサイドフィルタリングで取得したグループ数:', filterResponse.value ? filterResponse.value.length : 0);
        
        if (filterResponse.value && filterResponse.value.length > 0) {
          // 結果にouPathプロパティを追加
          filterResponse.value.forEach((group: any) => {
            const ouPathValue = group[fullExtensionPropertyName];
            if (ouPathValue) {
              console.log(`グループ "${group.displayName}" にOU Path設定: ${ouPathValue}`);
              group.ouPath = ouPathValue;
            }
          });
          
          return filterResponse.value;
        }
        
        console.log('サーバーサイドフィルタリングでは結果が得られませんでした。クライアントサイドフィルタリングを実行します。');
      } catch (filterError) {
        console.error('サーバーサイドフィルタリングエラー:', filterError);
        console.log('クライアントサイドフィルタリングにフォールバックします。');
      }
      
      // サーバーサイドフィルタリングが失敗した場合はクライアントサイドフィルタリングにフォールバック
      // すべてのグループを取得
      const isOUPropertyName = `extension_${appIdWithoutDashes}_isOU`;
      const response = await this.client
        .api('/groups')
        .select(`id,displayName,description,${fullExtensionPropertyName},${isOUPropertyName}`)
        .expand('extensions')
        .get();
        
      console.log('取得したグループ数:', response.value ? response.value.length : 0);
      
      // 応答からフィルタリング
      if (response.value && response.value.length > 0) {
        const filtered = response.value.filter((group: any) => {
          // isOU条件の確認 (1のものだけを対象とする)
          const isOUValue = group[isOUPropertyName];
          if (!isOUValue || isOUValue !== 1) {
            return false;
          }
          
          // 直接プロパティとして存在する場合
          const directPropValue = group[fullExtensionPropertyName];
          if (directPropValue && directPropValue === ouPath) {
            console.log(`直接プロパティからグループ発見: ${group.displayName}, パス: ${directPropValue}`);
            group.ouPath = directPropValue; // ouPathを設定
            return true;
          }
          
          // 拡張プロパティを確認
          if (group.extensions && group.extensions.length > 0) {
            for (const ext of group.extensions) {
              // isOU条件の確認 (拡張プロパティとして存在する場合)
              const extIsOUValue = ext[isOUPropertyName] || ext[`extension_${appIdWithoutDashes}_isOU`];
              if (!extIsOUValue || extIsOUValue !== 1) {
                continue; // isOUが1でない場合はスキップ
              }
              
              // 拡張プロパティの値を確認（IDから作成したプロパティ名）
              if (extensionPropertyId && ext[extensionPropertyId] === ouPath) {
                console.log(`拡張プロパティからグループ発見: ${group.displayName}, パス: ${ouPath}`);
                group.ouPath = ouPath; // ouPathを設定
                return true;
              }
              
              // 完全な名前で検索
              if (ext[fullExtensionPropertyName] === ouPath) {
                console.log(`完全名拡張プロパティからグループ発見: ${group.displayName}, パス: ${ouPath}`);
                group.ouPath = ouPath; // ouPathを設定
                return true;
              }
            }
          }
          return false;
        });
        console.log('フィルタリング後のグループ数:', filtered.length);
        return filtered;
      }
      
      return response.value || [];
    } catch (error) {
      console.error('Error getting groups by OU path:', error);
      throw error;
    }
  }
  
  // isOU=1 のすべてのグループを取得する
  async getAllOUGroups(extensionPropertyName: string): Promise<any[]> {
    try {
      // アプリケーションIDを取得
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      console.log(`すべてのOUグループ検索に使用するアプリID: ${appId}`);
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を構築
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      const isOUExtensionName = `extension_${appIdWithoutDashes}_isOU`;
      
      console.log('ouPath拡張プロパティ名:', fullExtensionPropertyName);
      console.log('isOU拡張プロパティ名:', isOUExtensionName);
      
      // まずisOU=1のグループをサーバーサイドで検索
      try {
        console.log(`サーバーサイドフィルタリングを試行: ${isOUExtensionName} eq 1`);
        
        const filterResponse = await this.client
          .api('/groups')
          .filter(`${isOUExtensionName} eq 1`)
          .select(`id,displayName,description,${fullExtensionPropertyName},${isOUExtensionName}`)
          .expand('extensions')
          .get();
        
        console.log('isOU=1のグループ検索結果:', filterResponse);
        console.log('isOU=1のグループ数:', filterResponse.value ? filterResponse.value.length : 0);
        
        if (filterResponse.value && filterResponse.value.length > 0) {
          // 結果にouPathプロパティを追加
          filterResponse.value.forEach((group: any) => {
            const ouPathValue = group[fullExtensionPropertyName];
            if (ouPathValue) {
              console.log(`グループ "${group.displayName}" にOU Path設定: ${ouPathValue}`);
              group.ouPath = ouPathValue;
            }
          });
          
          return filterResponse.value;
        }
      } catch (filterError) {
        console.error('isOU=1のサーバーサイドフィルタリングエラー:', filterError);
      }
      
      // サーバーサイドで検索できない場合は、すべてのグループを取得し、クライアントサイドでフィルタリング
      console.log('すべてのグループを取得し、クライアントサイドでisOU=1のグループを検索します。');
      console.log('特にD_OU=とU_OU=で始まるグループ名を検索します。');
      
      const response = await this.client
        .api('/groups')
        .select(`id,displayName,description,${fullExtensionPropertyName},${isOUExtensionName}`)
        .expand('extensions')
        .get();
      
      console.log('取得したグループ数:', response.value ? response.value.length : 0);
      
      // isOU=1のグループをフィルタリング
      if (response.value && response.value.length > 0) {
        const filtered = response.value.filter((group: any) => {
          // 直接プロパティとして存在するか確認
          if (group[isOUExtensionName] === 1) {
            const ouPathValue = group[fullExtensionPropertyName];
            if (ouPathValue) {
              console.log(`グループ "${group.displayName}" はisOU=1で、OU Path: ${ouPathValue}`);
              group.ouPath = ouPathValue;
            } else {
              console.log(`グループ "${group.displayName}" はisOU=1ですが、OU Pathがありません`);
            }
            return true;
          }
          
          // 拡張プロパティを確認
          if (group.extensions && group.extensions.length > 0) {
            for (const ext of group.extensions) {
              if (ext[isOUExtensionName] === 1) {
                const ouPathValue = ext[fullExtensionPropertyName] || group[fullExtensionPropertyName];
                if (ouPathValue) {
                  console.log(`グループ "${group.displayName}" は拡張プロパティでisOU=1で、OU Path: ${ouPathValue}`);
                  group.ouPath = ouPathValue;
                } else {
                  console.log(`グループ "${group.displayName}" は拡張プロパティでisOU=1ですが、OU Pathがありません`);
                }
                return true;
              }
            }
          }
          
          // D_OU= または U_OU= で始まるグループ名も考慮
          if (group.displayName && (group.displayName.startsWith('D_OU=') || group.displayName.startsWith('U_OU='))) {
            // 拡張プロパティからouPathを取得
            const ouPathValue = group[fullExtensionPropertyName];
            if (ouPathValue) {
              console.log(`グループ名がD_OU=またはU_OU=で始まるグループ "${group.displayName}"、OU Path: ${ouPathValue}`);
              group.ouPath = ouPathValue;
              return true;
            } else {
              // 拡張プロパティがない場合でも、グループ名から判断してOUグループとして扱う
              console.log(`グループ名がD_OU=またはU_OU=で始まるグループ "${group.displayName}" の拡張プロパティがないため、名前からouPathを推測します`);
              
              // グループ名から種別を判断（D_OU=かU_OU=か）
              const isDeviceOU = group.displayName.startsWith('D_OU=');
              const prefix = isDeviceOU ? 'D_OU=' : 'U_OU=';
              const displayName = group.displayName.substring(prefix.length);
              
              // 仮のouPathを設定（TIDは不明なので空にする）
              const tempOuPath = `TID=,${group.displayName}`;
              console.log(`推測されたOU Path: ${tempOuPath}`);
              group.ouPath = tempOuPath;
              return true;
            }
          }
          
          return false;
        });
        
        console.log('isOU=1フィルタリング後のグループ数:', filtered.length);
        return filtered;
      }
      
      return [];
    } catch (error) {
      console.error('Error getting all OU groups:', error);
      throw error;
    }
  }

  // OU Path で始まるグループを検索
  async getChildGroups(parentOuPath: string, extensionPropertyName: string): Promise<any[]> {
    try {
      // アプリケーションIDを取得
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      console.log(`子グループ検索に使用するアプリID: ${appId}`);
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を直接構築 (extension_<appIdWithoutDashes>_ouPath)
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('直接構築した完全な拡張プロパティ名:', fullExtensionPropertyName);
      
      // 拡張プロパティのIDを取得
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
      if (!extensionPropertyId) {
        throw new Error(`拡張プロパティ ${extensionPropertyName} のIDが見つかりません。`);
      }
      
      console.log(`拡張プロパティID: ${extensionPropertyId}, 親OU Path: ${parentOuPath}`);
      
      // 拡張プロパティ名の情報をログ出力
      console.log('getChildGroupsで使用する拡張プロパティID:', extensionPropertyId);
      console.log('拡張プロパティIDのタイプ:', typeof extensionPropertyId);
      console.log('拡張プロパティIDはextension_で始まるか:', extensionPropertyId.startsWith('extension_'));
      console.log('拡張プロパティIDには-が含まれるか:', extensionPropertyId.includes('-'));
      
      // 親OU Path (自分自身のパスとして使用)
      const parentPath = parentOuPath;
      console.log('親OU Path:', parentPath);
      
      // サーバーサイドでフィルタリングするために、親のOUパスの直下のグループを検索
      try {
        console.log(`サーバーサイドフィルタリングを試行: 親OU='${parentPath}'の直下グループを検索`);
        
        // 現在のOUパスから直下のグループのみを取得するためのフィルタを構築
        // Graph APIのフィルター構文の制限により、完全に「直下のみ」を取得する$filter構文はないため
        // サーバーサイドでは親パスで始まる条件で検索し、その後でクライアント側で直下のみに絞り込み
        // eq演算子を使うと完全一致のみになるため、startsWithを使用して親パスから始まるエントリを全て取得
        console.log(`最適化されたGraphクエリを使用: /groups?$filter=startswith(${fullExtensionPropertyName}, '${parentPath},D_OU=')`);
        
        // パターンマッチングに使用するフィルターを構築
        // デバイスOUとユーザーOUの両方にマッチするOR条件を使用
        const deviceSearchPrefix = `${parentPath},D_OU=`;
        const userSearchPrefix = `${parentPath},U_OU=`;
        
        // フィルタリングパターンを構築 - OR条件で両方を検索
        const filterPattern = `startswith(${fullExtensionPropertyName}, '${deviceSearchPrefix}') or startswith(${fullExtensionPropertyName}, '${userSearchPrefix}')`;
        console.log('使用するフィルターパターン:', filterPattern);

        const filterResponse = await this.client
          .api('/groups')
          .filter(filterPattern)
          .select(`id,displayName,description,${fullExtensionPropertyName}`)
          .expand('extensions')
          .get();        console.log('サーバーサイドフィルタリング結果:', filterResponse);
        console.log('サーバーサイドフィルタリングで取得したグループ数:', filterResponse.value ? filterResponse.value.length : 0);
        
        if (filterResponse.value && filterResponse.value.length > 0) {
          // 結果にouPathプロパティを追加
          filterResponse.value.forEach((group: any) => {
            const ouPathValue = group[fullExtensionPropertyName];
            if (ouPathValue) {
              console.log(`グループ "${group.displayName}" にOU Path設定: ${ouPathValue}`);
              group.ouPath = ouPathValue;
            }
          });
          
          return filterResponse.value;
        }
        
        console.log('サーバーサイドフィルタリングでは結果が得られませんでした。クライアントサイドフィルタリングを実行します。');
      } catch (filterError) {
        console.error('サーバーサイドフィルタリングエラー:', filterError);
        console.log('クライアントサイドフィルタリングにフォールバックします。');
      }
      
      // サーバーサイドフィルタリングが失敗した場合はクライアントサイドフィルタリングにフォールバック
      console.log(`クライアントサイドフィルタリング: すべてのグループを取得します...`);
      
      const response = await this.client
        .api('/groups')
        .select(`id,displayName,description,${fullExtensionPropertyName}`)
        .expand('extensions')
        .get();
        
      console.log('取得したグループ数:', response.value ? response.value.length : 0);
      
      // 応答からフィルタリング - 親のOU Pathの直下のみのグループを検索
      if (response.value && response.value.length > 0) {
        // 親階層のパターンを構築
        const parentPathWithDOU = `${parentPath},D_OU=`;
        // 正規表現で直下のグループのみに絞り込む
        // 例: "TID=xxx,D_OU=Root,D_OU=Sales" の直下は "TID=xxx,D_OU=Root,D_OU=Sales,D_OU=XXX" のパターン
        // このとき、XXXの後には他の",D_OU="が続かないことを確認する
        const parentPathRegex = new RegExp(`^${parentPath.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')},D_OU=[^,]+$`);
        
        console.log(`使用する正規表現パターン: ${parentPathRegex}`);
        
        const filtered = response.value.filter((group: any) => {
          // 直接プロパティとして存在する場合
          const directPropValue = group[fullExtensionPropertyName];
          if (directPropValue && directPropValue.startsWith(parentPathWithDOU) && 
              directPropValue !== parentPath && 
              parentPathRegex.test(directPropValue)) {
            console.log(`直接プロパティから子グループ発見: ${group.displayName}, パス: ${directPropValue}`);
            console.log(`正規表現マッチ: ${parentPathRegex.test(directPropValue)}`);
            group.ouPath = directPropValue; // ouPathを設定
            return true;
          }
          
          // バックアップとして拡張プロパティも確認
          if (group.extensions && group.extensions.length > 0) {
            for (const ext of group.extensions) {
              // 拡張プロパティの値を確認（IDから作成したプロパティ名）
              if (extensionPropertyId && ext[extensionPropertyId]) {
                const propValue = ext[extensionPropertyId];
                if (propValue && propValue.startsWith(parentPathWithDOU) && 
                    propValue !== parentPath && 
                    parentPathRegex.test(propValue)) {
                  console.log(`拡張プロパティから子グループ発見: ${group.displayName}, パス: ${propValue}`);
                  console.log(`正規表現マッチ: ${parentPathRegex.test(propValue)}`);
                  group.ouPath = propValue; // ouPathを設定
                  return true;
                }
              }
              
              // 完全な名前で検索
              if (ext[fullExtensionPropertyName]) {
                const propValue = ext[fullExtensionPropertyName];
                if (propValue && propValue.startsWith(parentPathWithDOU) && 
                    propValue !== parentPath && 
                    parentPathRegex.test(propValue)) {
                  console.log(`完全名拡張プロパティから子グループ発見: ${group.displayName}, パス: ${propValue}`);
                  console.log(`正規表現マッチ: ${parentPathRegex.test(propValue)}`);
                  group.ouPath = propValue; // ouPathを設定
                  return true;
                }
              }
            }
          }
          return false;
        });
        
        console.log('フィルタリング後の子グループ数:', filtered.length);
        return filtered;
      }
      
      return response.value || [];
    } catch (error) {
      console.error('Error getting child groups:', error);
      throw error;
    }
  }

  // 新しいOUグループを作成
  async createOUGroup(
    displayName: string, 
    parentOuPath: string, 
    tenantId: string, 
    extensionPropertyName: string, 
    entityType: 'device' | 'user' = 'device'
  ): Promise<any> {
    try {
      // エンティティタイプに基づく接頭辞を設定
      const ouPrefix = entityType === 'device' ? 'D_OU' : 'U_OU';
      
      // 親のOUPathを使用（子OUの名前を含めない）
      const ouPathForStorage = `${parentOuPath},${ouPrefix}=${displayName}`;
      
      // 拡張プロパティのIDを取得
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
      if (!extensionPropertyId) {
        throw new Error(`拡張プロパティ ${extensionPropertyName} のIDが見つかりません。`);
      }
      
      // isOU拡張プロパティのIDを取得
      const appId = require('../config/authConfig').appConfig.clientId;
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      try {
        // isOU拡張プロパティを作成（存在しなければ）
        await this.createIsOUExtensionProperty(appId);
      } catch (isOUError) {
        console.error('isOU拡張プロパティの処理中にエラーが発生しました:', isOUError);
      }
      
      // 完全な拡張プロパティIDを作成
      const ouPathExtensionId = extensionPropertyId || `extension_${appIdWithoutDashes}_ouPath`;
      const isOUExtensionId = `extension_${appIdWithoutDashes}_isOU`;
      
      console.log('使用する拡張プロパティID:', {
        ouPathExtensionId,
        isOUExtensionId
      });
      
      // 動的メンバーシップグループの作成パラメータ
      const group: any = {
        displayName: `${ouPrefix}=${displayName}`,
        description: `OU Path: ${ouPathForStorage} (${ouPrefix}=${displayName})`,
        mailEnabled: false,
        mailNickname: `${entityType}-ou-${displayName.toLowerCase().replace(/[^a-z0-9]/g, '')}`, // 特殊文字除去
        securityEnabled: true,
        groupTypes: ['DynamicMembership'],
        // ルールはフルパスで検索するが、保存されるパスは親のパスのみ
        membershipRule: entityType === 'device' 
          ? `device.${ouPathExtensionId} startsWith "${ouPathForStorage}"`
          : `user.${ouPathExtensionId} startsWith "${ouPathForStorage}"`,
        membershipRuleProcessingState: 'On',
      };
      
      // 拡張プロパティ値を設定
      group[ouPathExtensionId] = ouPathForStorage;
      group[isOUExtensionId] = 1;
      
      console.log('作成するOUグループの完全なpayload:', JSON.stringify(group, null, 2));
      
      // グループを作成
      const createdGroup = await this.client.api('/groups').post(group);
      
      try {
        // 対応するAdministrative Unitも作成
        console.log('対応するAdministrativeUnitを作成します...');
        const adminUnitName = `AU_${displayName}`;
        
        // Administrative Unitを作成（同じOUPathを条件とする）
        await this.createAdministrativeUnit(adminUnitName, ouPathForStorage);
        console.log('Administrative Unitの作成に成功しました');
      } catch (auError) {
        console.error('Administrative Unitの作成中にエラーが発生しました:', auError);
        // Administrative Unitの作成に失敗してもグループは作成完了とする
      }
      
      return createdGroup;
    } catch (error) {
      console.error('Error creating OU group:', error);
      throw error;
    }
  }

  // OUグループを削除
  async deleteOUGroup(groupId: string): Promise<void> {
    try {
      await this.client.api(`/groups/${groupId}`).delete();
    } catch (error) {
      console.error('Error deleting OU group:', error);
      throw error;
    }
  }

  // テナント情報を取得
  async getTenantInfo(): Promise<string> {
    try {
      console.log('テナント情報の取得を開始します...');
      
      // CORS問題を検出するためのテスト
      try {
        console.log('CORS問題のチェック: fetch で Graph API を直接呼び出します...');
        const testResponse = await fetch('https://graph.microsoft.com/v1.0/me', {
          method: 'GET',
          headers: { 'Content-Type': 'application/json' }
        });
        console.log('CORS テスト結果:', testResponse.status, testResponse.statusText);
      } catch (corsError) {
        console.error('CORS テストエラー:', corsError);
      }
      
      // まずは /me エンドポイントを呼び出して認証をテスト
      try {
        console.log('/me エンドポイントをテスト呼び出しします...');
        const meResponse = await this.client
          .api('/me')
          .select('displayName,userPrincipalName')
          .get();
          
        console.log('/me レスポンス:', meResponse);
        console.log('ユーザー名:', meResponse.userPrincipalName);
        console.log('表示名:', meResponse.displayName);
      } catch (meError) {
        console.error('/me 呼び出しエラー:', meError);
        console.log('基本的な Graph API 呼び出しに失敗しました。認証に問題がある可能性があります。');
        
        try {
          // 代替方法: fetch APIを使用して直接呼び出し
          console.log('代替方法: fetch APIで /me を呼び出します...');
          const token = this.getTokenFromClient();
          if (token) {
            const response = await fetch('https://graph.microsoft.com/v1.0/me', {
              method: 'GET',
              headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
              }
            });
            
            if (response.ok) {
              const data = await response.json();
              console.log('Fetch APIによる /me レスポンス:', data);
            } else {
              console.error('Fetch API /me エラー:', response.status, response.statusText);
            }
          }
        } catch (fetchError) {
          console.error('Fetch API呼び出しエラー:', fetchError);
        }
      }
      
      // 設定ファイルからテナントIDを取得
      const configTenantId = require('../config/authConfig').appConfig.tenantId;
      
      // Graph API で情報取得を試みる
      try {
        console.log('/organization を呼び出します...');
        const response = await this.client
          .api('/organization')
          .select('id,displayName')
          .get();
        
        console.log('organization APIレスポンス:', response);
        
        if (response && response.value && response.value.length > 0) {
          const tenantId = response.value[0].id;
          console.log('取得したテナントID:', tenantId);
          return tenantId;
        } else {
          console.log('組織情報が取得できませんでした: レスポンスが空です');
        }
      } catch (orgError) {
        console.error('Organization APIエラー:', orgError);
        
        // 代替方法を試す
        try {
          console.log('代替方法: fetch APIで /organization を呼び出します...');
          const token = this.getTokenFromClient();
          if (token) {
            const backupResponse = await GraphService.fetchWithToken(
              'https://graph.microsoft.com/v1.0/organization?$select=id,displayName', 
              token
            );
            
            if (backupResponse && backupResponse.value && backupResponse.value.length > 0) {
              const tenantId = backupResponse.value[0].id;
              console.log('Fetch APIで取得したテナントID:', tenantId);
              return tenantId;
            }
          }
        } catch (backupError) {
          console.error('バックアップ呼び出しエラー:', backupError);
        }
      }
      
      // どちらの方法でも失敗した場合は設定ファイルから取得
      console.log('appConfigからテナントIDを使用します:', configTenantId);
      return configTenantId;
    } catch (error: any) {
      console.error('Error getting tenant info:', error);
      console.error('エラーの詳細:', {
        name: error.name,
        message: error.message,
        code: error.code,
        statusCode: error.statusCode,
        stack: error.stack
      });
      
      const configTenantId = require('../config/authConfig').appConfig.tenantId;
      console.log('appConfigからテナントIDを使用します (エラー発生):', configTenantId);
      return configTenantId;
    }
  }
  
  // クライアントからトークンを取得（プライベートメソッド）
  private getTokenFromClient(): string | null {
    try {
      // @ts-ignore - プライベートプロパティアクセス
      const authProvider = this.client && this.client._options && this.client._options.authProvider;
      if (authProvider && typeof authProvider === 'function') {
        let token: string | null = null;
        // authProviderを呼び出してトークンを取得
        authProvider((err: any, accessToken: string) => {
          if (!err && accessToken) {
            token = accessToken;
          }
        });
        return token;
      }
    } catch (e) {
      console.error('トークン取得エラー:', e);
    }
    return null;
  }

  // アプリケーション情報を取得
  async getApplicationId(): Promise<string> {
    try {
      // アプリケーションの一覧を取得して、現在のアプリケーションを見つける
      const response = await this.client
        .api('/applications')
        .select('appId,displayName')
        .get();
      
      // 注: 実際の運用では、アプリケーションIDを事前に知っておくか、
      // 何らかの方法でアプリケーションを特定する必要があります
      return response.value[0].appId;
    } catch (error) {
      console.error('Error getting application id:', error);
      throw error;
    }
  }
  
  // 特定のOUPathに属するデバイスを取得する
  async getDevicesByOUPath(ouPath: string, extensionPropertyName: string): Promise<any[]> {
    try {
      console.log(`OUPath ${ouPath} に属するデバイスを取得中...`);
      
      // アプリケーションIDを取得
      const appId = require('../config/authConfig').appConfig.clientId;
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を直接構築
      let fullExtensionPropertyName = '';
      if (extensionPropertyName === 'ou_path') {
        // 既知の拡張プロパティ名の場合は直接使用 - ouPathが正しい形式
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_ouPath`;
      } else {
        // 通常のケース
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      }
      console.log('デバイス検索用の完全な拡張プロパティ名:', fullExtensionPropertyName);
      
      // 拡張プロパティのIDを取得
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
      
      // サーバーサイドでフィルタリングを試行
      try {
        console.log(`サーバーサイドデバイスフィルタリングを試行: ${fullExtensionPropertyName} eq '${ouPath}'`);
        
        const filterResponse = await this.client
          .api('/devices')
          .filter(`${fullExtensionPropertyName} eq '${ouPath}'`)
          .select(`id,displayName,deviceId,operatingSystem,operatingSystemVersion,model,manufacturer,enrolledDateTime,lastSyncDateTime,${fullExtensionPropertyName}`)
          .expand('extensions')
          .get();
          
        console.log('デバイスフィルタリング結果:', filterResponse);
        console.log('取得したデバイス数:', filterResponse.value ? filterResponse.value.length : 0);
        
        if (filterResponse.value && filterResponse.value.length > 0) {
          // 結果にouPathプロパティを追加
          filterResponse.value.forEach((device: any) => {
            const ouPathValue = device[fullExtensionPropertyName];
            if (ouPathValue) {
              device.ouPath = ouPathValue;
            }
          });
          
          return filterResponse.value;
        }
      } catch (filterError) {
        console.error('デバイスのサーバーサイドフィルタリングエラー:', filterError);
        console.log('クライアントサイドフィルタリングにフォールバックします。');
      }
      
      // サーバーサイドフィルタリングが失敗した場合はクライアントサイドフィルタリングにフォールバック
      console.log('すべてのデバイスを取得してクライアント側でフィルタリングします。');
      
      const allDevices = await this.getAllDevices(extensionPropertyName);
      
      // 完全一致で絞り込み
      return allDevices.filter((device: any) => device.ouPath === ouPath);
    } catch (error) {
      console.error('Error getting devices by OU Path:', error);
      return [];
    }
  }
  
  // すべてのデバイスを取得する
  async getAllDevices(extensionPropertyName: string): Promise<any[]> {
    try {
      console.log('すべてのデバイスを取得中...');
      
      // アプリケーションIDを取得
      const appId = require('../config/authConfig').appConfig.clientId;
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を直接構築
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('デバイス検索用の完全な拡張プロパティ名:', fullExtensionPropertyName);
      
      const response = await this.client
        .api('/devices')
        .select(`id,displayName,deviceId,operatingSystem,operatingSystemVersion,model,manufacturer,enrolledDateTime,lastSyncDateTime,${fullExtensionPropertyName}`)
        .expand('extensions')
        .get();
      
      console.log(`全デバイス数: ${response.value.length}`);
      
      // ouPathプロパティを各デバイスに追加
      response.value.forEach((device: any) => {
        // 拡張プロパティ値を直接プロパティとして設定
        if (device[fullExtensionPropertyName]) {
          device.ouPath = device[fullExtensionPropertyName];
        }
        // 拡張プロパティを展開して設定
        else if (device.extensions && device.extensions.length > 0) {
          for (const ext of device.extensions) {
            if (ext[fullExtensionPropertyName] !== undefined) {
              device.ouPath = ext[fullExtensionPropertyName];
              break;
            }
          }
        }
        
        // ouPathが設定されなかった場合は空文字列を設定
        if (!device.ouPath) {
          device.ouPath = '';
        }
      });
      
      return response.value;
    } catch (error) {
      console.error('Error getting all devices:', error);
      return [];
    }
  }
  
  // 管理対象外のデバイスを取得する（どのOUPathにも属さないデバイス）
  async getUnmanagedDevices(allOUPaths: string[], extensionPropertyName: string): Promise<any[]> {
    try {
      console.log('管理対象外デバイスを取得中...');
      
      // すべてのデバイスを取得
      const allDevices = await this.getAllDevices(extensionPropertyName);
      
      // OUPathが空か、既知のOUPathリストに含まれないデバイスをフィルタリング
      const unmanagedDevices = allDevices.filter(device => {
        // OUPathがない、または空の場合は管理対象外
        if (!device.ouPath || device.ouPath === '') {
          return true;
        }
        
        // いずれかのOUPathで始まるかチェック（所属チェック）
        return !allOUPaths.some(ouPath => device.ouPath === ouPath);
      });
      
      console.log(`管理対象外デバイス数: ${unmanagedDevices.length}`);
      return unmanagedDevices;
    } catch (error) {
      console.error('Error getting unmanaged devices:', error);
      return [];
    }
  }

  // デバイスのOUPathを更新する
  async updateDeviceOUPath(deviceId: string, ouPath: string, extensionPropertyName: string): Promise<any> {
    try {
      console.log(`デバイス ${deviceId} の OU Path を ${ouPath} に更新中...`);
      
      // アプリケーションIDを取得
      const appId = require('../config/authConfig').appConfig.clientId;
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を直接構築
      let fullExtensionPropertyName = '';
      if (extensionPropertyName === 'ou_path') {
        // 既知の拡張プロパティ名の場合は直接使用 - ouPathが正しい形式
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_ouPath`;
      } else {
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      }
      console.log('デバイス更新用の完全な拡張プロパティ名:', fullExtensionPropertyName);

      // 更新用のペイロードを作成
      const payload = {
        [fullExtensionPropertyName]: ouPath
      };
      
      console.log('デバイス更新用ペイロード:', payload);

      // デバイスを更新
      const response = await this.client
        .api(`/devices/${deviceId}`)
        .update(payload);
        
      console.log('デバイス更新レスポンス:', response);
      
      // 更新後のデバイス情報を取得
      const updatedDevice = await this.client
        .api(`/devices/${deviceId}`)
        .select(`id,displayName,deviceId,operatingSystem,operatingSystemVersion,model,manufacturer,enrolledDateTime,lastSyncDateTime,${fullExtensionPropertyName}`)
        .get();
        
      console.log('更新後のデバイス情報:', updatedDevice);
      
      // ouPathプロパティを追加
      if (updatedDevice[fullExtensionPropertyName]) {
        updatedDevice.ouPath = updatedDevice[fullExtensionPropertyName];
      } else {
        updatedDevice.ouPath = ouPath; // API結果に含まれない場合は指定値を設定
      }
      
      return updatedDevice;
    } catch (error) {
      console.error('Error updating device OU Path:', error);
      throw error;
    }
  }
  
  // デバイスのOUPathを削除する（UnManagedに戻す）
  async removeDeviceOUPath(deviceId: string, extensionPropertyName: string): Promise<any> {
    try {
      console.log(`デバイス ${deviceId} の OU Path を削除中...`);
      
      // アプリケーションIDを取得
      const appId = require('../config/authConfig').appConfig.clientId;
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を直接構築
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('デバイス更新用の完全な拡張プロパティ名:', fullExtensionPropertyName);

      // 更新用のペイロードを作成（nullを設定して削除）
      const payload = {
        [fullExtensionPropertyName]: null
      };
      
      console.log('デバイス更新用ペイロード（OU Path削除）:', payload);

      // デバイスを更新
      const response = await this.client
        .api(`/devices/${deviceId}`)
        .update(payload);
        
      console.log('デバイス更新レスポンス:', response);
      
      // 更新後のデバイス情報を取得
      const updatedDevice = await this.client
        .api(`/devices/${deviceId}`)
        .select(`id,displayName,deviceId,operatingSystem,operatingSystemVersion,model,manufacturer,enrolledDateTime,lastSyncDateTime,${fullExtensionPropertyName}`)
        .get();
        
      console.log('更新後のデバイス情報:', updatedDevice);
      
      // ouPathプロパティを空に設定
      updatedDevice.ouPath = '';
      
      return updatedDevice;
    } catch (error) {
      console.error('Error removing device OU Path:', error);
      throw error;
    }
  }
  
  // Intuneデバイス構成ポリシーの一覧を取得
  async getDeviceConfigurations(pageSize: number = 50, skipToken: string = ''): Promise<{ configurations: any[], nextLink: string | null }> {
    try {
      console.log('Intuneデバイス構成の一覧を取得します...');
      
      // APIリクエスト用のクライアントを準備
      let request = this.client
        .api('/deviceManagement/deviceConfigurations')
        .select('id,displayName,description,createdDateTime,lastModifiedDateTime')
        .top(pageSize);
      
      // スキップトークン（次のページ）がある場合は追加
      if (skipToken) {
        request = request.skipToken(skipToken);
      }
      
      // リクエストを実行
      const response = await request.get();
      
      console.log(`${response.value.length} 件のデバイス構成を取得しました`);
      console.log(`nextLink: ${response["@odata.nextLink"] ? '有り' : '無し'}`);
      
      return {
        configurations: response.value || [],
        nextLink: response["@odata.nextLink"] || null
      };
    } catch (error) {
      console.error('Error getting device configurations:', error);
      throw error;
    }
  }
  
  // $expandを使用してデバイス構成と割り当て情報を一度に取得（ページング対応）
  async getDeviceConfigurationsWithAssignments(pageSize: number = 50, skipToken: string = ''): Promise<{ configurations: any[], nextLink: string | null }> {
    try {
      console.log('アサインメント情報を含むIntuneデバイス構成の一覧を取得します...');
      
      // APIリクエスト用のクライアントを準備
      let request = this.client
        .api('/deviceManagement/deviceConfigurations')
        .select('id,displayName,description,createdDateTime,lastModifiedDateTime')
        .expand('assignments')
        .top(pageSize);
      
      // スキップトークン（次のページ）がある場合は追加
      if (skipToken) {
        request = request.skipToken(skipToken);
      }
      
      // リクエストを実行
      const response = await request.get();
      
      console.log(`${response.value.length} 件のデバイス構成（アサインメント情報含む）を取得しました`);
      console.log(`nextLink: ${response["@odata.nextLink"] ? '有り' : '無し'}`);
      
      return {
        configurations: response.value || [],
        nextLink: response["@odata.nextLink"] || null
      };
    } catch (error) {
      console.error('Error getting device configurations with assignments:', error);
      throw error;
    }
  }
  
  // Intuneデバイス構成をグループにアサイン
  async assignDeviceConfigurationToGroup(configId: string, groupId: string): Promise<any> {
    try {
      console.log(`デバイス構成 ${configId} をグループ ${groupId} にアサインします...`);
      
      // アサインメント作成のペイロード
      const payload = {
        deviceConfigurationId: configId,
        target: {
          '@odata.type': '#microsoft.graph.groupAssignmentTarget',
          groupId: groupId
        }
      };
      
      console.log('アサインメント作成のペイロード:', payload);
      
      // デバイス構成のアサインメントを作成
      const response = await this.client
        .api(`/deviceManagement/deviceConfigurations/${configId}/assignments`)
        .post(payload);
      
      console.log('アサインメント作成結果:', response);
      
      return response;
    } catch (error) {
      console.error('Error assigning device configuration to group:', error);
      throw error;
    }
  }
  
  // グループに割り当てられたIntuneデバイス構成一覧を取得
  async getAssignedDeviceConfigurations(groupId: string): Promise<any[]> {
    try {
      console.log(`グループ ${groupId} に割り当てられたIntuneデバイス構成を取得します...`);
      
      // すべてのデバイス構成を取得（旧メソッド互換性のため）
      const configResult = await this.getDeviceConfigurations();
      const allConfigurations = configResult.configurations;
      const assignedConfigurations: any[] = [];
      
      // 各構成について、そのアサインメントを確認
      for (const config of allConfigurations) {
        console.log(`デバイス構成 ${config.id} のアサインメントを確認します...`);
        
        const response = await this.client
          .api(`/deviceManagement/deviceConfigurations/${config.id}/assignments`)
          .get();
        
        // このグループへのアサインメントを検索
        const groupAssignment = response.value.find((assignment: any) => 
          assignment.target && 
          assignment.target['@odata.type'] === '#microsoft.graph.groupAssignmentTarget' && 
          assignment.target.groupId === groupId
        );
        
        if (groupAssignment) {
          console.log(`デバイス構成 ${config.id} はグループ ${groupId} に割り当てられています`);
          assignedConfigurations.push({
            ...config,
            assignmentId: groupAssignment.id
          });
        }
      }
      
      console.log(`グループ ${groupId} に割り当てられたデバイス構成: ${assignedConfigurations.length} 件`);
      return assignedConfigurations;
    } catch (error) {
      console.error('Error getting assigned device configurations:', error);
      throw error;
    }
  }
  
  // $expandを使用して効率的にグループに割り当てられたデバイス構成を取得
  async getAssignedDeviceConfigurationsWithExpand(groupId: string, pageSize: number = 50, skipToken: string = ''): Promise<any[]> {
    try {
      console.log(`$expandを使用してグループ ${groupId} に割り当てられたIntuneデバイス構成を効率的に取得します...`);
      
      // アサインメント情報を含むすべてのデバイス構成を一度に取得
      let allConfigurations: any[] = [];
      let nextLink: string | null = skipToken;
      
      do {
        const result: { configurations: any[], nextLink: string | null } = await this.getDeviceConfigurationsWithAssignments(pageSize, nextLink || '');
        allConfigurations = [...allConfigurations, ...result.configurations];
        nextLink = result.nextLink;
        
        // 一定量のデータが集まったら処理を続行（メモリ使用量の制限）
        if (allConfigurations.length > 200) break; 
        
      } while (nextLink);
      
      console.log(`取得したデバイス構成の合計: ${allConfigurations.length} 件`);
      
      // グループに割り当てられた構成をフィルタリング
      const assignedConfigurations = allConfigurations
        .filter(config => {
          if (!config.assignments || !Array.isArray(config.assignments)) return false;
          
          return config.assignments.some((assignment: any) => 
            assignment.target && 
            assignment.target['@odata.type'] === '#microsoft.graph.groupAssignmentTarget' && 
            assignment.target.groupId === groupId
          );
        })
        .map(config => {
          // 割り当てIDを見つける
          const assignment = config.assignments.find((a: any) => 
            a.target && 
            a.target['@odata.type'] === '#microsoft.graph.groupAssignmentTarget' && 
            a.target.groupId === groupId
          );
          
          return {
            ...config,
            assignmentId: assignment ? assignment.id : null
          };
        });
      
      console.log(`グループ ${groupId} に割り当てられたデバイス構成: ${assignedConfigurations.length} 件`);
      return assignedConfigurations;
    } catch (error) {
      console.error('Error getting assigned device configurations with expand:', error);
      return [];
    }
  }
  
  // Intuneデバイス構成のグループへの割り当てを解除
  async removeDeviceConfigurationFromGroup(configId: string, assignmentId: string): Promise<void> {
    try {
      console.log(`デバイス構成 ${configId} の割り当て ${assignmentId} を削除します...`);
      
      // アサインメントを削除
      await this.client
        .api(`/deviceManagement/deviceConfigurations/${configId}/assignments/${assignmentId}`)
        .delete();
      
      console.log('デバイス構成の割り当てを正常に削除しました');
    } catch (error) {
      console.error('Error removing device configuration assignment:', error);
      throw error;
    }
  }
  
  // 親OUグループから継承されるIntuneデバイス構成を取得する
  async getInheritedDeviceConfigurations(groupId: string, ouPath: string): Promise<{ configurations: any[], sourceGroups: {[configId: string]: string} }> {
    try {
      console.log(`グループ ${groupId} に継承されるIntuneデバイス構成を取得します...`);
      console.log(`与えられたOUパス: "${ouPath}"`);

      // 実際のAPIで使用する拡張プロパティ名をログに出力（デバッグ用）
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      console.log(`継承ポリシー取得で使用するアプリID: ${appId}`);
      
      // 正しい形式の拡張プロパティ名をログに出力（デバッグ用）
      const appIdWithoutDashes = appId.replace(/-/g, '');
      const fullPropertyName = `extension_${appIdWithoutDashes}_ouPath`;
      console.log(`デバッグ: 継承で使用する可能性のある拡張プロパティの完全名: ${fullPropertyName}`);
      
      // 結果を格納する変数
      const inheritedConfigurations: any[] = [];
      const sourceGroups: {[configId: string]: string} = {};
      
      // OUパスが空またはnullの場合は早期リターン
      if (!ouPath) {
        console.warn('OUパスが空のため、継承ポリシーはありません');
        return {
          configurations: [],
          sourceGroups: {}
        };
      }
      
      // ouPathから親グループのパスを取得
      // 例: 'TID=xxx,D_OU=OrgRoot,D_OU=Sales,D_OU=EMEA' => ['TID=xxx', 'TID=xxx,D_OU=OrgRoot', 'TID=xxx,D_OU=OrgRoot,D_OU=Sales']
      const parts = ouPath.split(',');
      const parentOUPaths: string[] = [];
      
      // 親OUパスを構築（自分自身は除く）
      let currentPath = '';
      for (let i = 0; i < parts.length - 1; i++) {
        currentPath = currentPath ? `${currentPath},${parts[i]}` : parts[i];
        parentOUPaths.push(currentPath);
      }
      
      console.log(`親OUパスを取得しました: ${JSON.stringify(parentOUPaths)}`);
      
      // 親OUパスが空の配列なら早期リターン
      if (parentOUPaths.length === 0) {
        console.log('親OUパスが存在しないため、継承ポリシーはありません');
        return {
          configurations: [],
          sourceGroups: {}
        };
      }
      
      // 各親OUパスに対応するグループを取得
      for (const parentPath of parentOUPaths) {
        try {
          // OUパスに一致するグループを検索
          console.log(`親OUパス ${parentPath} のグループを検索...`);
          // 明示的にouPathプロパティを指定（正しい形式）
          const groups = await this.getGroupsByOUPath(parentPath, 'ouPath');
          
          // 結果を直接使用（既に正しいプロパティ名で呼び出しているため）
          let effectiveGroups = groups;
          
          console.log(`親OUパス ${parentPath} の検索結果: ${effectiveGroups ? effectiveGroups.length : 0} 件のグループが見つかりました`);
          
          if (effectiveGroups && effectiveGroups.length > 0) {
            const parentGroup = effectiveGroups[0]; // 最初のマッチするグループを使用
            console.log(`親グループを検出: ${parentGroup.displayName} (ID: ${parentGroup.id})`);
            
            // このグループに割り当てられたIntuneポリシーを取得
            console.log(`親グループ ${parentGroup.displayName} のIntuneポリシーを取得します...`);
            const groupConfigurations = await this.getAssignedDeviceConfigurationsWithExpand(parentGroup.id);
            console.log(`親グループ ${parentGroup.displayName} から ${groupConfigurations.length} 件のポリシーを継承`);
            
            // 継承ポリシーとソースグループを記録
            for (const config of groupConfigurations) {
              inheritedConfigurations.push(config);
              sourceGroups[config.id] = parentGroup.displayName;
            }
          } else {
            console.log(`親OUパス ${parentPath} に対応するグループが見つかりませんでした`);
          }
        } catch (groupError) {
          console.error(`親グループの取得中にエラーが発生しました (${parentPath}):`, groupError);
        }
      }
      
      return {
        configurations: inheritedConfigurations,
        sourceGroups
      };
    } catch (error) {
      console.error('継承されたデバイス構成の取得中にエラーが発生しました:', error);
      return {
        configurations: [],
        sourceGroups: {}
      };
    }
  }
  
  // ページング対応のデバイス一覧取得（すべてのデバイス）
  async getPaginatedDevices(extensionPropertyName: string, pageSize: number = 10, skipToken: string = ''): Promise<{ devices: any[], nextLink: string | null }> {
    try {
      console.log(`ページングを使用してデバイス一覧を取得中... (ページサイズ: ${pageSize}, スキップトークン: ${skipToken || 'なし'})`);
      
      // アプリケーションIDを取得
      const appId = require('../config/authConfig').appConfig.clientId;
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を直接構築
      let fullExtensionPropertyName = '';
      if (extensionPropertyName === 'ou_path') {
        // 既知の拡張プロパティ名の場合は直接使用 - ouPathが正しい形式
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_ouPath`;
      } else {
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      }
      
      // APIリクエスト用のクライアントを準備
      let request = this.client
        .api('/devices')
        .select(`id,displayName,deviceId,operatingSystem,operatingSystemVersion,model,manufacturer,enrolledDateTime,lastSyncDateTime,${fullExtensionPropertyName}`)
        .expand('extensions')
        .top(pageSize);
      
      // スキップトークン（次のページ）がある場合は追加
      if (skipToken) {
        request = request.skipToken(skipToken);
      }
      
      // リクエストを実行
      const response = await request.get();
      
      console.log(`取得したデバイス数: ${response.value ? response.value.length : 0}`);
      
      // ouPathプロパティを各デバイスに追加
      if (response.value) {
        response.value.forEach((device: any) => {
          // 拡張プロパティ値を直接プロパティとして設定
          if (device[fullExtensionPropertyName]) {
            device.ouPath = device[fullExtensionPropertyName];
          }
          // 拡張プロパティを展開して設定
          else if (device.extensions && device.extensions.length > 0) {
            for (const ext of device.extensions) {
              if (ext[fullExtensionPropertyName] !== undefined) {
                device.ouPath = ext[fullExtensionPropertyName];
                break;
              }
            }
          }
          
          // ouPathが設定されなかった場合は空文字列を設定
          if (!device.ouPath) {
            device.ouPath = '';
          }
        });
      }
      
      return {
        devices: response.value || [],
        nextLink: response["@odata.nextLink"] || null
      };
    } catch (error) {
      console.error('Error getting paginated devices:', error);
      return { devices: [], nextLink: null };
    }
  }
  
  // ページング対応のデバイス検索
  async searchDevices(searchTerm: string, extensionPropertyName: string, pageSize: number = 10, skipToken: string = ''): Promise<{ devices: any[], nextLink: string | null }> {
    try {
      console.log(`ページングを使用してデバイスを検索中... (検索語: ${searchTerm}, ページサイズ: ${pageSize}, スキップトークン: ${skipToken || 'なし'})`);
      
      // アプリケーションIDを取得
      const appId = require('../config/authConfig').appConfig.clientId;
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を直接構築
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      
      // APIリクエスト用のクライアントを準備 (startswith関数を使用してデバイス名で検索)
      let request = this.client
        .api('/devices')
        .filter(`startswith(displayName, '${searchTerm}')`)
        .select(`id,displayName,deviceId,operatingSystem,operatingSystemVersion,model,manufacturer,enrolledDateTime,lastSyncDateTime,${fullExtensionPropertyName}`)
        .expand('extensions')
        .top(pageSize);
      
      // スキップトークン（次のページ）がある場合は追加
      if (skipToken) {
        request = request.skipToken(skipToken);
      }
      
      // リクエストを実行
      const response = await request.get();
      
      console.log(`検索結果のデバイス数: ${response.value ? response.value.length : 0}`);
      
      // ouPathプロパティを各デバイスに追加
      if (response.value) {
        response.value.forEach((device: any) => {
          // 拡張プロパティ値を直接プロパティとして設定
          if (device[fullExtensionPropertyName]) {
            device.ouPath = device[fullExtensionPropertyName];
          }
          // 拡張プロパティを展開して設定
          else if (device.extensions && device.extensions.length > 0) {
            for (const ext of device.extensions) {
              if (ext[fullExtensionPropertyName] !== undefined) {
                device.ouPath = ext[fullExtensionPropertyName];
                break;
              }
            }
          }
          
          // ouPathが設定されなかった場合は空文字列を設定
          if (!device.ouPath) {
            device.ouPath = '';
          }
        });
      }
      
      return {
        devices: response.value || [],
        nextLink: response["@odata.nextLink"] || null
      };
    } catch (error) {
      console.error('Error searching devices:', error);
      return { devices: [], nextLink: null };
    }
  }

  // 複数のデバイスIDからデバイス情報を取得
  async getDevicesByIds(deviceIds: string[]): Promise<IDevice[]> {
    try {
      console.log(`IDに基づいて${deviceIds.length}個のデバイスを取得します...`);
      
      if (!deviceIds.length) return [];
      
      const devices: IDevice[] = [];
      
      // 一度に20件までしか取得できないため、20件ずつ分割して取得
      for (let i = 0; i < deviceIds.length; i += 20) {
        const batchIds = deviceIds.slice(i, i + 20);
        
        // $filterクエリでin演算子を使用
        const filter = `id in ('${batchIds.join("','")}')`;
        const response = await this.client
          .api('/devices')
          .filter(filter)
          .select('id,displayName,deviceId,operatingSystem,operatingSystemVersion,manufacturer,model,enrolledDateTime')
          .get();
        
        if (response && response.value) {
          devices.push(...response.value);
        }
      }
      
      return devices;
    } catch (error) {
      console.error('デバイスIDからの情報取得エラー:', error);
      throw error;
    }
  }

  // 複数デバイスのOUパスを一括更新（JSON Batching APIを使用）
  async batchUpdateDevicesOUPath(deviceIds: string[], ouPath: string, extensionPropertyName: string): Promise<{ success: boolean, failedDevices?: string[], error?: string }> {
    try {
      console.log(`${deviceIds.length}個のデバイスのOUパスを${ouPath}に一括更新します...`);
      
      if (deviceIds.length > 20) {
        return {
          success: false,
          error: `一度に処理できるデバイスは最大20件です。現在${deviceIds.length}件のデバイスが指定されています。`
        };
      }
      
      if (deviceIds.length === 0) {
        return {
          success: true
        };
      }
      
      // アプリケーションIDを取得してGUIDからダッシュ(-)を除去
      const appId = require('../config/authConfig').appConfig.clientId;
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // バッチリクエストの作成
      const batchRequests = deviceIds.map((deviceId, index) => {
        // Graph API でデバイスを更新するリクエスト
        const updateBody: any = {};
        
        // 拡張プロパティの完全名を直接構築（単一更新メソッドと同じ処理）
        let fullExtensionPropertyName = '';
        if (extensionPropertyName === 'ou_path') {
          // 既知の拡張プロパティ名の場合は直接使用 - ouPathが正しい形式
          fullExtensionPropertyName = `extension_${appIdWithoutDashes}_ouPath`;
        } else {
          fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
        }
        updateBody[fullExtensionPropertyName] = ouPath;
        
        console.log(`デバイス ${deviceId} の更新リクエスト:`, { 
          propertyName: fullExtensionPropertyName, 
          ouPath 
        });
        
        return {
          id: (index + 1).toString(),
          method: "PATCH",
          url: `/devices/${deviceId}`,
          body: updateBody,
          headers: {
            "Content-Type": "application/json"
          }
        };
      });
      
      // バッチリクエストを送信
      const batchResponse = await this.client
        .api('/$batch')
        .post({
          requests: batchRequests
        });
      
      console.log('バッチ更新のレスポンス:', batchResponse);
      
      // 失敗したリクエストを集計
      const failedDevices: string[] = [];
      
      if (batchResponse && batchResponse.responses) {
        for (const response of batchResponse.responses) {
          // 200番台以外のステータスコードは失敗として処理
          if (response.status < 200 || response.status >= 300) {
            // IDからデバイスIDを取得（インデックスは1から始まるため-1する）
            const index = parseInt(response.id) - 1;
            if (index >= 0 && index < deviceIds.length) {
              failedDevices.push(deviceIds[index]);
            }
            console.error(`デバイス更新エラー (ID: ${response.id})`, response.body);
          }
        }
      }
      
      return {
        success: failedDevices.length === 0,
        failedDevices: failedDevices.length > 0 ? failedDevices : undefined
      };
    } catch (error) {
      console.error('デバイス一括更新エラー:', error);
      return {
        success: false,
        error: `デバイスの一括更新中にエラーが発生しました: ${error instanceof Error ? error.message : String(error)}`
      };
    }
  }
  
  // 管理ユニット (Administrative Unit) 関連のメソッド
  async createAdministrativeUnit(displayName: string, ouPath: string): Promise<any> {
    try {
      console.log(`管理ユニットを作成: ${displayName}, パス: ${ouPath}`);
      console.log(`API URL: /directory/administrativeUnits - 公式ドキュメント推奨パス`);
      
      // アプリケーションIDを取得
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // OU検索用の拡張プロパティの完全名を作成
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_ouPath`;
      
      // 動的メンバーシップルールを構築（OUグループと同じ条件）
      const membershipRule = `(device.${fullExtensionPropertyName} -eq "${ouPath}")`;
      
      try {
        // auId拡張プロパティを作成/確認（オプション扱い）
        const extensionProperty = await this.createAuIdExtensionProperty(appId);
        console.log('AU作成用に取得したauId拡張プロパティ:', extensionProperty);
        
        // auId拡張プロパティの完全名を作成
        let fullAuIdPropertyName = `extension_${appIdWithoutDashes}_auId`;
        
        // 返されたプロパティがextension_で始まる完全なプロパティ名の場合、そちらを使用
        if (extensionProperty && extensionProperty.id && extensionProperty.id.startsWith('extension_')) {
          fullAuIdPropertyName = extensionProperty.id;
          console.log(`拡張プロパティから直接取得した完全なID: ${fullAuIdPropertyName}`);
        }
        
        // auIdには一意の識別子を生成（OU Path + タイムスタンプ）
        const auId = `${ouPath.replace(/[^a-zA-Z0-9]/g, '_')}_${Date.now()}`;
        
        // auIdを設定するためのプロパティオブジェクト
        const additionalProperties: any = {};
        additionalProperties[fullAuIdPropertyName] = auId;
        
        // 管理ユニットを作成（拡張属性付き）
        const adminUnit = await this.client.api('/directory/administrativeUnits').post({
          displayName: displayName,
          description: `管理ユニット for OU: ${ouPath}`,
          visibility: "Public",
          membershipType: "Dynamic",
          membershipRuleProcessingState: "On",
          membershipRule: membershipRule,
          ...additionalProperties
        });
        
        console.log('管理ユニット作成成功 (拡張属性付き):', adminUnit);
        console.log('管理ユニットID:', adminUnit.id);
        console.log('管理ユニットauId:', auId);
        return adminUnit;
      } catch (extPropError) {
        // 拡張プロパティによるエラーが発生した場合は、拡張プロパティなしで再試行
        console.warn('拡張プロパティありでのAU作成に失敗しました。拡張プロパティなしで再試行します:', extPropError);
        
        // 管理ユニットを作成（拡張属性なし）
        const adminUnitBasic = await this.client.api('/directory/administrativeUnits').post({
          displayName: displayName,
          description: `管理ユニット for OU: ${ouPath}`,
          visibility: "Public",
          membershipType: "Dynamic",
          membershipRuleProcessingState: "On",
          membershipRule: membershipRule
        });
        
        console.log('管理ユニット作成成功 (基本情報のみ):', adminUnitBasic);
        console.log('管理ユニットID:', adminUnitBasic.id);
        return adminUnitBasic;
      }
    } catch (error: any) {
      console.error('管理ユニット作成エラー:', error);
      
      // 現在のタイムスタンプを取得（最終手段のフォールバック用）
      const timestamp = new Date().toISOString();
      
      // 詳細なエラー情報をログに出力
      if (error.response) {
        console.error('エラーレスポンス詳細:', {
          status: error.response.status,
          statusText: error.response.statusText,
          headers: error.response.headers,
          data: error.response.data
        });
        
        // エラー詳細が存在する場合、それを解析して表示
        if (error.response.data) {
          try {
            const errorData = typeof error.response.data === 'string' 
              ? JSON.parse(error.response.data) 
              : error.response.data;
            
            console.error('詳細エラーデータ:', errorData);
            
            if (errorData.error && errorData.error.message) {
              console.error('エラーメッセージ:', errorData.error.message);
              
              // "extension" が原因であれば、拡張プロパティなしで再試行
              if (errorData.error.message.includes('extension') || 
                  errorData.error.message.includes('property')) {
                console.log('拡張プロパティ関連のエラーと判断。拡張プロパティなしで再試行します...');
                
                // アプリケーションIDを再取得
                const fallbackAppConfig = require('../config/authConfig').appConfig;
                const fallbackAppId = fallbackAppConfig.clientId;
                const fallbackAppIdWithoutDashes = fallbackAppId.replace(/-/g, '');
                
                // OU検索用の拡張プロパティの完全名を再作成
                const fallbackFullExtensionPropertyName = `extension_${fallbackAppIdWithoutDashes}_ouPath`;
                // 動的メンバーシップルールを再構築
                const fallbackMembershipRule = `(device.${fallbackFullExtensionPropertyName} -eq "${ouPath}")`;
                
                // 管理ユニットを作成（拡張属性なし）
                const adminUnitFallback = await this.client.api('/directory/administrativeUnits').post({
                  displayName: displayName,
                  description: `管理ユニット for OU: ${ouPath}`,
                  visibility: "Public",
                  membershipType: "Dynamic",
                  membershipRuleProcessingState: "On",
                  membershipRule: fallbackMembershipRule
                });
                
                console.log('管理ユニット作成成功 (フォールバック):', adminUnitFallback);
                console.log('管理ユニットID:', adminUnitFallback.id);
                return adminUnitFallback;
              }
            }
          } catch (e) {
            console.error('エラーデータの解析に失敗:', e);
          }
        }
      }
      throw error;
    }
  }
  
  async getAdministrativeUnitByOUPath(ouPath: string): Promise<any | null> {
    try {
      console.log(`OU Path に対応する管理ユニットを検索: ${ouPath}`);
      
      // アプリケーションIDを取得
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // auId拡張プロパティの完全名を作成
      const fullAuIdPropertyName = `extension_${appIdWithoutDashes}_auId`;
      
      try {
        // まず、説明フィールドによる検索を試みる（より安全）
        console.log(`説明フィールドを使用して検索します...`);
        const response = await this.client
          .api('/directory/administrativeUnits')
          .select('id,displayName,description')
          .get();
        
        if (response.value && response.value.length > 0) {
          // 説明フィールドから対応するOUを検索
          const matchingAU = response.value.find((au: any) => {
            return au.description && 
              (au.description.includes(`OU: ${ouPath}`) || 
               au.description.includes(`for OU: ${ouPath}`));
          });
          
          if (matchingAU) {
            console.log(`説明フィールドで管理ユニットが見つかりました: ${matchingAU.displayName}`);
            return matchingAU;
          }
          
          // 名前ベースでの検索（バックアップ）
          const nameBasedMatch = response.value.find((au: any) => 
            au.displayName && au.displayName.includes(ouPath.split('/').pop() || '')
          );
          
          if (nameBasedMatch) {
            console.log(`名前ベースで管理ユニットが見つかりました: ${nameBasedMatch.displayName}`);
            return nameBasedMatch;
          }
        }
      } catch (descError) {
        console.warn('説明フィールドによる検索中にエラーが発生しましたが、続行します:', descError);
      }
      
      // 次に、auId拡張プロパティでの検索を試みる
      try {
        console.log(`auId拡張プロパティを使用して検索を試みます...`);
        
        // まず拡張プロパティがあるか確認
        const extensionProp = await this.createAuIdExtensionProperty(appId);
        if (extensionProp) {
          console.log('auId拡張プロパティを確認しました:', extensionProp);
          
          const auIdResponse = await this.client
            .api('/directory/administrativeUnits')
            .get();
          
          if (auIdResponse.value && auIdResponse.value.length > 0) {
            // 全管理ユニットを取得して、ローカルでフィルタリング
            const matchingAU = auIdResponse.value.find((au: any) => {
              // 名前で部分一致を試みる
              if (au.displayName && 
                  ouPath && 
                  au.displayName.includes(ouPath.split('/').pop() || '')) {
                return true;
              }
              
              // 説明フィールドで部分一致を試みる
              if (au.description && 
                  ouPath && 
                  au.description.includes(ouPath)) {
                return true;
              }
              
              return false;
            });
            
            if (matchingAU) {
              console.log(`代替検索で管理ユニットが見つかりました: ${matchingAU.displayName}`);
              return matchingAU;
            }
          }
        }
      } catch (auIdError) {
        console.warn('auId拡張プロパティによる検索中にエラーが発生しましたが、続行します:', auIdError);
      }
      
      // 最後の手段：すべての管理ユニットを取得して、最も近いものを探す
      try {
        console.log(`最終手段: すべての管理ユニットを取得して検索します...`);
        const allUnits = await this.client
          .api('/directory/administrativeUnits')
          .get();
        
        if (allUnits.value && allUnits.value.length > 0) {
          console.log(`取得した管理ユニット数: ${allUnits.value.length}`);
          
          // 何か一致するものがあれば返す
          if (ouPath) {
            const lastPathPart = ouPath.split('/').pop() || '';
            for (const unit of allUnits.value) {
              if ((unit.displayName && unit.displayName.includes(lastPathPart)) || 
                  (unit.description && unit.description.includes(ouPath))) {
                console.log(`最終手段で管理ユニットが見つかりました: ${unit.displayName}`);
                return unit;
              }
            }
          }
          
          // まったく見つからなければ、最初のユニットを返す（最終手段）
          console.log(`最終手段: 最初の管理ユニットを返します: ${allUnits.value[0].displayName}`);
          return allUnits.value[0];
        }
      } catch (finalError) {
        console.error('最終手段による検索中にエラーが発生しました:', finalError);
      }
      
      console.log(`OU Path ${ouPath} に対応する管理ユニットが見つかりませんでした`);
      return null;
    } catch (error) {
      console.error('管理ユニット検索エラー:', error);
      return null;
    }
  }
  
  // クラウドデバイス管理者ロール関連のメソッド
  async getCloudDeviceAdministratorRoleId(): Promise<string> {
    try {
      console.log('クラウドデバイス管理者ロールIDの取得を開始...');
      
      // まず、既に有効化されているロールを確認
      const response = await this.client
        .api('/directoryRoles')
        .get();
      
      console.log('既存のdirectoryRolesレスポンス:', JSON.stringify(response, null, 2));
      
      if (response.value && response.value.length > 0) {
        // クライアント側でCloud Device Administratorロールをフィルタリング
        const cloudDeviceAdminRole = response.value.find(
          (role: any) => role.displayName === 'Cloud Device Administrator'
        );
        
        if (cloudDeviceAdminRole) {
          console.log('既存のCloud Device Administratorロールを見つけました:', cloudDeviceAdminRole.id);
          return cloudDeviceAdminRole.id;
        }
      }
      
      console.log('既存のロールが見つからないため、テンプレートから有効化します...');
      
      // ロールが見つからない場合、すべてのディレクトリロールテンプレートを取得
      const templates = await this.client
        .api('/directoryRoleTemplates')
        .get();
      
      console.log('directoryRoleTemplatesレスポンス:', JSON.stringify(templates, null, 2));
      
      if (templates.value && templates.value.length > 0) {
        // クライアント側でCloud Device Administratorテンプレートをフィルタリング
        const cloudDeviceAdminTemplate = templates.value.find(
          (template: any) => template.displayName === 'Cloud Device Administrator'
        );
        
        if (cloudDeviceAdminTemplate) {
          console.log('Cloud Device Administratorテンプレートを見つけました:', cloudDeviceAdminTemplate.id);
          // ロールを有効化
          const activatedRole = await this.client
            .api('/directoryRoles')
            .post({
              roleTemplateId: cloudDeviceAdminTemplate.id
            });
          
          console.log('ロールを有効化しました:', JSON.stringify(activatedRole, null, 2));
          return activatedRole.id;
        }
      }
      
      console.warn('Cloud Device Administrator ロールが見つかりませんでした。既知のIDを使用します。');
      // 既知のCloud Device Administrator ロールのテンプレートID（フォールバック）
      return '7698a772-787b-4ac8-901f-60d6b08affd2';
    } catch (error) {
      console.error('ロールID取得エラー:', error);
      console.warn('エラーが発生したため、既知のCloud Device Administratorロール識別子を使用します。');
      // エラー発生時も既知のIDでフォールバック
      return '7698a772-787b-4ac8-901f-60d6b08affd2';
    }
  }
  
  async getAdministrativeUnitRoleAssignments(administrativeUnitId: string): Promise<any[]> {
    try {
      // クラウドデバイス管理者のロールIDを取得
      const roleId = await this.getCloudDeviceAdministratorRoleId();
      
      console.log(`Administrative Unit ${administrativeUnitId} のロール割り当てを取得中...`);
      console.log(`フィルタリング対象のロールID: ${roleId}`);
      
      // 管理ユニットに割り当てられたすべてのロールの取得（フィルターなし）
      const response = await this.client
        .api(`/directory/administrativeUnits/${administrativeUnitId}/scopedRoleMembers`)
        .get();
      
      console.log('ロール割り当てAPIレスポンス:', JSON.stringify(response, null, 2));
      
      // レスポンスの構造を分析して詳細にログ出力（デバッグ用）
      if (response.value && response.value.length > 0) {
        console.log(`${response.value.length} 件のロール割り当てが見つかりました`);
        response.value.forEach((assignment: any, index: number) => {
          console.log(`--- 割り当て #${index + 1} の構造解析 ---`);
          console.log(`ID: ${assignment.id || '不明'}`);
          console.log(`roleId: ${assignment.roleId || '不明'}`);
          
          // principalId の可能性のある場所をすべて確認
          const possiblePrincipalIdLocations = [
            { path: 'principalId', value: assignment.principalId },
            { path: 'roleMemberInfo.id', value: assignment.roleMemberInfo?.id },
            { path: 'principal.id', value: assignment.principal?.id }
          ];
          
          possiblePrincipalIdLocations.forEach(location => {
            console.log(`${location.path}: ${location.value || '未設定'}`);
          });
          
          // 全体のキーを列挙
          console.log('割り当てオブジェクトのトップレベルキー:', Object.keys(assignment));
          
          // 割り当てオブジェクトのすべてのキーと値を出力
          Object.entries(assignment).forEach(([key, value]) => {
            if (typeof value === 'object' && value !== null) {
              console.log(`${key}: ${JSON.stringify(value)}`);
            } else {
              console.log(`${key}: ${value}`);
            }
          });
        });
      }
      
      if (!response.value || response.value.length === 0) {
        console.log('ロール割り当てが見つかりませんでした');
        return [];
      }
      
      // クライアント側でロールIDによるフィルタリングを実施
      const filteredAssignments = response.value.filter(
        (assignment: any) => assignment.roleId === roleId
      );
      
      console.log(`ロールID ${roleId} でフィルタリング後:`, filteredAssignments.length, '件の割り当てが見つかりました');
      
      if (filteredAssignments.length === 0) {
        console.log(`指定されたロールID ${roleId} の割り当てが見つかりませんでした`);
        return [];
      }

      // 各ロール割り当てからユーザー情報を取得するPromiseの配列を作成
      const assignmentsPromises = filteredAssignments.map(async (assignment: any) => {
        try {
          console.log(`割り当て情報:`, JSON.stringify(assignment, null, 2));
          
          // principalIdからユーザー情報を取得
          // Microsoft Graph API の scopedRoleMembers では roleMemberInfo.id が principalId です
          let principalId = null;
          
          // 標準的な応答構造を確認
          if (assignment.roleMemberInfo && assignment.roleMemberInfo.id) {
            principalId = assignment.roleMemberInfo.id;
            console.log(`roleMemberInfo.id から principalId を取得: ${principalId}`);
          } 
          // 代替構造を確認（APIバージョンによる違い）
          else if (assignment.principalId) {
            principalId = assignment.principalId;
            console.log(`直接 principalId を取得: ${principalId}`);
          }
          // さらに代替構造を確認
          else if (assignment.principal && assignment.principal.id) {
            principalId = assignment.principal.id;
            console.log(`principal.id から principalId を取得: ${principalId}`);
          }
          
          if (!principalId) {
            console.error('principalId を取得できませんでした。応答構造:', assignment);
            throw new Error('principalId が見つかりません');
          }
          
          console.log(`principalId ${principalId} のユーザー情報を取得します`);
          
          // ユーザー情報を取得
          const userResponse = await this.client
            .api(`/users/${principalId}`)
            .select('id,displayName,userPrincipalName,mail')
            .get();
            
          console.log('ユーザー情報を取得しました:', JSON.stringify(userResponse, null, 2));
          
          return {
            id: assignment.id,
            roleId: assignment.roleId,
            user: userResponse
          };
        } catch (userError: any) {
          console.error(`ユーザー情報の取得中にエラーが発生しました: ${userError.message}`, userError);
          
          // エラーレスポンスのデバッグ情報
          if (userError.response) {
            console.error('エラーレスポンス:', userError.response);
            
            // レスポンスボディがある場合、詳細情報を出力
            if (userError.response.body) {
              try {
                const errorBody = typeof userError.response.body === 'string' 
                  ? JSON.parse(userError.response.body) 
                  : userError.response.body;
                
                console.error('エラーボディ:', errorBody);
                
                if (errorBody.error) {
                  console.error('エラーコード:', errorBody.error.code);
                  console.error('エラーメッセージ:', errorBody.error.message);
                }
              } catch (e) {
                console.error('エラーボディの解析に失敗:', e);
              }
            }
          }
          
          // principalIdのソースを特定し、最善の値を使用
          let principalIdForFallback = null;
          if (assignment.roleMemberInfo && assignment.roleMemberInfo.id) {
            principalIdForFallback = assignment.roleMemberInfo.id;
          } else if (assignment.principalId) {
            principalIdForFallback = assignment.principalId;
          } else if (assignment.principal && assignment.principal.id) {
            principalIdForFallback = assignment.principal.id;
          }
          
          // エラーが発生した場合は基本情報のみ返す
          return {
            id: assignment.id,
            roleId: assignment.roleId,
            user: {
              id: principalIdForFallback || 'unknown',
              displayName: 'ユーザー情報取得失敗',
              userPrincipalName: principalIdForFallback || '不明'
            }
          };
        }
      });
      
      // すべてのPromiseが解決するのを待つ
      const assignments = await Promise.all(assignmentsPromises);
      console.log(`${assignments.length} 件のロール割り当てを返します:`, JSON.stringify(assignments, null, 2));
      return assignments;
    } catch (error: any) {
      console.error('ロール割り当て取得エラー:', error);
      
      // エラーの詳細情報をログに出力
      if (error.statusCode) {
        console.error(`ステータスコード: ${error.statusCode}`);
      }
      
      if (error.message) {
        console.error(`エラーメッセージ: ${error.message}`);
      }
      
      if (error.response) {
        console.error('エラーレスポンス:', JSON.stringify(error.response, null, 2));
        
        // エラー詳細が存在する場合、それを解析して表示
        if (error.response.body) {
          try {
            const errorBody = typeof error.response.body === 'string' 
              ? JSON.parse(error.response.body) 
              : error.response.body;
            
            console.error('Graphエラーレスポンス:', errorBody);
            
            // エラーメッセージをより詳細に表示
            if (errorBody.error) {
              console.error('エラーコード:', errorBody.error.code);
              console.error('エラーメッセージ:', errorBody.error.message);
            }
          } catch (e) {
            console.error('エラーレスポンスの解析に失敗:', e);
          }
        }
      }
      
      // エラーが発生しても空の配列を返して処理を継続
      return [];
    }
  }
  
  async assignCloudDeviceAdminRoleToUser(administrativeUnitId: string, userId: string): Promise<any> {
    try {
      console.log(`ユーザー ${userId} に Administrative Unit ${administrativeUnitId} のクラウドデバイス管理者ロールを割り当てます...`);
      
      // クラウドデバイス管理者のロールIDを取得
      const roleId = await this.getCloudDeviceAdministratorRoleId();
      console.log(`取得したクラウドデバイス管理者ロールID: ${roleId}`);
      
      // スコープ付きロールを割り当て
      const requestBody = {
        roleId: roleId,
        roleMemberInfo: {
          id: userId
        }
      };
      console.log('リクエストボディ:', JSON.stringify(requestBody, null, 2));
      
      const response = await this.client
        .api(`/directory/administrativeUnits/${administrativeUnitId}/scopedRoleMembers`)
        .post(requestBody);
      
      console.log('ロール割り当て成功:', JSON.stringify(response, null, 2));
      return response;
    } catch (error: any) {
      console.error('ロール割り当てエラー:', error);
      
      // エラーの詳細情報を出力
      if (error.statusCode) {
        console.error(`ステータスコード: ${error.statusCode}`);
      }
      
      if (error.message) {
        console.error(`エラーメッセージ: ${error.message}`);
      }
      
      if (error.response) {
        console.error('エラーレスポンス:', JSON.stringify(error.response, null, 2));
      }
      
      throw new Error(`ロールの割り当てに失敗しました: ${error.message || 'Unknown error'}`);
    }
  }
  
  async removeRoleAssignmentFromUser(administrativeUnitId: string, roleAssignmentId: string): Promise<void> {
    try {
      console.log(`Administrative Unit ${administrativeUnitId} から割り当て ${roleAssignmentId} を削除します...`);
      
      await this.client
        .api(`/directory/administrativeUnits/${administrativeUnitId}/scopedRoleMembers/${roleAssignmentId}`)
        .delete();
      
      console.log('ロール割り当て解除成功');
    } catch (error: any) {
      console.error('ロール割り当て解除エラー:', error);
      
      // エラーの詳細情報を出力
      if (error.statusCode) {
        console.error(`ステータスコード: ${error.statusCode}`);
      }
      
      if (error.message) {
        console.error(`エラーメッセージ: ${error.message}`);
      }
      
      if (error.response) {
        console.error('エラーレスポンス:', JSON.stringify(error.response, null, 2));
      }
      
      throw new Error(`ロールの割り当て解除に失敗しました: ${error.message || 'Unknown error'}`);
    }
  }
  
  async searchUsers(searchTerm: string): Promise<any[]> {
    try {
      const response = await this.client
        .api('/users')
        .filter(`startswith(displayName, '${searchTerm}') or startswith(userPrincipalName, '${searchTerm}')`)
        .select('id,displayName,userPrincipalName,mail,companyName,department')
        .top(10)
        .get();
      
      return response.value || [];
    } catch (error) {
      console.error('ユーザー検索エラー:', error);
      return [];
    }
  }

  // ユーザーOU関連のメソッド
  
  // ユーザーOU（U_OU=）グループを作成する
  async createUserOUGroup(displayName: string, parentOuPath: string, tenantId: string, extensionPropertyName: string): Promise<any> {
    try {
      console.log(`ユーザーOU ${displayName} の作成を開始、親OU: ${parentOuPath}`);
      
      // 拡張プロパティのIDを取得
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
      if (!extensionPropertyId) {
        throw new Error(`拡張プロパティ ${extensionPropertyName} のIDが見つかりません。`);
      }
      
      // isOU拡張プロパティのIDを取得
      const appId = require('../config/authConfig').appConfig.clientId;
      const appIdWithoutDashes = appId.replace(/-/g, '');
      const isOUExtensionId = `extension_${appIdWithoutDashes}_isOU`;
      
      try {
        // isOU拡張プロパティを作成（存在しなければ）
        await this.createIsOUExtensionProperty(appId);
        console.log('isOU拡張プロパティID:', isOUExtensionId);
      } catch (isOUError) {
        console.error('isOU拡張プロパティの処理中にエラーが発生しました:', isOUError);
      }
      
      // グループ名と説明を設定
      // ユーザーOUの場合は、U_OU= プレフィックスを使用
      const groupName = `U_OU=${displayName}`;
      
      // 親のパスに自分のOUを追加してフルパスを構築
      // 例: "TID=xxx,D_OU=OrgRoot" + ",U_OU=Sales" => "TID=xxx,D_OU=OrgRoot,U_OU=Sales"
      const fullOUPath = parentOuPath ? `${parentOuPath},U_OU=${displayName}` : `TID=${tenantId},U_OU=${displayName}`;
      
      console.log(`作成するユーザーOU: ${groupName}, フルパス: ${fullOUPath}`);
      
      // 動的ユーザーグループを作成
      const group: any = {
        displayName: groupName,
        description: `ユーザー組織ユニット: ${fullOUPath}`,
        mailEnabled: false,
        mailNickname: `user-ou-${displayName.toLowerCase().replace(/[^a-z0-9]/g, '-')}`,
        securityEnabled: true,
        groupTypes: ['DynamicMembership'],
        membershipRule: `user.${extensionPropertyId} startsWith "${fullOUPath}"`,
        membershipRuleProcessingState: 'On',
        // 拡張プロパティ値を設定
        [extensionPropertyId]: fullOUPath,
        // isOU=1 を設定
        [isOUExtensionId]: 1
      };
      
      console.log('ユーザーOUグループ作成リクエスト:', JSON.stringify(group, null, 2));
      
      // グループを作成
      const response = await this.client.api('/groups').post(group);
      
      console.log('ユーザーOUグループ作成結果:', response);
      
      // 応答オブジェクトにouPathを追加
      response.ouPath = fullOUPath;
      
      return response;
    } catch (error: any) {
      console.error('ユーザーOUグループの作成に失敗しました:', error);
      
      if (error.response) {
        console.error('エラーレスポンス:', error.response);
      }
      
      throw error;
    }
  }

  // 特定のOUパスに属するユーザーを取得
  async getUsersByOUPath(ouPath: string, extensionPropertyName: string): Promise<IUser[]> {
    try {
      console.log(`OU Path: ${ouPath} に属するユーザーを検索中...`);
      
      // アプリケーションIDを取得
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      console.log(`ユーザー検索に使用するアプリID: ${appId}`);
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を直接構築
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('直接構築した完全な拡張プロパティ名:', fullExtensionPropertyName);
      
      // 指定されたOU Pathを持つユーザーを検索
      const response = await this.client
        .api('/users')
        .filter(`${fullExtensionPropertyName} eq '${ouPath}'`)
        .select(`id,displayName,userPrincipalName,mail,companyName,department,${fullExtensionPropertyName}`)
        .get();
      
      console.log(`OU Path: ${ouPath} に属するユーザー数:`, response.value ? response.value.length : 0);
      
      // 返されたユーザーに ouPath プロパティを追加
      if (response.value) {
        response.value.forEach((user: any) => {
          if (user[fullExtensionPropertyName]) {
            user.ouPath = user[fullExtensionPropertyName];
          } else {
            user.ouPath = ouPath; // 明示的に指定
          }
        });
      }
      
      return response.value || [];
    } catch (error) {
      console.error(`OU Path ${ouPath} に属するユーザーの検索中にエラーが発生しました:`, error);
      return [];
    }
  }

  // すべてのユーザーを取得し、OU Path拡張属性も取得
  async getAllUsers(extensionPropertyName: string): Promise<IUser[]> {
    try {
      console.log('すべてのユーザーを取得中...');
      
      // アプリケーションIDを取得
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      console.log(`ユーザー取得に使用するアプリID: ${appId}`);
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を構築
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('直接構築した完全な拡張プロパティ名:', fullExtensionPropertyName);
      
      // すべてのユーザーを取得
      const response = await this.client
        .api('/users')
        .select(`id,displayName,userPrincipalName,mail,companyName,department,${fullExtensionPropertyName}`)
        .top(999) // 最大数を取得（実際のユーザー数に応じて調整が必要）
        .get();
      
      console.log('取得したユーザー数:', response.value ? response.value.length : 0);
      
      // 返されたユーザーに ouPath プロパティを追加
      if (response.value) {
        response.value.forEach((user: any) => {
          if (user[fullExtensionPropertyName]) {
            user.ouPath = user[fullExtensionPropertyName];
          } else {
            user.ouPath = ''; // 未設定の場合は空文字列
          }
        });
      }
      
      return response.value || [];
    } catch (error) {
      console.error('すべてのユーザーの取得中にエラーが発生しました:', error);
      return [];
    }
  }

  // 指定したすべてのOUパスに属していないユーザーを取得
  async getUnmanagedUsers(allOUPaths: string[], extensionPropertyName: string): Promise<IUser[]> {
    try {
      console.log('管理外ユーザーを検索中...');
      
      // アプリケーションIDを取得
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を構築
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('拡張プロパティ名:', fullExtensionPropertyName);
      
      // すべてのユーザーを取得
      const allUsers = await this.getAllUsers(extensionPropertyName);
      console.log(`取得したユーザー総数: ${allUsers.length}`);
      
      // OUパスが設定されていないユーザーをフィルタリング
      const unmanagedUsers = allUsers.filter(user => {
        // OU Pathが設定されていない、または有効なOUパスでないものをフィルタリング
        return !user.ouPath || !allOUPaths.some(ouPath => user.ouPath === ouPath);
      });
      
      console.log(`管理外ユーザー数: ${unmanagedUsers.length}`);
      return unmanagedUsers;
    } catch (error) {
      console.error('管理外ユーザーの取得中にエラーが発生しました:', error);
      return [];
    }
  }

  // ユーザーのOU Pathを更新
  async updateUserOUPath(userId: string, ouPath: string, extensionPropertyName: string): Promise<IUser> {
    try {
      console.log(`ユーザー ${userId} のOU Pathを ${ouPath} に更新中...`);
      
      // アプリケーションIDを取得
      const appId = require('../config/authConfig').appConfig.clientId;
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を構築
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('拡張プロパティ名:', fullExtensionPropertyName);

      // 更新用のペイロードを作成
      const payload = {
        [fullExtensionPropertyName]: ouPath
      };
      
      console.log('ユーザー更新用ペイロード:', payload);

      // ユーザーを更新
      const response = await this.client
        .api(`/users/${userId}`)
        .update(payload);
        
      console.log('ユーザー更新レスポンス:', response);
      
      // 更新後のユーザー情報を取得
      const updatedUser = await this.client
        .api(`/users/${userId}`)
        .select(`id,displayName,userPrincipalName,mail,companyName,department,${fullExtensionPropertyName}`)
        .get();
        
      console.log('更新後のユーザー情報:', updatedUser);
      
      // ouPathプロパティを追加
      if (updatedUser[fullExtensionPropertyName]) {
        updatedUser.ouPath = updatedUser[fullExtensionPropertyName];
      } else {
        updatedUser.ouPath = ouPath; // API結果に含まれない場合は指定値を設定
      }
      
      return updatedUser;
    } catch (error) {
      console.error('Error updating user OU Path:', error);
      throw error;
    }
  }

  // ユーザーのOUPathを削除する
  async removeUserOUPath(userId: string, extensionPropertyName: string): Promise<IUser> {
    try {
      console.log(`ユーザー ${userId} の OU Path を削除中...`);
      
      // アプリケーションIDを取得
      const appId = require('../config/authConfig').appConfig.clientId;
      
      // GUIDからダッシュ(-)を除去
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // 拡張プロパティの完全名を直接構築
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('ユーザー更新用の完全な拡張プロパティ名:', fullExtensionPropertyName);

      // 更新用のペイロードを作成（nullを設定して削除）
      const payload = {
        [fullExtensionPropertyName]: null
      };
      
      console.log('ユーザー更新用ペイロード（OU Path削除）:', payload);

      // ユーザーを更新
      const response = await this.client
        .api(`/users/${userId}`)
        .update(payload);
        
      console.log('ユーザー更新レスポンス:', response);
      
      // 更新後のユーザー情報を取得
      const updatedUser = await this.client
        .api(`/users/${userId}`)
        .select(`id,displayName,userPrincipalName,mail,companyName,department,${fullExtensionPropertyName}`)
        .get();
        
      console.log('更新後のユーザー情報:', updatedUser);
      
      // ouPathプロパティを空に設定
      updatedUser.ouPath = '';
      
      return updatedUser;
    } catch (error) {
      console.error('Error removing user OU Path:', error);
      throw error;
    }
  }

  // OU関連の汎用メソッド
  
  // デバイス用とユーザー用の両方のOUグループを作成
  async createBothOUGroups(ouName: string, parentOuPath: string, tenantId: string, extensionPropertyName: string): Promise<{deviceGroup: any, userGroup: any}> {
    try {
      console.log(`デバイスとユーザー両方のOUグループ作成開始: ${ouName}, 親OU: ${parentOuPath}`);
      
      // デバイスOUグループを作成
      const deviceGroup = await this.createOUGroup(ouName, parentOuPath, tenantId, extensionPropertyName);
      console.log(`デバイスOUグループを作成しました: ${deviceGroup.displayName}`);
      
      // ユーザーOUグループを作成
      const userGroup = await this.createUserOUGroup(ouName, parentOuPath, tenantId, extensionPropertyName);
      console.log(`ユーザーOUグループを作成しました: ${userGroup.displayName}`);
      
      return { deviceGroup, userGroup };
    } catch (error) {
      console.error('両OUグループの作成中にエラーが発生しました:', error);
      throw error;
    }
  }

  // 指定されたOUパスに対して、デバイスとユーザー両方のグループが存在することを確認
  async ensureOUGroupsExist(ouPath: string, tenantId: string, extensionPropertyName: string): Promise<{deviceGroup: any, userGroup: any}> {
    try {
      console.log(`OUパス ${ouPath} のグループ存在確認中...`);
      
      // パスの最後のセグメントからOU名を抽出
      const pathSegments = ouPath.split(',');
      const lastSegment = pathSegments[pathSegments.length - 1];
      
      let deviceGroup = null;
      let userGroup = null;
      
      // デバイスOUグループを確認
      if (lastSegment.startsWith('D_OU=')) {
        // デバイスOUグループ名を構築
        const ouName = lastSegment.substring(5); // 'D_OU=' の後の部分
        const deviceGroupName = `D_OU=${ouName}`;
        
        // グループを検索
        const deviceGroups = await this.client
          .api('/groups')
          .filter(`displayName eq '${deviceGroupName}'`)
          .select('id,displayName')
          .get();
        
        if (deviceGroups.value && deviceGroups.value.length > 0) {
          deviceGroup = deviceGroups.value[0];
          console.log(`既存のデバイスOUグループが見つかりました: ${deviceGroup.displayName}`);
        } else {
          // 親OUパスを構築
          const parentPath = pathSegments.slice(0, pathSegments.length - 1).join(',');
          
          // グループを作成
          deviceGroup = await this.createOUGroup(ouName, parentPath, tenantId, extensionPropertyName);
          console.log(`デバイスOUグループを作成しました: ${deviceGroup.displayName}`);
        }
        
        // 対応するユーザーOUグループ名を構築
        const userGroupName = `U_OU=${ouName}`;
        
        // ユーザーグループを検索
        const userGroups = await this.client
          .api('/groups')
          .filter(`displayName eq '${userGroupName}'`)
          .select('id,displayName')
          .get();
        
        if (userGroups.value && userGroups.value.length > 0) {
          userGroup = userGroups.value[0];
          console.log(`既存のユーザーOUグループが見つかりました: ${userGroup.displayName}`);
        } else {
          // 親OUパスを構築（デバイスOUと同じ階層）
          const parentPath = pathSegments.slice(0, pathSegments.length - 1).join(',');
          
          // グループを作成
          userGroup = await this.createUserOUGroup(ouName, parentPath, tenantId, extensionPropertyName);
          console.log(`ユーザーOUグループを作成しました: ${userGroup.displayName}`);
        }
      } 
      // ユーザーOUグループを確認
      else if (lastSegment.startsWith('U_OU=')) {
        // ユーザーOUグループ名を構築
        const ouName = lastSegment.substring(5); // 'U_OU=' の後の部分
        const userGroupName = `U_OU=${ouName}`;
        
        // グループを検索
        const userGroups = await this.client
          .api('/groups')
          .filter(`displayName eq '${userGroupName}'`)
          .select('id,displayName')
          .get();
        
        if (userGroups.value && userGroups.value.length > 0) {
          userGroup = userGroups.value[0];
          console.log(`既存のユーザーOUグループが見つかりました: ${userGroup.displayName}`);
        } else {
          // 親OUパスを構築
          const parentPath = pathSegments.slice(0, pathSegments.length - 1).join(',');
          
          // グループを作成
          userGroup = await this.createUserOUGroup(ouName, parentPath, tenantId, extensionPropertyName);
          console.log(`ユーザーOUグループを作成しました: ${userGroup.displayName}`);
        }
        
        // 対応するデバイスOUグループ名を構築
        const deviceGroupName = `D_OU=${ouName}`;
        
        // デバイスグループを検索
        const deviceGroups = await this.client
          .api('/groups')
          .filter(`displayName eq '${deviceGroupName}'`)
          .select('id,displayName')
          .get();
        
        if (deviceGroups.value && deviceGroups.value.length > 0) {
          deviceGroup = deviceGroups.value[0];
          console.log(`既存のデバイスOUグループが見つかりました: ${deviceGroup.displayName}`);
        } else {
          // 親OUパスを構築（ユーザーOUと同じ階層）
          const parentPath = pathSegments.slice(0, pathSegments.length - 1).join(',');
          
          // グループを作成
          deviceGroup = await this.createOUGroup(ouName, parentPath, tenantId, extensionPropertyName);
          console.log(`デバイスOUグループを作成しました: ${deviceGroup.displayName}`);
        }
      }
      
      return { deviceGroup, userGroup };
    } catch (error) {
      console.error('OUグループの確認中にエラーが発生しました:', error);
      throw error;
    }
  }
}
