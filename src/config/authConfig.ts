// Azure Portal で登録した情報
export const appConfig = {
  clientId: "3fec6d80-c529-435e-8a85-59f108170ff0", // Azure Portal でアプリケーションを登録後に取得するクライアントID
  tenantId: "f7058289-bbe3-4faa-8e93-43df7ffbcf00", // テナントID
};

// MSAL (Microsoft Authentication Library) の設定
export const msalConfig = {
  auth: {
    clientId: appConfig.clientId,
    authority: `https://login.microsoftonline.com/${appConfig.tenantId}`,
    redirectUri: window.location.origin,
    postLogoutRedirectUri: window.location.origin,
    navigateToLoginRequestUrl: true
  },
  cache: {
    cacheLocation: "sessionStorage", // または "localStorage"
    storeAuthStateInCookie: false,
  },
  system: {
    loggerOptions: {
      loggerCallback: (level: number, message: string, containsPii?: boolean) => {
        if (containsPii) {
          return;
        }
        switch (level) {
          case 0:
            console.error('MSAL ERROR:', message);
            break;
          case 1:
            console.warn('MSAL WARNING:', message);
            break;
          case 2:
            console.info('MSAL INFO:', message);
            break;
          case 3:
            console.debug('MSAL DEBUG:', message);
            break;
        }
      },
      piiLoggingEnabled: false,
      logLevel: 3 // 0:エラー, 1:警告, 2:情報, 3:デバッグ
    }
  }
};

// Microsoft Graph API の範囲（スコープ）
export const graphConfig = {
  graphMeEndpoint: "https://graph.microsoft.com/v1.0/me",
  graphGroupsEndpoint: "https://graph.microsoft.com/v1.0/groups",
};

// API要求の認証に必要なスコープ
export const loginRequest = {
  scopes: ["User.Read", "Group.ReadWrite.All", "Directory.ReadWrite.All", "Application.ReadWrite.All","DeviceManagementConfiguration.ReadWrite.All","Directory.AccessAsUser.All"]
};
