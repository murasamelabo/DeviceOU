// この型定義ファイルはアプリケーション全体で使用される型を定義します
// モジュールであることを明示するためのインポート文
import { ReactNode } from 'react';

// プロジェクト全体で使用される型定義
export interface IGroup {
  id: string;
  displayName: string;
  ouPath?: string; // フルパス値（自分自身も含む）
  displayOUPath?: string; // 表示用の親までのパス（自分自身は含まない）
  children?: IGroup[];
  isExpanded?: boolean;
  level?: number;
  // スキーマ拡張の動的プロパティに対応するためのインデックスシグネチャ
  [key: string]: any;
}

export interface IDevice {
  id: string;
  displayName: string;
  deviceId?: string;
  operatingSystem?: string;
  operatingSystemVersion?: string;
  model?: string;
  manufacturer?: string;
  ouPath?: string; // デバイスに設定されたOU Path
  enrolledDateTime?: string;
  lastSyncDateTime?: string;
  // スキーマ拡張の動的プロパティに対応するためのインデックスシグネチャ
  [key: string]: any;
}

export interface IUser {
  id: string;
  displayName: string;
  mail?: string;
  userPrincipalName?: string;
  department?: string;
  jobTitle?: string;
  ouPath?: string;
  [key: string]: any;
}

export interface IDeviceConfiguration {
  id: string;
  displayName: string;
  description?: string;
  lastModifiedDateTime?: string;
  createdDateTime?: string;
  [key: string]: any;
}

export interface IContextMenuProps {
  x: number;
  y: number;
  group?: IGroup | null;
  visible?: boolean;
  onCreateOU: () => void;
  onDeleteOU: () => void;
  onApplyIntunePolicy: () => void;
  onSetDelegation: () => void;
}

export interface IConfigurationContextMenuProps {
  x: number;
  y: number;
  config?: IDeviceConfiguration;
  configuration?: IDeviceConfiguration;
  onRemoveAssignment: () => void;
}

export interface ICreateOUDialogProps {
  isOpen: boolean;
  onDismiss: () => void;
  onCreate: (name: string, entityType: string) => Promise<void>;
  parentGroup: IGroup | null;
}

export interface IDeviceConfigurationSelectionDialogProps {
  isOpen: boolean;
  onClose: () => void;
  onSelectConfiguration: (configId: string) => Promise<void>;
  configurations: IDeviceConfiguration[];
  isLoading: boolean;
}

export interface IAppState {
  isInitialized?: boolean;
  isInitializing?: boolean;
  tenantId?: string;
  schemaExtensionId?: string;
  extensionPropertyId?: string | null;
  isChecking?: boolean;
  error?: string | null;
  rootGroup?: IGroup | null;
  userRootGroup?: IGroup | null;
  unmanagedGroup?: IGroup | null;
  selectedGroup?: IGroup | null;
  selectedTab?: string;
  
  // 以下の4つは明示的に必要なプロパティ
  deviceRootGroup: IGroup | null;
  deviceOUGroups: IGroup[];
  userOUGroups: IGroup[];
  loading: boolean;
  
  devices?: IDevice[];
  isLoadingDevices?: boolean;
  users?: IUser[];
  isLoadingUsers?: boolean;
  
  contextMenu?: {
    visible: boolean;
    x: number;
    y: number;
    group: IGroup | null;
  };
  deviceContextMenu?: {
    visible: boolean;
    x: number;
    y: number;
    device: IDevice | null;
  };
  userContextMenu?: {
    visible: boolean;
    x: number;
    y: number;
    user: IUser | null;
  };
  configurationContextMenu?: {
    visible: boolean;
    x: number;
    y: number;
    config?: IDeviceConfiguration;
    configuration?: IDeviceConfiguration | null;
  };
  
  isCreateOUDialogOpen?: boolean;
  moveDeviceDialogOpen?: boolean;
  moveUserDialogOpen?: boolean;
  intuneConfigDialogOpen?: boolean;
  delegationDialogOpen?: boolean;
  
  deviceConfigurations?: IDeviceConfiguration[];
  isLoadingConfigurations?: boolean;
  
  // その他のプロパティのためのインデックスシグネチャ
  [key: string]: any;
}
