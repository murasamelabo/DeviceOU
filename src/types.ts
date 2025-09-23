// This type definition file declares types used across the whole application.
// Import statement to ensure this file is treated as a module.
import { ReactNode } from 'react';

// Type definitions used across the project
export interface IGroup {
  id: string;
  displayName: string;
  ouPath?: string; // Full OU path value (includes itself)
  displayOUPath?: string; // Path for display up to parent (excludes itself)
  children?: IGroup[];
  isExpanded?: boolean;
  level?: number;
  // Index signature to support dynamic properties from schema extensions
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
  ouPath?: string; // OU Path assigned to the device
  enrolledDateTime?: string;
  lastSyncDateTime?: string;
  // Index signature to support dynamic properties from schema extensions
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
  // New actions for user OU right-click
  onManageConditionalAccess?: () => void;
  onManageEnterpriseApps?: () => void;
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
  
  // The following four properties are explicitly required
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
  
  // Conditional Access (for User OU detail tabs)
  conditionalAccessPolicies?: any[]; // All CA policies (catalog)
  assignedConditionalAccessPolicies?: any[]; // Policies where selected group is targeted
  isLoadingConditionalAccess?: boolean;
  
  // Enterprise Applications (service principal assignments)
  enterpriseApplications?: any[]; // Catalog list (paged subset)
  assignedEnterpriseApplications?: any[]; // App role assignments for selected group
  isLoadingEnterpriseApps?: boolean;
  
  // User detail pane sub-tab: 'intune' | 'conditionalAccess' | 'enterpriseApps'
  userDetailTab?: 'intune' | 'conditionalAccess' | 'enterpriseApps';
  
  // Index signature for any additional properties
  [key: string]: any;
}

export interface IConditionalAccessPolicy {
  id: string;
  displayName: string;
  state?: string; // enabled / disabled
  conditions?: any;
  grantControls?: any;
  [key: string]: any;
}

export interface IEnterpriseApplicationSummary {
  id: string;
  displayName: string;
  appId?: string;
  appRoles?: any[];
  [key: string]: any;
}

export interface IEnterpriseAppAssignment {
  id: string; // assignment id
  principalDisplayName?: string;
  appRoleId?: string;
  resourceDisplayName?: string;
  [key: string]: any;
}
