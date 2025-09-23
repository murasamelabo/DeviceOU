import type { IDevice, IGroup, IUser } from "../types";

export interface IGraphService {
  getExtensionPropertyId(propertyName: string): Promise<string | null>;
  createExtensionProperty(appId: string): Promise<any>;
  createIsOUExtensionProperty(appId: string): Promise<any>;
  checkExtensionPropertyExists(propertyName: string): Promise<boolean>;
  listExtensionProperties(): Promise<any>;
  createRootGroup(tenantId: string, extensionPropertyName: string): Promise<any>;
  getGroupByName(groupName: string, extensionPropertyName: string): Promise<any>;
  getChildGroups(parentOuPath: string, extensionPropertyName: string): Promise<any[]>;
  createOUGroup(displayName: string, parentOuPath: string, tenantId: string, extensionPropertyName: string, entityType?: 'device' | 'user'): Promise<any>;
  deleteOUGroup(groupId: string): Promise<void>;
  getTenantInfo(): Promise<string>;
  checkGroupExists(groupName: string): Promise<boolean>;
  getGroupById(groupId: string, extensionPropertyName: string): Promise<any>;
  getGroupsByOUPath(ouPath: string, extensionPropertyName: string): Promise<any[]>;
  getAllOUGroups(extensionPropertyName: string): Promise<any[]>;
  // デバイス関連のメソッド
  getDevicesByOUPath(ouPath: string, extensionPropertyName: string): Promise<IDevice[]>;
  getAllDevices(extensionPropertyName: string): Promise<IDevice[]>;
  getUnmanagedDevices(allOUPaths: string[], extensionPropertyName: string): Promise<IDevice[]>;
  updateDeviceOUPath(deviceId: string, ouPath: string, extensionPropertyName: string): Promise<IDevice>;
  removeDeviceOUPath(deviceId: string, extensionPropertyName: string): Promise<IDevice>;
  
  // ページング対応デバイス関連メソッド
  getPaginatedDevices(extensionPropertyName: string, pageSize?: number, skipToken?: string): Promise<{ devices: IDevice[], nextLink: string | null }>;
  searchDevices(searchTerm: string, extensionPropertyName: string, pageSize?: number, skipToken?: string): Promise<{ devices: IDevice[], nextLink: string | null }>;
  
  // バッチ処理関連のメソッド
  getDevicesByIds(deviceIds: string[]): Promise<IDevice[]>;
  batchUpdateDevicesOUPath(deviceIds: string[], ouPath: string, extensionPropertyName: string): Promise<{ success: boolean, failedDevices?: string[], error?: string }>;
  
  // Intune関連のメソッド
  getDeviceConfigurations(pageSize?: number, skipToken?: string): Promise<{ configurations: any[], nextLink: string | null }>;
  getAssignedDeviceConfigurations(groupId: string): Promise<any[]>;
  getDeviceConfigurationsWithAssignments(pageSize?: number, skipToken?: string): Promise<{ configurations: any[], nextLink: string | null }>;
  getAssignedDeviceConfigurationsWithExpand(groupId: string, pageSize?: number, skipToken?: string): Promise<any[]>;
  getInheritedDeviceConfigurations(groupId: string, ouPath: string): Promise<{ configurations: any[], sourceGroups: {[configId: string]: string} }>;
  assignDeviceConfigurationToGroup(configId: string, groupId: string): Promise<any>;
  removeDeviceConfigurationFromGroup(configId: string, assignmentId: string): Promise<void>;
  
  // 管理ユニット (Administrative Unit) 関連のメソッド
  createAdministrativeUnit(displayName: string, ouPath: string): Promise<any>;
  getAdministrativeUnitByOUPath(ouPath: string): Promise<any | null>;
  
  // クラウドデバイス管理者ロール関連のメソッド
  getCloudDeviceAdministratorRoleId(): Promise<string>;
  getAdministrativeUnitRoleAssignments(administrativeUnitId: string): Promise<any[]>;
  assignCloudDeviceAdminRoleToUser(administrativeUnitId: string, userId: string): Promise<any>;
  removeRoleAssignmentFromUser(administrativeUnitId: string, roleAssignmentId: string): Promise<void>;
  searchUsers(searchTerm: string): Promise<any[]>;
  
  // ユーザーOU関連のメソッド
  createUserOUGroup(displayName: string, parentOuPath: string, tenantId: string, extensionPropertyName: string): Promise<any>;
  getUsersByOUPath(ouPath: string, extensionPropertyName: string): Promise<IUser[]>;
  getAllUsers(extensionPropertyName: string): Promise<IUser[]>;
  getUnmanagedUsers(allOUPaths: string[], extensionPropertyName: string): Promise<IUser[]>;
  updateUserOUPath(userId: string, ouPath: string, extensionPropertyName: string): Promise<IUser>;
  removeUserOUPath(userId: string, extensionPropertyName: string): Promise<IUser>;
  
  // OU関連の汎用メソッド
  createBothOUGroups(ouName: string, parentOuPath: string, tenantId: string, extensionPropertyName: string): Promise<{deviceGroup: any, userGroup: any}>;
  ensureOUGroupsExist(ouPath: string, tenantId: string, extensionPropertyName: string): Promise<{deviceGroup: any, userGroup: any}>;

  // 条件付きアクセス (Conditional Access) 関連
  getConditionalAccessPolicies(): Promise<any[]>;
  addGroupToConditionalAccessPolicy(policyId: string, groupId: string): Promise<void>;
  removeGroupFromConditionalAccessPolicy(policyId: string, groupId: string): Promise<void>;

  // エンタープライズアプリ (Service Principal) 割当関連
  listEnterpriseApplications(pageSize?: number, skipToken?: string): Promise<{ applications: any[], nextLink: string | null }>;
  getEnterpriseAppAssignments(servicePrincipalId: string): Promise<any[]>;
  assignGroupToEnterpriseApplication(servicePrincipalId: string, groupId: string, appRoleId?: string): Promise<any>;
  removeGroupAssignmentFromEnterpriseApplication(servicePrincipalId: string, assignmentId: string): Promise<void>;
}
