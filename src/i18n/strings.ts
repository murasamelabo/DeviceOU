// Centralized UI strings (basic i18n scaffold)
// Future: integrate i18next or Fluent. For now simple constant map.
export const STRINGS = {
  appTitle: 'Device Organizational Units',
  login: 'Login',
  initialize: 'Initialize',
  initializing: 'Initializing...',
  loading: 'Loading...',
  inheritedPoliciesHint: 'Inherited policies are managed at parent OUs',
  noInheritedPolicies: 'No Intune policies inherited from parent OUs',
  policyName: 'Policy Name',
  platform: 'Platform',
  inheritedFrom: 'Inherited From',
  // New for user detail pane tabs
  intunePolicyTab: 'Intune Policy',
  conditionalAccessTab: 'Conditional Access',
  applicationAssignTab: 'Application Assign',
  assignedIntunePolicies: 'Assigned Intune Policies',
  conditionalAccessPolicies: 'Conditional Access Policies',
  enterpriseApplications: 'Enterprise Applications',
  assignedToGroup: 'Assigned to Group',
  refresh: 'Refresh',
  remove: 'Remove',
  assign: 'Assign',
  noPolicies: 'No policies',
  noApplications: 'No applications',
  none: 'None',
  version: 'Version',
  applyConditionalAccess: 'Apply Conditional Access...',
  applyEnterpriseApps: 'Apply Enterprise Apps...',
  searchPolicies: 'Search policies...',
  searchApplications: 'Search applications...',
  assigned: 'Assigned',
  yes: 'Yes',
  close: 'Close'
};
export type StringKey = keyof typeof STRINGS;
export const t = (key: StringKey): string => STRINGS[key];
