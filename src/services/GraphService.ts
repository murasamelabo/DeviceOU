import { Client } from '@microsoft/microsoft-graph-client';
import { IGraphService } from './IGraphService';
import type { IDevice, IUser } from '../types';

// Graph API client wrapper service
export class GraphService implements IGraphService {
  // =====================
  // Conditional Access Policies
  // =====================
  async getConditionalAccessPolicies(): Promise<any[]> {
    try {
      const response = await this.client
        .api('/identity/conditionalAccess/policies')
        .get();
      return response.value || [];
    } catch (error) {
      console.error('Error retrieving conditional access policies:', error);
      return [];
    }
  }

  async addGroupToConditionalAccessPolicy(policyId: string, groupId: string): Promise<void> {
    try {
      // Retrieve policy
      const policy = await this.client
        .api(`/identity/conditionalAccess/policies/${policyId}`)
        .get();

      const users = policy.conditions?.users || {};
      const includeGroups: string[] = users.includeGroups || [];
      if (!includeGroups.includes(groupId)) {
        includeGroups.push(groupId);
      }

      const updatedPolicy = {
        conditions: {
          ...policy.conditions,
          users: {
            ...users,
            includeGroups
          }
        }
      };

      await this.client
        .api(`/identity/conditionalAccess/policies/${policyId}`)
        .update(updatedPolicy);
    } catch (error) {
      console.error('Error adding group to conditional access policy:', error);
      throw error;
    }
  }

  async removeGroupFromConditionalAccessPolicy(policyId: string, groupId: string): Promise<void> {
    try {
      const policy = await this.client
        .api(`/identity/conditionalAccess/policies/${policyId}`)
        .get();
      const users = policy.conditions?.users || {};
      const includeGroups: string[] = (users.includeGroups || []).filter((g: string) => g !== groupId);

      const updatedPolicy = {
        conditions: {
          ...policy.conditions,
          users: {
            ...users,
            includeGroups
          }
        }
      };

      await this.client
        .api(`/identity/conditionalAccess/policies/${policyId}`)
        .update(updatedPolicy);
    } catch (error) {
      console.error('Error removing group from conditional access policy:', error);
      throw error;
    }
  }

  // =====================
  // Enterprise Applications (Service Principals)
  // =====================
  async listEnterpriseApplications(pageSize: number = 50, skipToken: string = ''): Promise<{ applications: any[], nextLink: string | null }> {
    try {
      let request = this.client
        .api('/servicePrincipals')
        .select('id,displayName,appId,appRoles')
        .top(pageSize);
      if (skipToken) {
        request = request.query({ '$skiptoken': skipToken });
      }
      const response = await request.get();
      return {
        applications: response.value || [],
        nextLink: response['@odata.nextLink'] || null
      };
    } catch (error) {
      console.error('Error listing enterprise applications:', error);
      return { applications: [], nextLink: null };
    }
  }

  async getEnterpriseAppAssignments(servicePrincipalId: string): Promise<any[]> {
    try {
      const response = await this.client
        .api(`/servicePrincipals/${servicePrincipalId}/appRoleAssignedTo`)
        .get();
      return response.value || [];
    } catch (error) {
      console.error('Error retrieving enterprise app assignments:', error);
      return [];
    }
  }

  async assignGroupToEnterpriseApplication(servicePrincipalId: string, groupId: string, appRoleId?: string): Promise<any> {
    try {
      // If no appRoleId provided, fetch appRoles and pick default (first enabled) or null GUID
      if (!appRoleId) {
        try {
          const sp = await this.client.api(`/servicePrincipals/${servicePrincipalId}`).select('appRoles').get();
          if (sp.appRoles && sp.appRoles.length > 0) {
            const enabled = sp.appRoles.find((r: any) => r.isEnabled) || sp.appRoles[0];
            appRoleId = enabled.id;
          } else {
            // Fallback: zero GUID (user assignment enum style for some apps)
            appRoleId = '00000000-0000-0000-0000-000000000000';
          }
        } catch (e) {
          console.warn('Failed to resolve appRoleId, using default zero GUID:', e);
          appRoleId = '00000000-0000-0000-0000-000000000000';
        }
      }

      const payload = {
        principalId: groupId,
        resourceId: servicePrincipalId,
        appRoleId: appRoleId
      };
      const result = await this.client
        .api(`/servicePrincipals/${servicePrincipalId}/appRoleAssignedTo`)
        .post(payload);
      return result;
    } catch (error) {
      console.error('Error assigning group to enterprise application:', error);
      throw error;
    }
  }

  async removeGroupAssignmentFromEnterpriseApplication(servicePrincipalId: string, assignmentId: string): Promise<void> {
    try {
      await this.client
        .api(`/servicePrincipals/${servicePrincipalId}/appRoleAssignedTo/${assignmentId}`)
        .delete();
    } catch (error) {
      console.error('Error removing enterprise app assignment:', error);
      throw error;
    }
  }
  private client: Client;
  private static instance: GraphService;
  private accessToken: string; // Stored access token

  // Basic fetch helper - fallback when Graph client features are insufficient
  private static async fetchWithToken(url: string, token: string): Promise<any> {
    console.log(`Executing low-level HTTP request: ${url}`);
    try {
      const response = await fetch(url, {
        method: 'GET',
        headers: {
          'Authorization': `Bearer ${token}`,
          'Content-Type': 'application/json',
          'Accept': 'application/json'
        }
      });
      
      console.log(`Response status: ${response.status}`);
      if (!response.ok) {
        const errorText = await response.text();
        console.error('HTTP error response:', errorText);
        throw new Error(`HTTP error ${response.status}: ${errorText}`);
      }
      
      const data = await response.json();
      console.log('Fetch success:', data);
      return data;
    } catch (error) {
      console.error('Fetch error:', error);
      throw error;
    }
  }

  private constructor(token: string) {
  console.log('GraphService constructor called. Token length:', token ? token.length : 'none');
  console.log('Token prefix:', token ? `${token.substring(0, 15)}...` : 'none');
    
  // Store token
    this.accessToken = token;
    
    try {
      // Initialize client with inline auth provider
      this.client = Client.init({
        // Callback style auth provider
        authProvider: (done) => {
          console.log('authProvider callback invoked');
          done(null, token);
        },
        // Enable debug logging
        debugLogging: true
      });
      console.log('Graph client initialization succeeded');
      
  // Re-store token in instance variable
      this.accessToken = token;
      
    // Access token diagnostic decode
      const tokenParts = token.split('.');
      if (tokenParts.length === 3) {
        try {
      // Decode JWT header & payload only
          const header = JSON.parse(atob(tokenParts[0]));
      // Decode payload (normalize padding)
          const base64Payload = tokenParts[1].replace(/-/g, '+').replace(/_/g, '/');
          const payload = JSON.parse(atob(base64Payload));
          
      console.log('Token header:', header);
      console.log('Token scopes:', payload.scp || payload.roles || 'No scope info');
      console.log('Token expiry:', new Date(payload.exp * 1000).toLocaleString());
        } catch (e) {
      console.error('Token parsing error:', e);
        }
      }
    } catch (error) {
    console.error('Graph client initialization failed:', error);
      throw error;
    }
  }

  // Always return a new instance (not a strict singleton)
  public static getInstance(token: string): GraphService {
    console.log('GraphService.getInstance invoked');
    console.log('Creating new GraphService instance');
    return new GraphService(token);
  }
  
  // Retrieve access token (best-effort)
  async getAccessToken(): Promise<string | null> {
    // Try to read from client internals
    try {
      const token = this.getTokenFromClient();
      if (token) {
        return token;
      }
    } catch (e) {
      console.error('Failed to obtain token from authProvider path:', e);
    }
    
    // Fallback to stored token
    if (this.accessToken) {
      return this.accessToken;
    }
    
    return null;
  }
  
  // Get application object ID for given appId
  async getAppObjectId(appId: string): Promise<string | null> {
    try {
      console.log('Retrieving application object ID - appId:', appId);
      const response = await this.client.api('/applications')
        .filter(`appId eq '${appId}'`)
        .get();
        
      if (!response.value || response.value.length === 0) {
        console.error('Application not found. Please verify it is registered.');
        return null;
      }
      
      const appObjectId = response.value[0].id;
      console.log(`Application object ID: ${appObjectId}`);
      return appObjectId;
    } catch (error) {
      console.error('Error retrieving application object ID:', error);
      return null;
    }
  }

  // Check if a group exists using Microsoft Graph API
  async checkGroupExists(groupName: string): Promise<boolean> {
    try {
      console.log(`Checking if group "${groupName}" exists...`);
      const response = await this.client
        .api('/groups')
        .filter(`displayName eq '${groupName}'`)
        .get();
      
      console.log('Group search API response:', response);
      
      const exists = response.value && response.value.length > 0;
      console.log(`Group "${groupName}" exists: ${exists}`);
      
      if (exists && response.value && response.value.length > 0) {
        console.log('Found group object:', response.value[0]);
      }
      
      return exists;
    } catch (error: any) {
      console.error('Error checking group exists:', error);
      console.error('Error details:', {
        message: error.message,
        code: error.code || error.errorCode,
        statusCode: error.statusCode,
        response: error.response
      });
      // Explicitly return false so caller treats as non-existent
      return false;
    }
  }

  // List directory extension properties
  async listExtensionProperties(): Promise<any> {
    try {
      // Get application ID
      const appId = require('../config/authConfig').appConfig.clientId;
      console.log('Listing directory extension properties... App ID:', appId);
      
      try {
        // Get application object ID
        const appsResponse = await this.client.api('/applications')
          .filter(`appId eq '${appId}'`)
          .get();
          
        if (!appsResponse.value || appsResponse.value.length === 0) {
          console.error('Application not found. Please verify it is registered.');
          return { value: [] }; // Return empty result
        }
        
        const appObjectId = appsResponse.value[0].id;
        console.log(`Application object ID: ${appObjectId}`);
        
        // Retrieve extension properties
        const response = await this.client
          .api(`/applications/${appObjectId}/extensionProperties`)
          .get();
        
        console.log('Directory extension properties API response:', response);
        return response;
      } catch (error: any) {
        console.error('Error listing extension properties:', error);
        console.error('Error detail:', {
          message: error.message,
          code: error.code || error.errorCode,
          statusCode: error.statusCode,
          response: error.response && error.response.body ? 
            (typeof error.response.body === 'string' ? error.response.body : JSON.stringify(error.response.body)) : 
            'No response body'
        });
        
        // Return empty result even on API error
        return { value: [] };
      }
    } catch (error) {
      console.error('Fatal error listing extension properties:', error);
      // Return empty result on fatal error too
      return { value: [] };
    }
  }
  
  // Check if a directory extension property exists
  async checkExtensionPropertyExists(propertyName: string): Promise<boolean> {
    try {
      // Get application ID
      const appId = require('../config/authConfig').appConfig.clientId;
      console.log(`Checking existence of directory extension property "${propertyName}"... App ID: ${appId}`);
      
      // Get application object ID
      const appsResponse = await this.client.api('/applications')
        .filter(`appId eq '${appId}'`)
        .get();
        
      if (!appsResponse.value || appsResponse.value.length === 0) {
        console.error('Application not found. Please verify it is registered.');
        return false;
      }
      
      const appObjectId = appsResponse.value[0].id;
      console.log(`Application object ID: ${appObjectId}`);
      
      // Retrieve extension properties for application
      const response = await this.client
        .api(`/applications/${appObjectId}/extensionProperties`)
        .get();
      
      console.log('Extension property API response:', response);
      
      // Determine if property exists
      const exists = response.value && response.value.some((prop: { name: string }) => prop.name === propertyName);
      console.log(`Extension property "${propertyName}" exists: ${exists}`);
      
      // Log details if present
      if (exists && response.value) {
        const extensionProp = response.value.find((prop: { name: string }) => prop.name === propertyName);
        if (extensionProp) {
          console.log('Extension property detail:', {
            name: extensionProp.name,
            dataType: extensionProp.dataType,
            targetObjects: extensionProp.targetObjects,
            id: extensionProp.id
          });
        
          // Verify all required target object types present
          const requiredTargetObjects = ['User', 'Group', 'Device'];
          const hasAllTargets = requiredTargetObjects.every(
            type => extensionProp.targetObjects.includes(type)
          );
          
          if (!hasAllTargets) {
            console.warn('Existing extension property does not include all required target objects:',
              extensionProp.targetObjects);
            console.warn('Required target objects:', requiredTargetObjects);
          }
        }
      }
      
      return exists;
    } catch (error: any) {
      console.error('Error checking schema extension exists:', error);
      console.error('Error details:', {
        message: error.message,
        code: error.code || error.errorCode,
        statusCode: error.statusCode,
        response: error.response
      });
      // Return false so caller can continue gracefully
      return false;
    }
  }

  // Create a directory extension property (ouPath)
  async createExtensionProperty(appId: string): Promise<any> {
    try {
      console.log('Creating directory extension property. appId:', appId);
      
      // Check for existing properties first
      try {
        const existingProps = await this.listExtensionProperties();
        if (existingProps && existingProps.value && existingProps.value.length > 0) {
          console.log('Existing extension properties:', existingProps.value);
          
          // Search for property explicitly named 'ouPath'
          const existingProp = existingProps.value.find((p: any) => p.name === 'ouPath');
          if (existingProp) {
            console.log('Extension property with same name already exists. Reusing:', existingProp);
            return existingProp;
          }
          
          // Attempt partial match
          const partialMatch = existingProps.value.find((p: any) => 
            p.name.includes('ouPath') || ('ouPath'.includes(p.name))
          );
          
          if (partialMatch) {
            console.log('Found similar extension property name:', partialMatch);
            return partialMatch;
          }
          
          // Fallback: return first extension property
          console.log('No matching extension property; returning first available:', existingProps.value[0]);
          return existingProps.value[0];
        }
      } catch (checkError) {
        console.warn('Error while checking existing extension properties; continuing:', checkError);
      }
      
      // Fetch application object ID
      console.log('Looking up application object...');
      const appsResponse = await this.client.api('/applications')
        .filter(`appId eq '${appId}'`)
        .get();
        
      if (!appsResponse.value || appsResponse.value.length === 0) {
        console.error('Application not found. Please verify it is registered.');
        throw new Error(`Application (appId=${appId}) not found.`);
      }
      
      const appObjectId = appsResponse.value[0].id;
      console.log(`Application object ID: ${appObjectId}`);
      
      // Directly re-check extension properties on application
      try {
        const directAppProps = await this.client.api(`/applications/${appObjectId}/extensionProperties`).get();
        if (directAppProps && directAppProps.value && directAppProps.value.length > 0) {
          console.log('Directly retrieved extension properties:', directAppProps.value);
          
          // Exact match
          const existingProp = directAppProps.value.find((p: any) => p.name === 'ouPath');
          if (existingProp) {
            console.log('Found exact extension property via direct query:', existingProp);
            return existingProp;
          }
          
          // Partial match
          const partialMatch = directAppProps.value.find((p: any) => 
            p.name.includes('ouPath') || ('ouPath'.includes(p.name))
          );
          
          if (partialMatch) {
            console.log('Found similar extension property via direct query:', partialMatch);
            return partialMatch;
          }
          
          // Fallback: return first property
            console.log('No matching extension property via direct query; returning first:', directAppProps.value[0]);
          return directAppProps.value[0];
        }
      } catch (directCheckError) {
        console.warn('Error during direct extension property query; continuing:', directCheckError);
      }
      
      // Extension property definition
      const extensionProperty = {
        name: 'ouPath', // use camelCase
        dataType: 'String',
        targetObjects: ['User', 'Group', 'Device'] // target user, group, device
      };
      
      console.log('Creating directory extension property payload:', extensionProperty);
      try {
        const result = await this.client.api(`/applications/${appObjectId}/extensionProperties`).post(extensionProperty);
        console.log('Extension property creation result:', result);
        return result;
      } catch (postError: any) {
        // 409 Conflict indicates property likely already exists
        if (postError.statusCode === 409) {
          console.log('Extension property may already exist. Attempting to re-fetch.');
          
          // Final attempt: list again
          const finalCheck = await this.listExtensionProperties();
          if (finalCheck.value && finalCheck.value.length > 0) {
            // Exact match
            const existingProp = finalCheck.value.find((p: any) => p.name === 'ouPath');
            if (existingProp) {
              console.log('Conflict resolved: existing extension property found:', existingProp);
              return existingProp;
            }
            
            // Partial match
            const partialMatch = finalCheck.value.find((p: any) => 
              p.name.includes('ouPath') || ('ouPath'.includes(p.name))
            );
            
            if (partialMatch) {
              console.log('Conflict resolved: similar extension property found:', partialMatch);
              return partialMatch;
            }
            
            // Fallback: return first property
            console.log('Conflict unresolved by match; returning first extension property:', finalCheck.value[0]);
            return finalCheck.value[0];
          }
        }
        
        console.error('Error creating extension property:', postError);
        console.error('Detailed error info:', postError.response ? postError.response : postError);
        
        // Parse nested response if present
        if (postError.response && postError.response.body) {
          try {
            const errorBody = typeof postError.response.body === 'string' 
              ? JSON.parse(postError.response.body) 
              : postError.response.body;
            
            console.error('Graph error response body:', errorBody);
            
            // Show detailed error message if available
            if (errorBody.error) {
              console.error('Error code:', errorBody.error.code);
              console.error('Error message:', errorBody.error.message);
            }
          } catch (e) {
            console.error('Failed to parse error response body:', e);
          }
        }
        
        // Final best-effort attempt before throwing
        try {
          console.log('Final attempt: retrieve extension properties again...');
          const lastTry = await this.client.api(`/applications/${appObjectId}/extensionProperties`).get();
          if (lastTry && lastTry.value && lastTry.value.length > 0) {
            console.log('Final attempt succeeded, returning first extension property:', lastTry.value);
            return lastTry.value[0];
          }
        } catch (lastTryError) {
          console.error('Final attempt also failed:', lastTryError);
        }
        
        throw postError;
      }
    } catch (error: any) {
      console.error('Fatal error during extension property creation:', error);
      
      // Fallback: attempt to find existing extension property despite error
      try {
        console.log('Fallback after fatal error: checking for existing extension properties');
        // Re-acquire application ID
        const appId = require('../config/authConfig').appConfig.clientId;
        // Fetch application object ID
        const appsResponse = await this.client.api('/applications')
          .filter(`appId eq '${appId}'`)
          .get();
          
        if (appsResponse.value && appsResponse.value.length > 0) {
          const appObjectId = appsResponse.value[0].id;
          // Directly list extension properties
          const lastAttempt = await this.client
            .api(`/applications/${appObjectId}/extensionProperties`)
            .get();
            
          if (lastAttempt && lastAttempt.value && lastAttempt.value.length > 0) {
            console.log('Fallback retrieved extension properties:', lastAttempt.value);
            
            // Exact match
            const prop = lastAttempt.value.find((p: any) => p.name === 'ouPath');
            if (prop) {
              console.log('Fallback success: found existing ouPath extension property:', prop);
              return prop;
            }
            
            // Partial match
            const partialMatch = lastAttempt.value.find((p: any) => 
              p.name.includes('ouPath') || ('ouPath'.includes(p.name))
            );
            
            if (partialMatch) {
              console.log('Fallback success: found similar extension property:', partialMatch);
              return partialMatch;
            }
            
            // Fallback: return first property
            console.log('No matching extension property found in fallback; returning first:', lastAttempt.value[0]);
            return lastAttempt.value[0];
          }
        }
      } catch (fallbackError) {
        console.error('Error during fallback listing:', fallbackError);
      }
      
      throw error;
    }
  }
  
  // Create isOU extension property
  async createIsOUExtensionProperty(appId: string): Promise<any> {
    try {
      console.log('Creating isOU extension property. appId:', appId);
      
      // Check for existing properties first
      try {
        const existingProps = await this.listExtensionProperties();
        if (existingProps && existingProps.value && existingProps.value.length > 0) {
          console.log('Existing extension properties:', existingProps.value);
          
          // Search for property named 'isOU'
          const existingProp = existingProps.value.find((p: any) => p.name === 'isOU');
          if (existingProp) {
            console.log('isOU extension property already exists. Reusing:', existingProp);
            return existingProp;
          }
        }
      } catch (checkError) {
        console.warn('Error while checking existing extension properties; continuing:', checkError);
      }
      
      // Fetch application object ID
      console.log('Looking up application object...');
      const appsResponse = await this.client.api('/applications')
        .filter(`appId eq '${appId}'`)
        .get();
        
      if (!appsResponse.value || appsResponse.value.length === 0) {
        console.error('Application not found. Please verify it is registered.');
        throw new Error(`Application (appId=${appId}) not found.`);
      }
      
      const appObjectId = appsResponse.value[0].id;
      console.log(`Application object ID: ${appObjectId}`);
      
      // Extension property definition
      const extensionProperty = {
        name: 'isOU', // isOU property
        dataType: 'Integer',
        targetObjects: ['Group'] // groups only
      };
      
      console.log('Creating isOU extension property payload:', extensionProperty);
      try {
        const result = await this.client.api(`/applications/${appObjectId}/extensionProperties`).post(extensionProperty);
        console.log('isOU extension property creation result:', result);
        return result;
      } catch (postError: any) {
        // 409 Conflict indicates property likely already exists
        if (postError.statusCode === 409) {
          console.log('isOU extension property may already exist. Attempting to re-fetch.');
          
          // Final attempt: list again
          const finalCheck = await this.listExtensionProperties();
          if (finalCheck.value && finalCheck.value.length > 0) {
            // Exact match
            const existingProp = finalCheck.value.find((p: any) => p.name === 'isOU');
            if (existingProp) {
              console.log('Conflict resolved: existing isOU extension property found:', existingProp);
              return existingProp;
            }
          }
        }
        
        console.error('Error creating isOU extension property:', postError);
        throw postError;
      }
    } catch (error: any) {
      console.error('Fatal error during isOU extension property creation:', error);
      throw error;
    }
  }
  
  // Create auId extension property (unique identifier for Administrative Unit)
  async createAuIdExtensionProperty(appId: string): Promise<any> {
    try {
      console.log('Creating auId extension property. appId:', appId);
      
      // Check existing properties first
      try {
        const existingProps = await this.listExtensionProperties();
        if (existingProps && existingProps.value && existingProps.value.length > 0) {
          console.log('Existing extension properties:', existingProps.value);
          
          // Look for property explicitly named 'auId'
          const existingProp = existingProps.value.find((p: any) => p.name === 'auId');
          if (existingProp) {
            console.log('auId extension property already exists. Reusing:', existingProp);
            return existingProp;
          }
        }
      } catch (checkError) {
        console.warn('Error while checking existing extension properties; continuing:', checkError);
      }
      
      // Lookup application object ID
      console.log('Looking up application object...');
      const appsResponse = await this.client.api('/applications')
        .filter(`appId eq '${appId}'`)
        .get();
        
      if (!appsResponse.value || appsResponse.value.length === 0) {
        console.error('Application not found. Please verify it is registered.');
        throw new Error(`Application (appId=${appId}) not found.`);
      }
      
      const appObjectId = appsResponse.value[0].id;
      console.log(`Application object ID: ${appObjectId}`);
      
      // Re-check extension properties directly on application
      try {
        const directAppProps = await this.client.api(`/applications/${appObjectId}/extensionProperties`).get();
        if (directAppProps && directAppProps.value && directAppProps.value.length > 0) {
          console.log('Directly retrieved extension properties:', directAppProps.value);
          
          // Exact match
          const existingProp = directAppProps.value.find((p: any) => p.name === 'auId');
          if (existingProp) {
            console.log('Found auId extension property via direct query:', existingProp);
            return existingProp;
          }
        }
      } catch (directCheckError) {
        console.warn('Error during direct query for extension properties; continuing:', directCheckError);
      }
      
      // Extension property definition
      const extensionProperty = {
        name: 'auId', // auId property
        dataType: 'String',
        targetObjects: ['User', 'Group', 'Device', 'DirectoryObject'] // wide object type support
      };
      
      console.log('Creating auId extension property payload:', extensionProperty);
      try {
        const result = await this.client.api(`/applications/${appObjectId}/extensionProperties`).post(extensionProperty);
        console.log('auId extension property creation result:', result);
        return result;
      } catch (postError: any) {
        // 409 Conflict indicates property may already exist
        if (postError.statusCode === 409 || 
            (postError.response && postError.response.status === 409) ||
            (postError.code && postError.code.includes('Conflict'))) {
          console.log('auId extension property may already exist. Attempting to re-fetch.');
          
          // Final attempt: list again
          const finalCheck = await this.listExtensionProperties();
          if (finalCheck.value && finalCheck.value.length > 0) {
            // Exact match
            const existingProp = finalCheck.value.find((p: any) => p.name === 'auId');
            if (existingProp) {
              console.log('Conflict resolved: existing auId extension property found:', existingProp);
              return existingProp;
            }
            
            // Fallback: return first property
            console.log('Conflict unresolved by exact match; returning first extension property:', finalCheck.value[0]);
            return finalCheck.value[0];
          }
        }
        
        console.error('Error creating auId extension property:', postError);
        console.error('Detailed error info:', postError.response ? postError.response : postError);
        
        // Parse nested response if present
        if (postError.response && postError.response.body) {
          try {
            const errorBody = typeof postError.response.body === 'string' 
              ? JSON.parse(postError.response.body) 
              : postError.response.body;
            
            console.error('Graph error response body:', errorBody);
            
            // Show detailed error message if available
            if (errorBody.error) {
              console.error('Error code:', errorBody.error.code);
              console.error('Error message:', errorBody.error.message);
            }
          } catch (e) {
            console.error('Failed to parse error response body:', e);
          }
        }
        
        // Fallback synthetic object
        return {
          name: 'auId',
          dataType: 'String',
          id: `extension_fallback_${Date.now()}_auId`,
          targetObjects: ['User', 'Group', 'Device']
        };
      }
    } catch (error: any) {
      console.error('Fatal error during auId extension property creation:', error);
      
      // Final fallback synthetic object
      return {
        name: 'auId',
        dataType: 'String',
        id: `extension_fallback_${Date.now()}_auId`,
        targetObjects: ['User', 'Group', 'Device']
      };
    }
  }

  // Retrieve (or create) extension property ID/name for given property
  async getExtensionPropertyId(propertyName: string): Promise<string | null> {
    try {
  // Acquire application (client) ID
      const appId = require('../config/authConfig').appConfig.clientId;
  console.log(`Starting extension property resolution... appId: ${appId}, property: ${propertyName}`);
      
  // Build expected canonical extension property name (extension_<appIdNoDashes>_<propertyName>)
  // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      const extensionNameFormat = `extension_${appIdWithoutDashes}_${propertyName}`;
  console.log(`Canonical extension property name format: ${extensionNameFormat}`);
      
  // First attempt: generic list query
  console.log('Listing extension properties (generic method)...');
      try {
        const allExtensions = await this.listExtensionProperties();
  console.log('Fetched extension properties:', allExtensions);
        
        if (allExtensions && allExtensions.value && allExtensions.value.length > 0) {
          // Log each property for diagnostics
          console.log('Extension property names:');
          allExtensions.value.forEach((prop: any, index: number) => {
            console.log(`[${index}] name: ${prop.name}, id: ${prop.id}, canonical: extension_${appIdWithoutDashes}_${prop.name}`);
          });
          
          // Try exact match first
          const property = allExtensions.value.find((prop: any) => prop.name === propertyName);
          if (property) {
            console.log(`Found extension property (generic exact) ${propertyName}:`, property);
            // Check if already has extension_ prefix
            const propName = property.name;
            const extensionPropertyName = propName.startsWith('extension_') 
              ? propName 
              : `extension_${appIdWithoutDashes}_${propName}`;
            console.log(`Returning extension property name: ${extensionPropertyName}`);
            return extensionPropertyName;
          } 
          
          // Fallback: partial match
            console.log('Exact match not found. Trying partial match...');
          const partialMatch = allExtensions.value.find((prop: any) => 
            prop.name.includes(propertyName) || (propertyName.includes(prop.name))
          );
          
          if (partialMatch) {
            console.log('Found extension property (generic partial):', partialMatch);
            // Check prefix
            const matchName = partialMatch.name;
            const extensionPropertyName = matchName.startsWith('extension_') 
              ? matchName 
              : `extension_${appIdWithoutDashes}_${matchName}`;
            console.log(`Returning extension property name: ${extensionPropertyName}`);
            return extensionPropertyName;
          } else {
            console.log(`Property ${propertyName} not found (generic list).`);
          }
        } else {
          console.log('No extension properties returned (empty list).');
          // Attempt creation if not found
          console.log('Attempting to create extension property...');
          const createdProperty = await this.createExtensionProperty(appId);
          if (createdProperty && createdProperty.name) {
            console.log('Created new extension property:', createdProperty);
            const extensionPropertyName = `extension_${appIdWithoutDashes}_${createdProperty.name}`;
            console.log(`Returning extension property name: ${extensionPropertyName}`);
            return extensionPropertyName;
          }
        }
      } catch (generalError) {
  console.warn('Generic extension property listing error (continuing):', generalError);
      }
      
  // Second attempt: fetch application object id then query its extensionProperties
      try {
  console.log('Querying application object ID for direct extensionProperties fetch...');
        const appsResponse = await this.client.api('/applications')
          .filter(`appId eq '${appId}'`)
          .get();
          
        if (!appsResponse.value || appsResponse.value.length === 0) {
          console.error('Application not found. Will attempt creation as last resort.');
          // Last resort: attempt creation
          const createdProperty = await this.createExtensionProperty(appId);
          if (createdProperty && createdProperty.name) {
            // Check whether property name already starts with extension_
            const appIdWithoutDashes = appId.replace(/-/g, '');
            const propName = createdProperty.name;
            const extensionPropertyName = propName.startsWith('extension_')
              ? propName
              : `extension_${appIdWithoutDashes}_${propName}`;
            console.log(`Returning extension property name: ${extensionPropertyName}`);
            return extensionPropertyName;
          }
          return null;
        }
        
        const appObjectId = appsResponse.value[0].id;
  console.log(`Application object ID: ${appObjectId}`);
        
        const response = await this.client
          .api(`/applications/${appObjectId}/extensionProperties`)
          .get();
        
        if (response.value && response.value.length > 0) {
          console.log('Direct query extension properties:', response.value);
          
          // Log all names (direct)
          console.log('Extension property names (direct):');
          response.value.forEach((prop: any, index: number) => {
            console.log(`[${index}] name: ${prop.name}, id: ${prop.id}`);
          });
          
          // Exact match attempt
          const property = response.value.find((prop: any) => prop.name === propertyName);
          if (property) {
            console.log(`Found extension property (direct exact) ${propertyName}:`, property);
            return property.id;
          } 
          
          // Partial match fallback
          console.log('Exact match not found (direct). Trying partial match...');
          const partialMatch = response.value.find((prop: any) => 
            prop.name.includes(propertyName) || (propertyName.includes(prop.name))
          );
          
          if (partialMatch) {
            console.log('Found extension property (direct partial):', partialMatch);
            return partialMatch.id;
          } else {
            console.log(`Property ${propertyName} not found (direct).`);
          }
        } else {
          console.log('No extension properties found via direct query (empty list).');
          
          // If still not found, attempt to create extension property
          console.log('Attempting creation (direct path)...');
          const createdProperty = await this.createExtensionProperty(appId);
          if (createdProperty && createdProperty.id) {
            console.log('Created extension property (direct path):', createdProperty);
            return createdProperty.id;
          }
        }
      } catch (directError) {
  console.warn('Direct extension property query error:', directError);
      }
      
  console.log(`Extension property ${propertyName} not resolved yet. Trying backup strategies...`);
      
  // Backup method 1: alternate listing pattern via client
      try {
  console.log('Backup method 1: alternate Graph API listing pattern');
        
  // Direct client API request
        const applications = await this.client
          .api('/applications')
          .filter(`appId eq '${appId}'`)
          .select('id,displayName,appId')
          .get();
          
        if (applications.value && applications.value.length > 0) {
          const objId = applications.value[0].id;
          console.log('Backup method 1 application object ID:', objId);
          
          // Fetch extension properties (backup method)
          const extensionProps = await this.client
            .api(`/applications/${objId}/extensionProperties`)
            .get();
            
          console.log('Backup method 1 extension properties result:', extensionProps);
          
          if (extensionProps && extensionProps.value) {
            // Remove dashes from appId
            const appIdWithoutDashes = appId.replace(/-/g, '');
            
            // Exact match
            const property = extensionProps.value.find((p: any) => p.name === propertyName);
            if (property) {
              console.log('Backup method 1 found extension property (exact):', property);
              // Check prefix
              const propName = property.name;
              const extensionPropertyName = propName.startsWith('extension_') 
                ? propName 
                : `extension_${appIdWithoutDashes}_${propName}`;
              console.log(`Returning extension property name: ${extensionPropertyName}`);
              return extensionPropertyName;
            }
            
            // Partial match fallback
            console.log('Exact match not found. Trying partial match...');
            const partialMatch = extensionProps.value.find((p: any) => 
              p.name.includes(propertyName) || (propertyName.includes(p.name))
            );
            
            if (partialMatch) {
              console.log('Backup method 1 found extension property (partial):', partialMatch);
              // Check prefix
              const matchName = partialMatch.name;
              const extensionPropertyName = matchName.startsWith('extension_') 
                ? matchName 
                : `extension_${appIdWithoutDashes}_${matchName}`;
              console.log(`Returning extension property name: ${extensionPropertyName}`);
              return extensionPropertyName;
            }
            
            // Otherwise, fall back to first property
            if (extensionProps.value.length > 0) {
              console.log('No matching property. Using first:', extensionProps.value[0]);
              // Check prefix
              const firstName = extensionProps.value[0].name;
              const extensionPropertyName = firstName.startsWith('extension_') 
                ? firstName 
                : `extension_${appIdWithoutDashes}_${firstName}`;
              console.log(`Returning extension property name: ${extensionPropertyName}`);
              return extensionPropertyName;
            }
          }
        }
      } catch (backupError) {
  console.error('Backup method 1 error:', backupError);
      }
      
  // Backup method 2: different Graph API call variant
      try {
  console.log('Backup method 2: alternate Graph API call pattern');
        
  // Get application object ID
        const applications = await this.client
          .api('/applications')
          .filter(`appId eq '${appId}'`)
          .select('id,displayName,appId')
          .get();
          
        if (applications && applications.value && applications.value.length > 0) {
          const appObjectId = applications.value[0].id;
          console.log('Backup method 2 application object ID:', appObjectId);
          
          // Retrieve extension properties
          const propsResponse = await this.client
            .api(`/applications/${appObjectId}/extensionProperties`)
            .get();
            
          console.log('Backup method 2 extension properties result:', propsResponse);
          
          if (propsResponse && propsResponse.value) {
            // Remove dashes
            const appIdWithoutDashes = appId.replace(/-/g, '');
            
            // Exact match
            const prop = propsResponse.value.find((p: any) => p.name === propertyName);
            if (prop) {
              console.log('Backup method 2 found extension property (exact):', prop);
              // Check prefix
              const propName = prop.name;
              const extensionPropertyName = propName.startsWith('extension_') 
                ? propName 
                : `extension_${appIdWithoutDashes}_${propName}`;
              console.log(`Returning extension property name: ${extensionPropertyName}`);
              return extensionPropertyName;
            }
            
            // Partial match fallback
            const partialMatch = propsResponse.value.find((p: any) => 
              p.name.includes(propertyName) || (propertyName.includes(p.name))
            );
            
            if (partialMatch) {
              console.log('Backup method 2 found extension property (partial):', partialMatch);
              // Check prefix
              const matchName = partialMatch.name;
              const extensionPropertyName = matchName.startsWith('extension_') 
                ? matchName 
                : `extension_${appIdWithoutDashes}_${matchName}`;
              console.log(`Returning extension property name: ${extensionPropertyName}`);
              return extensionPropertyName;
            }
            
            // Else fallback to first property
            if (propsResponse.value.length > 0) {
              console.log('No matching property. Using first:', propsResponse.value[0]);
              // Prefix check
              const firstName = propsResponse.value[0].name;
              const extensionPropertyName = firstName.startsWith('extension_') 
                ? firstName 
                : `extension_${appIdWithoutDashes}_${firstName}`;
              console.log(`Returning extension property name: ${extensionPropertyName}`);
              return extensionPropertyName;
            }
          }
        }
      } catch (backupError2) {
  console.error('Backup method 2 error:', backupError2);
      }
      
  console.log('All resolution strategies failed. Returning fallback canonical name.');
  // Return canonical form fallback
      return `extension_${appIdWithoutDashes}_${propertyName}`;
    } catch (error) {
      console.error('Error getting extension property ID:', error);
      try {
  // On error also provide fallback; reacquire appId
        const { appConfig } = require('../config/authConfig');
        const fallbackAppId = appConfig.clientId;
        const fallbackAppIdWithoutDashes = fallbackAppId.replace(/-/g, '');
  // Return canonical fallback
        return `extension_${fallbackAppIdWithoutDashes}_${propertyName}`;
      } catch (e) {
  // Final fallback
  console.error('Error while generating fallback value:', e);
        return `extension_fallback_${propertyName}_${Date.now()}`;
      }
    }
  }

  // Create root group
  async createRootGroup(tenantId: string, extensionPropertyName: string): Promise<any> {
    try {
  console.log('Starting root group creation - tenant ID:', tenantId);
      
  // Obtain extension property ID
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
      if (!extensionPropertyId) {
  throw new Error(`Extension property ID not found for ${extensionPropertyName}.`);
      }
      
  // Compute isOU extension property ID
      const appId = require('../config/authConfig').appConfig.clientId;
      const appIdWithoutDashes = appId.replace(/-/g, '');
      const isOUExtensionId = `extension_${appIdWithoutDashes}_isOU`;
      
      try {
  // Create isOU extension property if it doesn't exist
        await this.createIsOUExtensionProperty(appId);
  console.log('isOU extension property ID:', isOUExtensionId);
      } catch (isOUError) {
  console.error('Error while processing isOU extension property:', isOUError);
      }
      
  // Create dynamic device group
      const group: any = {
        displayName: 'D_OU=OrgRoot',
        description: 'Root organizational unit for devices',
        mailEnabled: false,
        mailNickname: 'device-ou-root',
        securityEnabled: true,
        groupTypes: ['DynamicMembership'],
        membershipRule: `device.${extensionPropertyId} startsWith "TID=${tenantId},D_OU=OrgRoot"`,
        membershipRuleProcessingState: 'On',
  // Set extension property value
        [extensionPropertyId]: `TID=${tenantId},D_OU=OrgRoot`,
  // Always set isOU extension property
        [isOUExtensionId]: 1
      };
      
  console.log('Set isOU=1 on root group:', isOUExtensionId);
      
  console.log('Group payload to create:', JSON.stringify(group, null, 2));
      
  // Create group
      const newGroup = await this.client.api('/groups').post(group);
  console.log('Group creation result:', newGroup);
      
      if (newGroup && newGroup.id) {
        return newGroup;
      } else {
  throw new Error('Group creation failed or group not persisted correctly.');
      }
    } catch (error: any) {
      console.error('Error creating root group:', error);
  console.error('Error details:', error.response ? error.response : error);
      throw error;
    }
  }

  // Retrieve groups
  async getGroupById(groupId: string, extensionPropertyName: string): Promise<any> {
    try {
  // Acquire application (client) ID
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
  console.log(`Application ID used for group retrieval: ${appId}`);
      
  // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
  // Build full extension property name (extension_<appIdWithoutDashes>_ouPath)
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
  console.log('Directly constructed full extension property name:', fullExtensionPropertyName);
      
  // Retrieve extension property ID (for compatibility)
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
  console.log('Resolved extension property ID:', extensionPropertyId);
      
  // Fields to select including extension property (try both forms)
      const selectFields = `id,displayName,description,${fullExtensionPropertyName}`;
  console.log('Fields used in select clause:', selectFields);
      
  // Fetch group (explicitly selecting extension properties)
  console.log(`Fetching group ID ${groupId}. select fields: ${selectFields}`);
      
      try {
        const result = await this.client
          .api(`/groups/${groupId}`)
          .select(selectFields)
          .expand('extensions')
          .get();
          
  console.log(`Fetch result for group ID ${groupId}:`, result);
  console.log('Group extension properties:', result.extensions);
        
  // Look for extension property exposed as direct field
        const directProps = Object.keys(result).filter(key => key.startsWith('extension_'));
        if (directProps.length > 0) {
          console.log('Extension properties present as direct fields:', directProps);
          directProps.forEach(prop => {
            console.log(`${prop}: ${result[prop]}`);
          });
          
          // Assign OU Path to group
          if (result[fullExtensionPropertyName]) {
            console.log(`Assigned OU Path to group: ${result[fullExtensionPropertyName]}`);
            result.ouPath = result[fullExtensionPropertyName];
          }
        }
        
  // Process extension values from extensions array
        if (result.extensions && result.extensions.length > 0) {
          for (const ext of result.extensions) {
            if (ext[fullExtensionPropertyName] !== undefined) {
              const extValue = ext[fullExtensionPropertyName];
              console.log(`Extension property value for group "${result.displayName}":`, extValue);
              // Attach value onto group object
              result.ouPath = extValue;
              break;
            }
          }
        }
        
        return result;
      } catch (error) {
  console.error(`Error occurred while fetching group ID ${groupId}:`, error);
        throw error;
      }
    } catch (error) {
      console.error('Error getting group by id:', error);
      throw error;
    }
  }

  // Retrieve by group name
  async getGroupByName(groupName: string, extensionPropertyName: string): Promise<any> {
    try {
  console.log(`Searching for group by name "${groupName}"...`);
  console.log('Using extension property:', extensionPropertyName);
      
  // Acquire application (client) ID
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
  console.log(`App ID used for group name search: ${appId}`);
      
  // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
  // Build full extension property name (extension_<appIdWithoutDashes>_ouPath)
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
  console.log('Directly constructed full extension property name:', fullExtensionPropertyName);
      
  // Retrieve extension property ID (compatibility)
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
  console.log('Resolved extension property ID:', extensionPropertyId);
      
  // Select fields incl. extension property (both forms)
      const selectFields = `id,displayName,description,${fullExtensionPropertyName},${extensionPropertyId}`;
    console.log('Fields used in select clause:', selectFields);
      
  // Ensure extension property name properly escaped for SELECT
    console.log(`Retrieving group name ${groupName}. select clause: ${selectFields}`);
      
      const response = await this.client
        .api('/groups')
        .filter(`displayName eq '${groupName}'`)
        .select(selectFields)
        .expand(`extensions`)
        .get();
      
  console.log('Group search API response:', response);
      
      if (response.value && response.value.length > 0) {
        const group = response.value[0];
  console.log(`Group "${groupName}" found:`, group);
        
  // Verify extension property info present
        let hasExtensionData = false;
        
  // Look for direct property exposure
        const directProps = Object.keys(group).filter(key => key.startsWith('extension_'));
        if (directProps.length > 0) {
          console.log('Directly exposed extension properties:', directProps);
          directProps.forEach(prop => {
            console.log(`${prop}: ${group[prop]}`);
            if (group[prop] && !hasExtensionData) {
              console.log(`Extension property value (direct) for group "${groupName}":`, group[prop]);
              hasExtensionData = true;
              // Attach extension value onto group object
              group.ouPath = group[prop];
            }
          });
        }
        
  // Also check extensions array
        if (group && group.extensions && group.extensions.length > 0 && !hasExtensionData) {
          for (const ext of group.extensions) {
            // Check extension property value - by canonical property name
            if (ext[fullExtensionPropertyName] !== undefined) {
              const extValue = ext[fullExtensionPropertyName];
              console.log(`Extension property value for group "${groupName}":`, extValue);
              hasExtensionData = true;
              // Attach extension value onto group object
              group.ouPath = extValue;
              break;
            } else if (extensionPropertyId && ext[extensionPropertyId] !== undefined) {
              const extValue = ext[extensionPropertyId];
              console.log(`Extension property value (ID form) for group "${groupName}":`, extValue);
              hasExtensionData = true;
              // Attach extension value onto group object
              group.ouPath = extValue;
              break;
            }
          }
        }
        
  // If extension info missing, attempt secondary retrieval
        if (group && group.id && !hasExtensionData) {
          console.log('Extension property info missing; fetching detailed group...');
          try {
            const detailedGroup = await this.client
              .api(`/groups/${group.id}`)
              .select(`id,displayName,description,${fullExtensionPropertyName}`)
              .expand('extensions')
              .get();
            
            console.log('Group detail API response:', detailedGroup);
            
            // Look for extension property as direct field
            const detailedDirectProps = Object.keys(detailedGroup).filter(key => key.startsWith('extension_'));
            if (detailedDirectProps.length > 0) {
              console.log('Direct properties of detailed group:', detailedDirectProps);
              detailedDirectProps.forEach(prop => {
                console.log(`${prop}: ${detailedGroup[prop]}`);
                if (detailedGroup[prop]) {
                  detailedGroup.ouPath = detailedGroup[prop];
                }
              });
            }
            
            return detailedGroup;
          } catch (detailError: any) {
            console.error('Error retrieving group details:', detailError);
            // Return original result on error
          }
        }
        
        return group;
      } else {
  console.log(`Group "${groupName}" not found`);
        return null;
      }
    } catch (error: any) {
      console.error('Error getting group by name:', error);
  console.error('Error details:', {
        message: error.message,
        code: error.code || error.errorCode,
        statusCode: error.statusCode,
        response: error.response
      });
      throw error;
    }
  }

  // Search for groups based on OU Path
  async getGroupsByOUPath(ouPath: string, extensionPropertyName: string): Promise<any[]> {
    try {
  // Acquire application ID
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
  console.log(`App ID used for OU Path search: ${appId}`);
      
  // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
  // Directly construct full extension property name
      let fullExtensionPropertyName = '';
      if (extensionPropertyName === 'ou_path') {
  // Use name directly for known extension property (ouPath already proper)
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_ouPath`;
      } else {
  // Normal case
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      }
  console.log('Directly constructed full extension property name:', fullExtensionPropertyName);
      
  // Retrieve extension property ID
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
      if (!extensionPropertyId) {
  throw new Error(`Extension property ID not found for ${extensionPropertyName}.`);
      }
      
  console.log(`Extension property ID: ${extensionPropertyId}, OU Path to search: ${ouPath}`);
      
  // Use eq operator for server-side filtering
      try {
  // Include isOU condition to narrow results to OU groups only
        const isOUPropertyName = `extension_${appIdWithoutDashes}_isOU`;
  console.log(`Attempting server-side filtering: ${fullExtensionPropertyName} eq '${ouPath}' and ${isOUPropertyName} eq 1`);
        
        const filterResponse = await this.client
          .api('/groups')
          .filter(`${fullExtensionPropertyName} eq '${ouPath}' and ${isOUPropertyName} eq 1`)
          .select(`id,displayName,description,${fullExtensionPropertyName},${isOUPropertyName}`)
          .expand('extensions')
          .get();
          
  console.log('Server-side filtering result:', filterResponse);
  console.log('Number of groups returned by server-side filtering:', filterResponse.value ? filterResponse.value.length : 0);
        
        if (filterResponse.value && filterResponse.value.length > 0) {
          // Add ouPath property to each result
          filterResponse.value.forEach((group: any) => {
            const ouPathValue = group[fullExtensionPropertyName];
            if (ouPathValue) {
              console.log(`Setting OU Path on group "${group.displayName}": ${ouPathValue}`);
              group.ouPath = ouPathValue;
            }
          });
          
          return filterResponse.value;
        }
        
  console.log('No results from server-side filtering. Performing client-side filtering.');
      } catch (filterError) {
  console.error('Server-side filtering error:', filterError);
  console.log('Falling back to client-side filtering.');
      }
      
  // If server-side filtering fails, fall back to client-side filtering
  // Retrieve all groups
      const isOUPropertyName = `extension_${appIdWithoutDashes}_isOU`;
      const response = await this.client
        .api('/groups')
        .select(`id,displayName,description,${fullExtensionPropertyName},${isOUPropertyName}`)
        .expand('extensions')
        .get();
        
  console.log('Number of groups retrieved:', response.value ? response.value.length : 0);
      
  // Filter from response
      if (response.value && response.value.length > 0) {
        const filtered = response.value.filter((group: any) => {
          // Check isOU condition (only value 1)
          const isOUValue = group[isOUPropertyName];
          if (!isOUValue || isOUValue !== 1) {
            return false;
          }
          
          // If present as direct property
          const directPropValue = group[fullExtensionPropertyName];
          if (directPropValue && directPropValue === ouPath) {
            console.log(`Found group via direct property: ${group.displayName}, path: ${directPropValue}`);
            group.ouPath = directPropValue; // set ouPath
            return true;
          }
          
          // Check extension properties
          if (group.extensions && group.extensions.length > 0) {
            for (const ext of group.extensions) {
              // Check isOU condition (when exists as extension property)
              const extIsOUValue = ext[isOUPropertyName] || ext[`extension_${appIdWithoutDashes}_isOU`];
              if (!extIsOUValue || extIsOUValue !== 1) {
                continue; // skip if isOU is not 1
              }
              
              // Check extension property value (property name derived from ID)
              if (extensionPropertyId && ext[extensionPropertyId] === ouPath) {
                console.log(`Found group via extension property: ${group.displayName}, path: ${ouPath}`);
                group.ouPath = ouPath; // set ouPath
                return true;
              }
              
              // Search by fully-qualified name
              if (ext[fullExtensionPropertyName] === ouPath) {
                console.log(`Found group via fully-qualified extension property: ${group.displayName}, path: ${ouPath}`);
                group.ouPath = ouPath; // set ouPath
                return true;
              }
            }
          }
          return false;
        });
  console.log('Number of groups after filtering:', filtered.length);
        return filtered;
      }
      
      return response.value || [];
    } catch (error) {
      console.error('Error getting groups by OU path:', error);
      throw error;
    }
  }
  
  // Retrieve all groups with isOU=1
  async getAllOUGroups(extensionPropertyName: string): Promise<any[]> {
    try {
  // Acquire application ID
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
  console.log(`App ID used for all OU groups search: ${appId}`);
      
  // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
  // Build full extension property names
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      const isOUExtensionName = `extension_${appIdWithoutDashes}_isOU`;
      
  console.log('ouPath extension property name:', fullExtensionPropertyName);
  console.log('isOU extension property name:', isOUExtensionName);
      
  // First attempt: server-side search for groups where isOU=1
      try {
  console.log(`Attempting server-side filtering: ${isOUExtensionName} eq 1`);
        
        const filterResponse = await this.client
          .api('/groups')
          .filter(`${isOUExtensionName} eq 1`)
          .select(`id,displayName,description,${fullExtensionPropertyName},${isOUExtensionName}`)
          .expand('extensions')
          .get();
        
  console.log('Server-side isOU=1 query result:', filterResponse);
  console.log('Number of isOU=1 groups:', filterResponse.value ? filterResponse.value.length : 0);
        
        if (filterResponse.value && filterResponse.value.length > 0) {
          // Add ouPath property to results
          filterResponse.value.forEach((group: any) => {
            const ouPathValue = group[fullExtensionPropertyName];
            if (ouPathValue) {
              console.log(`Setting OU Path on group "${group.displayName}": ${ouPathValue}`);
              group.ouPath = ouPathValue;
            }
          });
          
          return filterResponse.value;
        }
      } catch (filterError) {
  console.error('Server-side filtering error for isOU=1:', filterError);
      }
      
  // If server-side search fails, retrieve all groups and filter client-side
  console.log('Fetching all groups and filtering client-side for isOU=1 groups.');
  console.log('Specifically looking for group names starting with D_OU= and U_OU=');
      
      const response = await this.client
        .api('/groups')
        .select(`id,displayName,description,${fullExtensionPropertyName},${isOUExtensionName}`)
        .expand('extensions')
        .get();
      
  console.log('Number of groups retrieved:', response.value ? response.value.length : 0);
      
  // Filter groups where isOU=1
      if (response.value && response.value.length > 0) {
        const filtered = response.value.filter((group: any) => {
          // Check if exists as direct property
          if (group[isOUExtensionName] === 1) {
            const ouPathValue = group[fullExtensionPropertyName];
            if (ouPathValue) {
              console.log(`Group "${group.displayName}" has isOU=1 and OU Path: ${ouPathValue}`);
              group.ouPath = ouPathValue;
            } else {
              console.log(`Group "${group.displayName}" has isOU=1 but no OU Path`);
            }
            return true;
          }
          
          // Check extension properties
          if (group.extensions && group.extensions.length > 0) {
            for (const ext of group.extensions) {
              if (ext[isOUExtensionName] === 1) {
                const ouPathValue = ext[fullExtensionPropertyName] || group[fullExtensionPropertyName];
                if (ouPathValue) {
                  console.log(`Group "${group.displayName}" has isOU=1 via extension properties with OU Path: ${ouPathValue}`);
                  group.ouPath = ouPathValue;
                } else {
                  console.log(`Group "${group.displayName}" has isOU=1 in extension properties but no OU Path`);
                }
                return true;
              }
            }
          }
          
          // Also consider group names starting with D_OU= or U_OU=
          if (group.displayName && (group.displayName.startsWith('D_OU=') || group.displayName.startsWith('U_OU='))) {
            // Retrieve ouPath from extension property
            const ouPathValue = group[fullExtensionPropertyName];
            if (ouPathValue) {
              console.log(`Group name starts with D_OU= or U_OU=: "${group.displayName}", OU Path: ${ouPathValue}`);
              group.ouPath = ouPathValue;
              return true;
            } else {
              // Even without an extension property treat it as an OU group based on the group name
              console.log(`Group name starts with D_OU= or U_OU= and has no extension property; inferring ouPath from name`);
              
              // Determine type from group name (whether D_OU= or U_OU=)
              const isDeviceOU = group.displayName.startsWith('D_OU=');
              const prefix = isDeviceOU ? 'D_OU=' : 'U_OU=';
              const displayName = group.displayName.substring(prefix.length);
              
              // Set a temporary ouPath (leave TID empty since it's unknown)
              const tempOuPath = `TID=,${group.displayName}`;
              console.log(`Inferred OU Path: ${tempOuPath}`);
              group.ouPath = tempOuPath;
              return true;
            }
          }
          
          return false;
        });
        
  console.log('Number of groups after isOU=1 filtering:', filtered.length);
        return filtered;
      }
      
      return [];
    } catch (error) {
      console.error('Error getting all OU groups:', error);
      throw error;
    }
  }

  // Find groups starting with an OU Path
  async getChildGroups(parentOuPath: string, extensionPropertyName: string): Promise<any[]> {
    try {
  // Acquire application ID
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
  console.log(`App ID used for child group search: ${appId}`);
      
  // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
  // Directly build full extension property name (extension_<appIdWithoutDashes>_ouPath)
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
  console.log('Directly constructed full extension property name:', fullExtensionPropertyName);
      
  // Get extension property ID
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
      if (!extensionPropertyId) {
        throw new Error(`Extension property ID not found for ${extensionPropertyName}.`);
      }
      
  console.log(`Extension property ID: ${extensionPropertyId}, parent OU Path: ${parentOuPath}`);
      
  // Log extension property name info
  console.log('Extension property ID used in getChildGroups:', extensionPropertyId);
  console.log('Type of extension property ID:', typeof extensionPropertyId);
  console.log('Does extension property ID start with extension_:', extensionPropertyId.startsWith('extension_'));
  console.log('Does extension property ID contain a dash:', extensionPropertyId.includes('-'));
      
  // Parent OU Path (use as own path)
      const parentPath = parentOuPath;
  console.log('Parent OU Path:', parentPath);
      
  // For server-side filtering, search for groups directly under the parent OU path
      try {
  console.log(`Attempting server-side filtering: searching for direct child groups of parent OU='${parentPath}'`);
        
  // Build filter to get potential direct children of the current OU path.
  // Due to Graph API filter syntax limitations there is no pure "only direct children" filter.
  // We first retrieve entries whose path starts with the parent path then refine client-side.
  // eq operator gives only exact matches, so we use startswith to collect all candidates.
  console.log(`Using optimized Graph query: /groups?$filter=startswith(${fullExtensionPropertyName}, '${parentPath},D_OU=')`);
        
  // Build filter used for pattern matching
  // Use OR condition to match both device OU and user OU
        const deviceSearchPrefix = `${parentPath},D_OU=`;
        const userSearchPrefix = `${parentPath},U_OU=`;
        
  // Build filtering pattern - OR to search both
  const filterPattern = `startswith(${fullExtensionPropertyName}, '${deviceSearchPrefix}') or startswith(${fullExtensionPropertyName}, '${userSearchPrefix}')`;
  console.log('Filter pattern used:', filterPattern);

        const filterResponse = await this.client
          .api('/groups')
          .filter(filterPattern)
          .select(`id,displayName,description,${fullExtensionPropertyName}`)
          .expand('extensions')
          .get();        console.log('Server-side filtering result:', filterResponse);
        console.log('Number of groups returned by server-side filtering:', filterResponse.value ? filterResponse.value.length : 0);
        
        if (filterResponse.value && filterResponse.value.length > 0) {
          // Add ouPath property to results
          filterResponse.value.forEach((group: any) => {
            const ouPathValue = group[fullExtensionPropertyName];
            if (ouPathValue) {
              console.log(`Setting OU Path on group "${group.displayName}": ${ouPathValue}`);
              group.ouPath = ouPathValue;
            }
          });
          
          return filterResponse.value;
        }
        
  console.log('No results from server-side filtering. Executing client-side filtering.');
      } catch (filterError) {
        console.error('Server-side filtering error:', filterError);
        console.log('Falling back to client-side filtering.');
      }
      
  // If server-side filtering fails, fall back to client-side filtering
  console.log(`Client-side filtering: retrieving all groups...`);
      
      const response = await this.client
        .api('/groups')
        .select(`id,displayName,description,${fullExtensionPropertyName}`)
        .expand('extensions')
        .get();
        
  console.log('Number of groups retrieved:', response.value ? response.value.length : 0);
      
  // Filter response - find only groups directly under the parent OU Path
      if (response.value && response.value.length > 0) {
  // Build parent-level pattern
        const parentPathWithDOU = `${parentPath},D_OU=`;
  // Use regex to narrow results to only direct child groups.
  // Example: Direct children of "TID=xxx,D_OU=Root,D_OU=Sales" match pattern "TID=xxx,D_OU=Root,D_OU=Sales,D_OU=XXX".
  // Ensure no additional ",D_OU=" follows after XXX.
        const parentPathRegex = new RegExp(`^${parentPath.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')},D_OU=[^,]+$`);
        
  console.log(`Regex pattern used: ${parentPathRegex}`);
        
        const filtered = response.value.filter((group: any) => {
          // If present as direct property
          const directPropValue = group[fullExtensionPropertyName];
          if (directPropValue && directPropValue.startsWith(parentPathWithDOU) && 
              directPropValue !== parentPath && 
              parentPathRegex.test(directPropValue)) {
            console.log(`Found child group via direct property: ${group.displayName}, path: ${directPropValue}`);
            console.log(`Regex match: ${parentPathRegex.test(directPropValue)}`);
            group.ouPath = directPropValue; // set ouPath
            return true;
          }
          
              // Also check extension properties as backup
          if (group.extensions && group.extensions.length > 0) {
            for (const ext of group.extensions) {
              // Check extension property value (property name derived from ID)
              if (extensionPropertyId && ext[extensionPropertyId]) {
                const propValue = ext[extensionPropertyId];
                if (propValue && propValue.startsWith(parentPathWithDOU) && 
                    propValue !== parentPath && 
                    parentPathRegex.test(propValue)) {
                  console.log(`Found child group via extension property: ${group.displayName}, path: ${propValue}`);
                  console.log(`Regex match: ${parentPathRegex.test(propValue)}`);
                  group.ouPath = propValue; // set ouPath
                  return true;
                }
              }
              
              // Search by fully-qualified extension property name
              if (ext[fullExtensionPropertyName]) {
                const propValue = ext[fullExtensionPropertyName];
                if (propValue && propValue.startsWith(parentPathWithDOU) && 
                    propValue !== parentPath && 
                    parentPathRegex.test(propValue)) {
                  console.log(`Found child group via fully-qualified extension property: ${group.displayName}, path: ${propValue}`);
                  console.log(`Regex match: ${parentPathRegex.test(propValue)}`);
                  group.ouPath = propValue; // set ouPath
                  return true;
                }
              }
            }
          }
          return false;
        });
        
  console.log('Number of child groups after filtering:', filtered.length);
        return filtered;
      }
      
      return response.value || [];
    } catch (error) {
      console.error('Error getting child groups:', error);
      throw error;
    }
  }

  // Create a new OU group
  async createOUGroup(
    displayName: string, 
    parentOuPath: string, 
    tenantId: string, 
    extensionPropertyName: string, 
    entityType: 'device' | 'user' = 'device'
  ): Promise<any> {
    try {
      // Set prefix based on entity type
      const ouPrefix = entityType === 'device' ? 'D_OU' : 'U_OU';

      // Use parent's OU path and append new OU name
      const ouPathForStorage = `${parentOuPath},${ouPrefix}=${displayName}`;

      // Acquire extension property ID
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
      if (!extensionPropertyId) {
        throw new Error(`Extension property ID not found for ${extensionPropertyName}.`);
      }
      
  // Get the ID for the isOU extension property
      const appId = require('../config/authConfig').appConfig.clientId;
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      try {
  // Create the isOU extension property if it doesn't exist
        await this.createIsOUExtensionProperty(appId);
      } catch (isOUError) {
  console.error('Error occurred while processing isOU extension property:', isOUError);
      }
      
  // Construct fully-qualified extension property ID
      const ouPathExtensionId = extensionPropertyId || `extension_${appIdWithoutDashes}_ouPath`;
      const isOUExtensionId = `extension_${appIdWithoutDashes}_isOU`;
      
  console.log('Using extension property IDs:', {
        ouPathExtensionId,
        isOUExtensionId
      });
      
  // Parameters for creating dynamic membership group
      const group: any = {
        displayName: `${ouPrefix}=${displayName}`,
        description: `OU Path: ${ouPathForStorage} (${ouPrefix}=${displayName})`,
        mailEnabled: false,
  mailNickname: `${entityType}-ou-${displayName.toLowerCase().replace(/[^a-z0-9]/g, '')}`, // remove special characters
        securityEnabled: true,
        groupTypes: ['DynamicMembership'],
  // Rule matches on full path, but stored path is only the parent path
        membershipRule: entityType === 'device' 
          ? `device.${ouPathExtensionId} startsWith "${ouPathForStorage}"`
          : `user.${ouPathExtensionId} startsWith "${ouPathForStorage}"`,
        membershipRuleProcessingState: 'On',
      };
      
  // Set extension property values
      group[ouPathExtensionId] = ouPathForStorage;
      group[isOUExtensionId] = 1;
      
  console.log('Full payload for OU group to be created:', JSON.stringify(group, null, 2));
      
  // Create the group
      const createdGroup = await this.client.api('/groups').post(group);
      
      try {
  // Create corresponding Administrative Unit as well
  console.log('Creating corresponding Administrative Unit...');
        const adminUnitName = `AU_${displayName}`;
        
  // Create Administrative Unit (using same OU path condition)
        await this.createAdministrativeUnit(adminUnitName, ouPathForStorage);
  console.log('Successfully created Administrative Unit');
      } catch (auError) {
  console.error('Error occurred while creating Administrative Unit:', auError);
  // Even if Administrative Unit creation fails, consider group creation successful
      }
      
      return createdGroup;
    } catch (error) {
      console.error('Error creating OU group:', error);
      throw error;
    }
  }

  // Delete an OU group
  async deleteOUGroup(groupId: string): Promise<void> {
    try {
      await this.client.api(`/groups/${groupId}`).delete();
    } catch (error) {
      console.error('Error deleting OU group:', error);
      throw error;
    }
  }

  // Retrieve tenant info
  async getTenantInfo(): Promise<string> {
    try {
  console.log('Starting tenant info retrieval...');
      
  // Test to detect potential CORS issues
      try {
  console.log('CORS check: calling Graph API directly via fetch...');
        const testResponse = await fetch('https://graph.microsoft.com/v1.0/me', {
          method: 'GET',
          headers: { 'Content-Type': 'application/json' }
        });
  console.log('CORS test result:', testResponse.status, testResponse.statusText);
      } catch (corsError) {
  console.error('CORS test error:', corsError);
      }
      
  // First call /me endpoint to validate auth
      try {
  console.log('Testing /me endpoint call...');
        const meResponse = await this.client
          .api('/me')
          .select('displayName,userPrincipalName')
          .get();
          
  console.log('/me response:', meResponse);
  console.log('User principal name:', meResponse.userPrincipalName);
  console.log('Display name:', meResponse.displayName);
      } catch (meError) {
  console.error('/me call error:', meError);
  console.log('Basic Graph API call failed. Authentication may have an issue.');
        
        try {
          // Alternative approach: call directly using fetch API
          console.log('Alternative: calling /me via fetch API...');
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
              console.log('Fetch API /me response:', data);
            } else {
              console.error('Fetch API /me error:', response.status, response.statusText);
            }
          }
        } catch (fetchError) {
          console.error('Fetch API invocation error:', fetchError);
        }
      }
      
  // Get tenant ID from config file
      const configTenantId = require('../config/authConfig').appConfig.tenantId;
      
  // Attempt to retrieve info via Graph API
      try {
  console.log('Calling /organization...');
        const response = await this.client
          .api('/organization')
          .select('id,displayName')
          .get();
        
  console.log('organization API response:', response);
        
        if (response && response.value && response.value.length > 0) {
          const tenantId = response.value[0].id;
          console.log('Tenant ID obtained:', tenantId);
          return tenantId;
        } else {
          console.log('Could not retrieve organization info: response empty');
        }
      } catch (orgError) {
  console.error('Organization API error:', orgError);
        
  // Try alternative approach
        try {
          console.log('Alternative: calling /organization via fetch API...');
          const token = this.getTokenFromClient();
          if (token) {
            const backupResponse = await GraphService.fetchWithToken(
              'https://graph.microsoft.com/v1.0/organization?$select=id,displayName', 
              token
            );
            
            if (backupResponse && backupResponse.value && backupResponse.value.length > 0) {
              const tenantId = backupResponse.value[0].id;
              console.log('Tenant ID obtained via fetch API:', tenantId);
              return tenantId;
            }
          }
        } catch (backupError) {
          console.error('Backup call error:', backupError);
        }
      }
      
  // If both methods fail, fallback to config file tenant ID
  console.log('Using tenant ID from appConfig:', configTenantId);
      return configTenantId;
    } catch (error: any) {
      console.error('Error getting tenant info:', error);
  console.error('Error details:', {
        name: error.name,
        message: error.message,
        code: error.code,
        statusCode: error.statusCode,
        stack: error.stack
      });
      
      const configTenantId = require('../config/authConfig').appConfig.tenantId;
  console.log('Using tenant ID from appConfig (due to error):', configTenantId);
      return configTenantId;
    }
  }
  
  // Retrieve token from client (private helper)
  private getTokenFromClient(): string | null {
    try {
  // @ts-ignore - accessing private property of client
      const authProvider = this.client && this.client._options && this.client._options.authProvider;
      if (authProvider && typeof authProvider === 'function') {
        let token: string | null = null;
  // Invoke authProvider to get token
        authProvider((err: any, accessToken: string) => {
          if (!err && accessToken) {
            token = accessToken;
          }
        });
        return token;
      }
    } catch (e) {
  console.error('Token acquisition error:', e);
    }
    return null;
  }

  // Retrieve application info
  async getApplicationId(): Promise<string> {
    try {
  // Get list of applications to locate current application
      const response = await this.client
        .api('/applications')
        .select('appId,displayName')
        .get();
      
  // Note: In real operations, you should already know the application ID
  // or have a reliable way to identify the correct application entry.
      return response.value[0].appId;
    } catch (error) {
      console.error('Error getting application id:', error);
      throw error;
    }
  }
  
  // Retrieve devices belonging to a specific OU path
  async getDevicesByOUPath(ouPath: string, extensionPropertyName: string): Promise<any[]> {
    try {
  console.log(`Retrieving devices belonging to OUPath ${ouPath} ...`);
      
  // Get application (client) ID
      const appId = require('../config/authConfig').appConfig.clientId;
      
  // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
  // Build fully-qualified extension property name directly
      let fullExtensionPropertyName = '';
      if (extensionPropertyName === 'ou_path') {
  // Known extension property name: use canonical ouPath form
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_ouPath`;
      } else {
  // Default case
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      }
  console.log('Fully-qualified extension property name for device search:', fullExtensionPropertyName);
      
  // Obtain extension property ID
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
      
  // Attempt server-side filtering
      try {
  console.log(`Attempting server-side device filtering: ${fullExtensionPropertyName} eq '${ouPath}'`);
        
        const filterResponse = await this.client
          .api('/devices')
          .filter(`${fullExtensionPropertyName} eq '${ouPath}'`)
          .select(`id,displayName,deviceId,operatingSystem,operatingSystemVersion,model,manufacturer,enrolledDateTime,lastSyncDateTime,${fullExtensionPropertyName}`)
          .expand('extensions')
          .get();
          
  console.log('Device filtering result:', filterResponse);
  console.log('Number of devices retrieved:', filterResponse.value ? filterResponse.value.length : 0);
        
        if (filterResponse.value && filterResponse.value.length > 0) {
          // Add ouPath property to results if present
          filterResponse.value.forEach((device: any) => {
            const ouPathValue = device[fullExtensionPropertyName];
            if (ouPathValue) {
              device.ouPath = ouPathValue;
            }
          });
          
          return filterResponse.value;
        }
      } catch (filterError) {
  console.error('Server-side device filtering error:', filterError);
  console.log('Falling back to client-side filtering.');
      }
      
  // If server-side filtering failed, fall back to client-side filtering
  console.log('Fetching all devices and filtering client-side.');
      
      const allDevices = await this.getAllDevices(extensionPropertyName);
      
  // Filter for exact match
      return allDevices.filter((device: any) => device.ouPath === ouPath);
    } catch (error) {
      console.error('Error getting devices by OU Path:', error);
      return [];
    }
  }
  
  // Retrieve all devices
  async getAllDevices(extensionPropertyName: string): Promise<any[]> {
    try {
  console.log('Retrieving all devices...');
      
  // Obtain application ID
      const appId = require('../config/authConfig').appConfig.clientId;
      
  // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
  // Build full extension property name directly
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
  console.log('Fully-qualified extension property name for device search:', fullExtensionPropertyName);
      
      const response = await this.client
        .api('/devices')
        .select(`id,displayName,deviceId,operatingSystem,operatingSystemVersion,model,manufacturer,enrolledDateTime,lastSyncDateTime,${fullExtensionPropertyName}`)
        .expand('extensions')
        .get();
      
  console.log(`Total devices retrieved: ${response.value.length}`);
      
  // Add ouPath property to each device
      response.value.forEach((device: any) => {
  // Apply extension property value directly if present
        if (device[fullExtensionPropertyName]) {
          device.ouPath = device[fullExtensionPropertyName];
        }
  // Walk extensions collection to locate the property
        else if (device.extensions && device.extensions.length > 0) {
          for (const ext of device.extensions) {
            if (ext[fullExtensionPropertyName] !== undefined) {
              device.ouPath = ext[fullExtensionPropertyName];
              break;
            }
          }
        }
        
  // If ouPath was not set, assign empty string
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
  
  // Retrieve unmanaged devices (devices not belonging to any OUPath)
  async getUnmanagedDevices(allOUPaths: string[], extensionPropertyName: string): Promise<any[]> {
    try {
  console.log('Retrieving unmanaged devices...');
      
  // Retrieve all devices
      const allDevices = await this.getAllDevices(extensionPropertyName);
      
  // Filter devices whose OUPath is empty or not in the known list
      const unmanagedDevices = allDevices.filter(device => {
  // If OUPath missing or empty, treat as unmanaged
        if (!device.ouPath || device.ouPath === '') {
          return true;
        }
        
  // Check whether device.ouPath exactly matches any known OUPath
        return !allOUPaths.some(ouPath => device.ouPath === ouPath);
      });
      
  console.log(`Unmanaged devices count: ${unmanagedDevices.length}`);
      return unmanagedDevices;
    } catch (error) {
      console.error('Error getting unmanaged devices:', error);
      return [];
    }
  }

  // Update a device's OUPath
  async updateDeviceOUPath(deviceId: string, ouPath: string, extensionPropertyName: string): Promise<any> {
    try {
  console.log(`Updating device ${deviceId} OU Path to ${ouPath} ...`);
      
  // Obtain application ID
      const appId = require('../config/authConfig').appConfig.clientId;
      
  // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
  // Build fully-qualified extension property name directly
      let fullExtensionPropertyName = '';
      if (extensionPropertyName === 'ou_path') {
  // Known extension property name: use canonical ouPath form
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_ouPath`;
      } else {
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      }
  console.log('Fully-qualified extension property name for device update:', fullExtensionPropertyName);

  // Build update payload
      const payload = {
        [fullExtensionPropertyName]: ouPath
      };
      
  console.log('Device update payload:', payload);

  // Perform device update
      const response = await this.client
        .api(`/devices/${deviceId}`)
        .update(payload);
        
  console.log('Device update response:', response);
      
  // Retrieve updated device information
      const updatedDevice = await this.client
        .api(`/devices/${deviceId}`)
        .select(`id,displayName,deviceId,operatingSystem,operatingSystemVersion,model,manufacturer,enrolledDateTime,lastSyncDateTime,${fullExtensionPropertyName}`)
        .get();
        
  console.log('Updated device information:', updatedDevice);
      
  // Add ouPath property
      if (updatedDevice[fullExtensionPropertyName]) {
        updatedDevice.ouPath = updatedDevice[fullExtensionPropertyName];
      } else {
  updatedDevice.ouPath = ouPath; // If not returned by API, use provided value
      }
      
      return updatedDevice;
    } catch (error) {
      console.error('Error updating device OU Path:', error);
      throw error;
    }
  }
  
  // Remove the device's OUPath (return to UnManaged state)
  async removeDeviceOUPath(deviceId: string, extensionPropertyName: string): Promise<any> {
    try {
  console.log(`Removing OU Path from device ${deviceId} ...`);
      
  // Obtain application ID
      const appId = require('../config/authConfig').appConfig.clientId;
      
  // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
  // Build fully-qualified extension property name directly
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
  console.log('Fully-qualified extension property name for device update:', fullExtensionPropertyName);

  // Build payload for update (set null to remove the value)
      const payload = {
        [fullExtensionPropertyName]: null
      };
      
  console.log('Device update payload (OU Path removal):', payload);

  // Update the device
      const response = await this.client
        .api(`/devices/${deviceId}`)
        .update(payload);
        
  console.log('Device update response:', response);
      
  // Retrieve updated device information
      const updatedDevice = await this.client
        .api(`/devices/${deviceId}`)
        .select(`id,displayName,deviceId,operatingSystem,operatingSystemVersion,model,manufacturer,enrolledDateTime,lastSyncDateTime,${fullExtensionPropertyName}`)
        .get();
        
  console.log('Updated device information:', updatedDevice);
      
  // Set ouPath property to empty
      updatedDevice.ouPath = '';
      
      return updatedDevice;
    } catch (error) {
      console.error('Error removing device OU Path:', error);
      throw error;
    }
  }
  
  // Retrieve list of Intune device configuration policies
  async getDeviceConfigurations(pageSize: number = 50, skipToken: string = ''): Promise<{ configurations: any[], nextLink: string | null }> {
    try {
  console.log('Retrieving Intune device configuration list...');
      
  // Prepare client for API request
      let request = this.client
        .api('/deviceManagement/deviceConfigurations')
        .select('id,displayName,description,createdDateTime,lastModifiedDateTime')
        .top(pageSize);
      
  // If a skip token (next page) exists, append it
      if (skipToken) {
        request = request.skipToken(skipToken);
      }
      
  // Execute the request
      const response = await request.get();
      
  console.log(`Retrieved ${response.value.length} device configurations`);
  console.log(`nextLink: ${response["@odata.nextLink"] ? 'present' : 'none'}`);
      
      return {
        configurations: response.value || [],
        nextLink: response["@odata.nextLink"] || null
      };
    } catch (error) {
      console.error('Error getting device configurations:', error);
      throw error;
    }
  }
  
  // Retrieve device configurations and assignment info in one call using $expand (with paging)
  async getDeviceConfigurationsWithAssignments(pageSize: number = 50, skipToken: string = ''): Promise<{ configurations: any[], nextLink: string | null }> {
    try {
  console.log('Retrieving Intune device configuration list including assignment info...');
      
  // Prepare client for API request
      let request = this.client
        .api('/deviceManagement/deviceConfigurations')
        .select('id,displayName,description,createdDateTime,lastModifiedDateTime')
        .expand('assignments')
        .top(pageSize);
      
  // If a skip token (next page) exists, append it
      if (skipToken) {
        request = request.skipToken(skipToken);
      }
      
  // Execute the request
      const response = await request.get();
      
  console.log(`Retrieved ${response.value.length} device configurations (with assignment info)`);
  console.log(`nextLink: ${response["@odata.nextLink"] ? 'present' : 'none'}`);
      
      return {
        configurations: response.value || [],
        nextLink: response["@odata.nextLink"] || null
      };
    } catch (error) {
      console.error('Error getting device configurations with assignments:', error);
      throw error;
    }
  }
  
  // Assign an Intune device configuration to a group
  async assignDeviceConfigurationToGroup(configId: string, groupId: string): Promise<any> {
    try {
      console.log(`Assigning device configuration ${configId} to group ${groupId} ...`);

      // Payload for creating the assignment
      const payload = {
        deviceConfigurationId: configId,
        target: {
          '@odata.type': '#microsoft.graph.groupAssignmentTarget',
          groupId: groupId
        }
      };

      console.log('Assignment creation payload:', payload);

      // Create the device configuration assignment
      const response = await this.client
        .api(`/deviceManagement/deviceConfigurations/${configId}/assignments`)
        .post(payload);
      
  console.log('Assignment creation result:', response);
      
      return response;
    } catch (error) {
      console.error('Error assigning device configuration to group:', error);
      throw error;
    }
  }
  
  // Get list of Intune device configurations assigned to a group
  async getAssignedDeviceConfigurations(groupId: string): Promise<any[]> {
    try {
      console.log(`Retrieving Intune device configurations assigned to group ${groupId} ...`);

      // Get all device configurations (for backward compatibility with old method)
      const configResult = await this.getDeviceConfigurations();
      const allConfigurations = configResult.configurations;
      const assignedConfigurations: any[] = [];

      // For each configuration, check its assignments
      for (const config of allConfigurations) {
        console.log(`Checking assignments for device configuration ${config.id} ...`);
        
        const response = await this.client
          .api(`/deviceManagement/deviceConfigurations/${config.id}/assignments`)
          .get();
        
  // Look for assignments to this group
        const groupAssignment = response.value.find((assignment: any) => 
          assignment.target && 
          assignment.target['@odata.type'] === '#microsoft.graph.groupAssignmentTarget' && 
          assignment.target.groupId === groupId
        );
        
        if (groupAssignment) {
          console.log(`Device configuration ${config.id} is assigned to group ${groupId}`);
          assignedConfigurations.push({
            ...config,
            assignmentId: groupAssignment.id
          });
        }
      }
      
  console.log(`Device configurations assigned to group ${groupId}: ${assignedConfigurations.length}`);
      return assignedConfigurations;
    } catch (error) {
      console.error('Error getting assigned device configurations:', error);
      throw error;
    }
  }
  
  // Retrieve device configurations assigned to a group efficiently using $expand
  async getAssignedDeviceConfigurationsWithExpand(groupId: string, pageSize: number = 50, skipToken: string = ''): Promise<any[]> {
    try {
  console.log(`Using $expand to efficiently retrieve Intune device configurations assigned to group ${groupId} ...`);
      
  // Retrieve all device configurations including assignment info in one request
      let allConfigurations: any[] = [];
      let nextLink: string | null = skipToken;
      
      do {
        const result: { configurations: any[], nextLink: string | null } = await this.getDeviceConfigurationsWithAssignments(pageSize, nextLink || '');
        allConfigurations = [...allConfigurations, ...result.configurations];
        nextLink = result.nextLink;
        
  // Continue processing after accumulating a certain amount of data (limits memory usage)
        if (allConfigurations.length > 200) break; 
        
      } while (nextLink);
      
  console.log(`Total device configurations retrieved: ${allConfigurations.length}`);

  // Filter configurations assigned to the group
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
          // Find the assignment ID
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
      
  console.log(`Device configurations assigned to group ${groupId}: ${assignedConfigurations.length}`);
      return assignedConfigurations;
    } catch (error) {
      console.error('Error getting assigned device configurations with expand:', error);
      return [];
    }
  }
  
  // Remove an Intune device configuration assignment from a group
  async removeDeviceConfigurationFromGroup(configId: string, assignmentId: string): Promise<void> {
    try {
  console.log(`Removing assignment ${assignmentId} of device configuration ${configId} ...`);
      
  // Delete the assignment
      await this.client
        .api(`/deviceManagement/deviceConfigurations/${configId}/assignments/${assignmentId}`)
        .delete();
      
  console.log('Successfully removed the device configuration assignment');
    } catch (error) {
      console.error('Error removing device configuration assignment:', error);
      throw error;
    }
  }
  
  // Get Intune device configurations inherited from parent OU groups
  async getInheritedDeviceConfigurations(groupId: string, ouPath: string): Promise<{ configurations: any[], sourceGroups: {[configId: string]: string} }> {
    try {
  console.log(`Retrieving Intune device configurations inherited by group ${groupId} ...`);
  console.log(`Provided OU path: "${ouPath}"`);

  // Log the extension property name used in the actual API (for debugging)
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
  console.log(`App ID used to retrieve inherited policies: ${appId}`);
      
  // Log the correctly formatted extension property name (for debugging)
      const appIdWithoutDashes = appId.replace(/-/g, '');
      const fullPropertyName = `extension_${appIdWithoutDashes}_ouPath`;
  console.log(`Debug: full extension property name potentially used for inheritance: ${fullPropertyName}`);
      
  // Variables to store results
      const inheritedConfigurations: any[] = [];
      const sourceGroups: {[configId: string]: string} = {};
      
      // Return early if OU path is empty or null
      if (!ouPath) {
        console.warn('OU path is empty; no inherited policies');
        return {
          configurations: [],
          sourceGroups: {}
        };
      }
      
      // Derive parent group paths from ouPath
      // Example: 'TID=xxx,D_OU=OrgRoot,D_OU=Sales,D_OU=EMEA' => ['TID=xxx', 'TID=xxx,D_OU=OrgRoot', 'TID=xxx,D_OU=OrgRoot,D_OU=Sales']
      const parts = ouPath.split(',');
      const parentOUPaths: string[] = [];
      
      // Build parent OU paths (excluding current level)
      let currentPath = '';
      for (let i = 0; i < parts.length - 1; i++) {
        currentPath = currentPath ? `${currentPath},${parts[i]}` : parts[i];
        parentOUPaths.push(currentPath);
      }
      
      console.log(`Retrieved parent OU paths: ${JSON.stringify(parentOUPaths)}`);
      
      // Return early if there are no parent OU paths
      if (parentOUPaths.length === 0) {
        console.log('No parent OU paths exist; no inherited policies');
        return {
          configurations: [],
          sourceGroups: {}
        };
      }
      
      // For each parent OU path, get the corresponding group
      for (const parentPath of parentOUPaths) {
        try {
          // Search for group matching the OU path
          console.log(`Searching group for parent OU path ${parentPath} ...`);
          // Explicitly specify ouPath property (correct format)
          const groups = await this.getGroupsByOUPath(parentPath, 'ouPath');
          
          // Use results directly (already called with correct property name)
          let effectiveGroups = groups;
          
          console.log(`Search results for parent OU path ${parentPath}: ${effectiveGroups ? effectiveGroups.length : 0} groups found`);
          
          if (effectiveGroups && effectiveGroups.length > 0) {
            const parentGroup = effectiveGroups[0]; // Use the first matching group
            console.log(`Detected parent group: ${parentGroup.displayName} (ID: ${parentGroup.id})`);
            
            // Retrieve Intune policies assigned to this group
            console.log(`Retrieving Intune policies for parent group ${parentGroup.displayName} ...`);
            const groupConfigurations = await this.getAssignedDeviceConfigurationsWithExpand(parentGroup.id);
            console.log(`Inherited ${groupConfigurations.length} policies from parent group ${parentGroup.displayName}`);
            
            // Record inherited policies and source group
            for (const config of groupConfigurations) {
              inheritedConfigurations.push(config);
              sourceGroups[config.id] = parentGroup.displayName;
            }
          } else {
            console.log(`No group found for parent OU path ${parentPath}`);
          }
        } catch (groupError) {
          console.error(`Error while retrieving parent group (${parentPath}):`, groupError);
        }
      }
      
      return {
        configurations: inheritedConfigurations,
        sourceGroups
      };
    } catch (error) {
      console.error('Error retrieving inherited device configurations:', error);
      return {
        configurations: [],
        sourceGroups: {}
      };
    }
  }
  
  // Get paginated devices (all devices)
  async getPaginatedDevices(extensionPropertyName: string, pageSize: number = 10, skipToken: string = ''): Promise<{ devices: any[], nextLink: string | null }> {
    try {
      console.log(`Retrieving devices with paging... (pageSize: ${pageSize}, skipToken: ${skipToken || 'none'})`);
      
      // Get application ID
      const appId = require('../config/authConfig').appConfig.clientId;
      
      // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // Build full extension property name directly
      let fullExtensionPropertyName = '';
      if (extensionPropertyName === 'ou_path') {
        // Known extension property name - ouPath in correct form
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_ouPath`;
      } else {
        fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      }
      
      // Prepare client request
      let request = this.client
        .api('/devices')
        .select(`id,displayName,deviceId,operatingSystem,operatingSystemVersion,model,manufacturer,enrolledDateTime,lastSyncDateTime,${fullExtensionPropertyName}`)
        .expand('extensions')
        .top(pageSize);
      
      // Add skip token if present
      if (skipToken) {
        request = request.skipToken(skipToken);
      }
      
      // Execute request
      const response = await request.get();
      
      console.log(`Devices retrieved: ${response.value ? response.value.length : 0}`);
      
      // Add ouPath property to each device
      if (response.value) {
        response.value.forEach((device: any) => {
          // Set extension property value directly
          if (device[fullExtensionPropertyName]) {
            device.ouPath = device[fullExtensionPropertyName];
          }
          // Iterate extensions to set value
          else if (device.extensions && device.extensions.length > 0) {
            for (const ext of device.extensions) {
              if (ext[fullExtensionPropertyName] !== undefined) {
                device.ouPath = ext[fullExtensionPropertyName];
                break;
              }
            }
          }
          
          // If ouPath not set, assign empty string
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
  
  // Search devices with paging
  async searchDevices(searchTerm: string, extensionPropertyName: string, pageSize: number = 10, skipToken: string = ''): Promise<{ devices: any[], nextLink: string | null }> {
    try {
      console.log(`Searching devices with paging... (term: ${searchTerm}, pageSize: ${pageSize}, skipToken: ${skipToken || 'none'})`);
      
      // Get application ID
      const appId = require('../config/authConfig').appConfig.clientId;
      
      // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // Build full extension property name directly
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      
      // Prepare API request (filter by startswith on displayName)
      let request = this.client
        .api('/devices')
        .filter(`startswith(displayName, '${searchTerm}')`)
        .select(`id,displayName,deviceId,operatingSystem,operatingSystemVersion,model,manufacturer,enrolledDateTime,lastSyncDateTime,${fullExtensionPropertyName}`)
        .expand('extensions')
        .top(pageSize);
      
      // Add skip token if present
      if (skipToken) {
        request = request.skipToken(skipToken);
      }
      
    // Execute request
      const response = await request.get();
      
    console.log(`Devices returned by search: ${response.value ? response.value.length : 0}`);
      
    // Add ouPath to each device
      if (response.value) {
        response.value.forEach((device: any) => {
      // Set extension property value directly
          if (device[fullExtensionPropertyName]) {
            device.ouPath = device[fullExtensionPropertyName];
          }
      // Iterate extensions to set value
          else if (device.extensions && device.extensions.length > 0) {
            for (const ext of device.extensions) {
              if (ext[fullExtensionPropertyName] !== undefined) {
                device.ouPath = ext[fullExtensionPropertyName];
                break;
              }
            }
          }
          
      // If ouPath not set, use empty string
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

  // Retrieve device info for multiple device IDs
  async getDevicesByIds(deviceIds: string[]): Promise<IDevice[]> {
    try {
      console.log(`Retrieving ${deviceIds.length} devices by ID ...`);
      
      if (!deviceIds.length) return [];
      
      const devices: IDevice[] = [];
      
      // Retrieve in chunks of 20 (Graph limitation)
      for (let i = 0; i < deviceIds.length; i += 20) {
        const batchIds = deviceIds.slice(i, i + 20);
        
        // Use in operator in $filter query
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
      console.error('Error retrieving devices by IDs:', error);
      throw error;
    }
  }

  // Batch update OU path for multiple devices (JSON batching API)
  async batchUpdateDevicesOUPath(deviceIds: string[], ouPath: string, extensionPropertyName: string): Promise<{ success: boolean, failedDevices?: string[], error?: string }> {
    try {
      console.log(`Batch updating OU path to ${ouPath} for ${deviceIds.length} devices ...`);
      
      if (deviceIds.length > 20) {
        return {
          success: false,
          error: `Maximum 20 devices can be processed at once. ${deviceIds.length} specified.`
        };
      }
      
      if (deviceIds.length === 0) {
        return {
          success: true
        };
      }
      
      // Get application ID and remove dashes
      const appId = require('../config/authConfig').appConfig.clientId;
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // Build batch requests
      const batchRequests = deviceIds.map((deviceId, index) => {
        // Device update request body
        const updateBody: any = {};
        
        // Build full extension property name (same as single update)
        let fullExtensionPropertyName = '';
        if (extensionPropertyName === 'ou_path') {
          // Known property name - use directly
          fullExtensionPropertyName = `extension_${appIdWithoutDashes}_ouPath`;
        } else {
          fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
        }
        updateBody[fullExtensionPropertyName] = ouPath;
        
        console.log(`Device ${deviceId} update request:`, { 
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
      
      // Send batch request
      const batchResponse = await this.client
        .api('/$batch')
        .post({
          requests: batchRequests
        });
      
      console.log('Batch update response:', batchResponse);
      
      // Collect failed requests
      const failedDevices: string[] = [];
      
      if (batchResponse && batchResponse.responses) {
        for (const response of batchResponse.responses) {
          // Treat non-2xx status as failure
          if (response.status < 200 || response.status >= 300) {
            // Derive device ID from index (IDs start at 1)
            const index = parseInt(response.id) - 1;
            if (index >= 0 && index < deviceIds.length) {
              failedDevices.push(deviceIds[index]);
            }
            console.error(`Device update error (ID: ${response.id})`, response.body);
          }
        }
      }
      
      return {
        success: failedDevices.length === 0,
        failedDevices: failedDevices.length > 0 ? failedDevices : undefined
      };
    } catch (error) {
      console.error('Device batch update error:', error);
      return {
        success: false,
        error: `Error occurred during batch device update: ${error instanceof Error ? error.message : String(error)}`
      };
    }
  }
  
  // Administrative Unit related methods
  async createAdministrativeUnit(displayName: string, ouPath: string): Promise<any> {
    try {
      console.log(`Creating Administrative Unit: ${displayName}, path: ${ouPath}`);
      console.log(`API URL: /directory/administrativeUnits - recommended path per docs`);
      
      // Get application ID
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // Build full extension property name for OU lookup
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_ouPath`;
      
      // Build dynamic membership rule (same as OU group condition)
      const membershipRule = `(device.${fullExtensionPropertyName} -eq "${ouPath}")`;
      
      try {
        // Create/verify auId extension property (optional)
        const extensionProperty = await this.createAuIdExtensionProperty(appId);
        console.log('auId extension property obtained for AU creation:', extensionProperty);
        
        // Build full auId property name
        let fullAuIdPropertyName = `extension_${appIdWithoutDashes}_auId`;
        
        // If returned id already starts with extension_, use it directly
        if (extensionProperty && extensionProperty.id && extensionProperty.id.startsWith('extension_')) {
          fullAuIdPropertyName = extensionProperty.id;
          console.log(`Using full ID returned from extension property: ${fullAuIdPropertyName}`);
        }
        
        // Generate unique auId (OU Path + timestamp)
        const auId = `${ouPath.replace(/[^a-zA-Z0-9]/g, '_')}_${Date.now()}`;
        
        // Property object to set auId
        const additionalProperties: any = {};
        additionalProperties[fullAuIdPropertyName] = auId;
        
        // Create administrative unit (with extension attribute)
        const adminUnit = await this.client.api('/directory/administrativeUnits').post({
          displayName: displayName,
          description: `Administrative Unit for OU: ${ouPath}`,
          visibility: "Public",
          membershipType: "Dynamic",
          membershipRuleProcessingState: "On",
          membershipRule: membershipRule,
          ...additionalProperties
        });
        
        console.log('Administrative Unit creation succeeded (with extension):', adminUnit);
        console.log('Administrative Unit ID:', adminUnit.id);
        console.log('Administrative Unit auId:', auId);
        return adminUnit;
      } catch (extPropError) {
        // If extension property fails, retry without it
        console.warn('Failed to create AU with extension property. Retrying without extension:', extPropError);
        
        // Create administrative unit (without extension attribute)
        const adminUnitBasic = await this.client.api('/directory/administrativeUnits').post({
          displayName: displayName,
          description: `Administrative Unit for OU: ${ouPath}`,
          visibility: "Public",
          membershipType: "Dynamic",
          membershipRuleProcessingState: "On",
          membershipRule: membershipRule
        });
        
        console.log('Administrative Unit creation succeeded (basic):', adminUnitBasic);
        console.log('Administrative Unit ID:', adminUnitBasic.id);
        return adminUnitBasic;
      }
    } catch (error: any) {
      console.error('Administrative Unit creation error:', error);
      
      // Current timestamp (fallback use)
      const timestamp = new Date().toISOString();
      
      // Log detailed error info
      if (error.response) {
        console.error('Error response details:', {
          status: error.response.status,
          statusText: error.response.statusText,
          headers: error.response.headers,
          data: error.response.data
        });
        
        // Parse nested error data if present
        if (error.response.data) {
          try {
            const errorData = typeof error.response.data === 'string' 
              ? JSON.parse(error.response.data) 
              : error.response.data;
            
            console.error('Detailed error data:', errorData);
            
            if (errorData.error && errorData.error.message) {
              console.error('Error message:', errorData.error.message);
              
              // If caused by extension/property issue, retry without extension property
              if (errorData.error.message.includes('extension') || 
                  errorData.error.message.includes('property')) {
                console.log('Detected extension property related error. Retrying without extension property...');
                
                // Re-fetch application ID
                const fallbackAppConfig = require('../config/authConfig').appConfig;
                const fallbackAppId = fallbackAppConfig.clientId;
                const fallbackAppIdWithoutDashes = fallbackAppId.replace(/-/g, '');
                
                // Rebuild full extension property name
                const fallbackFullExtensionPropertyName = `extension_${fallbackAppIdWithoutDashes}_ouPath`;
                // Rebuild dynamic membership rule
                const fallbackMembershipRule = `(device.${fallbackFullExtensionPropertyName} -eq "${ouPath}")`;
                
                // Create administrative unit (without extension properties)
                const adminUnitFallback = await this.client.api('/directory/administrativeUnits').post({
                  displayName: displayName,
                  description: `Administrative Unit for OU: ${ouPath}`,
                  visibility: "Public",
                  membershipType: "Dynamic",
                  membershipRuleProcessingState: "On",
                  membershipRule: fallbackMembershipRule
                });
                
                console.log('Administrative Unit creation succeeded (fallback):', adminUnitFallback);
                console.log('Administrative Unit ID:', adminUnitFallback.id);
                return adminUnitFallback;
              }
            }
          } catch (e) {
            console.error('Failed to parse error data:', e);
          }
        }
      }
      throw error;
    }
  }
  
  async getAdministrativeUnitByOUPath(ouPath: string): Promise<any | null> {
    try {
      console.log(`Searching Administrative Unit for OU path: ${ouPath}`);
      
      // Get application ID
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // Build full auId extension property name
      const fullAuIdPropertyName = `extension_${appIdWithoutDashes}_auId`;
      
      try {
        // First attempt search via description field (safer)
        console.log(`Searching via description field ...`);
        const response = await this.client
          .api('/directory/administrativeUnits')
          .select('id,displayName,description')
          .get();
        
        if (response.value && response.value.length > 0) {
          // Find matching OU in description
          const matchingAU = response.value.find((au: any) => {
            return au.description && 
              (au.description.includes(`OU: ${ouPath}`) || 
               au.description.includes(`for OU: ${ouPath}`));
          });
          
          if (matchingAU) {
            console.log(`Administrative Unit found via description: ${matchingAU.displayName}`);
            return matchingAU;
          }
          
          // Name-based fallback search
          const nameBasedMatch = response.value.find((au: any) => 
            au.displayName && au.displayName.includes(ouPath.split('/').pop() || '')
          );
          
          if (nameBasedMatch) {
            console.log(`Administrative Unit found via name match: ${nameBasedMatch.displayName}`);
            return nameBasedMatch;
          }
        }
      } catch (descError) {
        console.warn('Error during description field search; continuing:', descError);
      }
      
      // Next, attempt search via auId extension property
      try {
        console.log(`Attempting search using auId extension property...`);
        
        // Ensure extension property exists
        const extensionProp = await this.createAuIdExtensionProperty(appId);
        if (extensionProp) {
          console.log('Confirmed auId extension property:', extensionProp);
          
          const auIdResponse = await this.client
            .api('/directory/administrativeUnits')
            .get();
          
          if (auIdResponse.value && auIdResponse.value.length > 0) {
            // Filter all administrative units locally
            const matchingAU = auIdResponse.value.find((au: any) => {
              // Try partial match on name
              if (au.displayName && 
                  ouPath && 
                  au.displayName.includes(ouPath.split('/').pop() || '')) {
                return true;
              }
              
              // Try partial match on description
              if (au.description && 
                  ouPath && 
                  au.description.includes(ouPath)) {
                return true;
              }
              
              return false;
            });
            
            if (matchingAU) {
              console.log(`Administrative Unit found via alternate search: ${matchingAU.displayName}`);
              return matchingAU;
            }
          }
        }
      } catch (auIdError) {
        console.warn('Error during auId extension property search; continuing:', auIdError);
      }
      
      // Final fallback: retrieve all administrative units and find closest
      try {
        console.log(`Final fallback: retrieving all administrative units ...`);
        const allUnits = await this.client
          .api('/directory/administrativeUnits')
          .get();
        
        if (allUnits.value && allUnits.value.length > 0) {
          console.log(`Administrative Units retrieved: ${allUnits.value.length}`);
          
          // Return any matching unit
          if (ouPath) {
            const lastPathPart = ouPath.split('/').pop() || '';
            for (const unit of allUnits.value) {
              if ((unit.displayName && unit.displayName.includes(lastPathPart)) || 
                  (unit.description && unit.description.includes(ouPath))) {
                console.log(`Administrative Unit found in final fallback: ${unit.displayName}`);
                return unit;
              }
            }
          }
          
          // If none matched, return first unit (last resort)
          console.log(`Final fallback: returning first Administrative Unit: ${allUnits.value[0].displayName}`);
          return allUnits.value[0];
        }
      } catch (finalError) {
        console.error('Error during final fallback search:', finalError);
      }
      
      console.log(`No Administrative Unit found for OU path ${ouPath}`);
      return null;
    } catch (error) {
      console.error('Administrative Unit search error:', error);
      return null;
    }
  }
  
  // Cloud Device Administrator role related methods
  async getCloudDeviceAdministratorRoleId(): Promise<string> {
    try {
      console.log('Starting retrieval of Cloud Device Administrator role ID...');
      
      // First, check existing activated roles
      const response = await this.client
        .api('/directoryRoles')
        .get();
      
      console.log('Existing directoryRoles response:', JSON.stringify(response, null, 2));
      
      if (response.value && response.value.length > 0) {
        // Client-side filter for Cloud Device Administrator role
        const cloudDeviceAdminRole = response.value.find(
          (role: any) => role.displayName === 'Cloud Device Administrator'
        );
        
        if (cloudDeviceAdminRole) {
          console.log('Found existing Cloud Device Administrator role:', cloudDeviceAdminRole.id);
          return cloudDeviceAdminRole.id;
        }
      }
      
      console.log('Role not found; activating from template...');
      
      // Retrieve all directory role templates
      const templates = await this.client
        .api('/directoryRoleTemplates')
        .get();
      
      console.log('directoryRoleTemplates response:', JSON.stringify(templates, null, 2));
      
      if (templates.value && templates.value.length > 0) {
        // Client-side filter for Cloud Device Administrator template
        const cloudDeviceAdminTemplate = templates.value.find(
          (template: any) => template.displayName === 'Cloud Device Administrator'
        );
        
        if (cloudDeviceAdminTemplate) {
          console.log('Found Cloud Device Administrator template:', cloudDeviceAdminTemplate.id);
          // ロールを有効化
          const activatedRole = await this.client
            .api('/directoryRoles')
            .post({
              roleTemplateId: cloudDeviceAdminTemplate.id
            });
          
          console.log('Activated role:', JSON.stringify(activatedRole, null, 2));
          return activatedRole.id;
        }
      }
      
      console.warn('Cloud Device Administrator role not found. Using known fallback ID.');
      // Known Cloud Device Administrator role template ID (fallback)
      return '7698a772-787b-4ac8-901f-60d6b08affd2';
    } catch (error) {
      console.error('Role ID retrieval error:', error);
      console.warn('Error occurred; using known Cloud Device Administrator role ID.');
      // On error still fallback to known ID
      return '7698a772-787b-4ac8-901f-60d6b08affd2';
    }
  }
  
  async getAdministrativeUnitRoleAssignments(administrativeUnitId: string): Promise<any[]> {
    try {
      // Get Cloud Device Administrator role ID
      const roleId = await this.getCloudDeviceAdministratorRoleId();
      
      console.log(`Retrieving role assignments for Administrative Unit ${administrativeUnitId} ...`);
      console.log(`Role ID to filter: ${roleId}`);
      
      // Get all role assignments (unfiltered)
      const response = await this.client
        .api(`/directory/administrativeUnits/${administrativeUnitId}/scopedRoleMembers`)
        .get();
      
      console.log('Role assignments API response:', JSON.stringify(response, null, 2));
      
      // Detailed structure logging (debug)
      if (response.value && response.value.length > 0) {
        console.log(`${response.value.length} role assignments found`);
        response.value.forEach((assignment: any, index: number) => {
          console.log(`--- Analyzing assignment #${index + 1} ---`);
          console.log(`ID: ${assignment.id || 'unknown'}`);
          console.log(`roleId: ${assignment.roleId || 'unknown'}`);
          
          // Potential principalId locations
          const possiblePrincipalIdLocations = [
            { path: 'principalId', value: assignment.principalId },
            { path: 'roleMemberInfo.id', value: assignment.roleMemberInfo?.id },
            { path: 'principal.id', value: assignment.principal?.id }
          ];
          
          possiblePrincipalIdLocations.forEach(location => {
            console.log(`${location.path}: ${location.value || 'unset'}`);
          });
          
          // List top-level keys
            console.log('Top-level keys on assignment object:', Object.keys(assignment));
          
          // Dump key/value pairs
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
        console.log('No role assignments found');
        return [];
      }
      
      // Client-side filter by role ID
      const filteredAssignments = response.value.filter(
        (assignment: any) => assignment.roleId === roleId
      );
      
      console.log(`After filtering by role ID ${roleId}:`, filteredAssignments.length, 'assignments found');
      
      if (filteredAssignments.length === 0) {
        console.log(`No assignments found for role ID ${roleId}`);
        return [];
      }

      // Build promises to enrich with user info
      const assignmentsPromises = filteredAssignments.map(async (assignment: any) => {
        try {
          console.log('Assignment object:', JSON.stringify(assignment, null, 2));
          
          // Determine principalId (roleMemberInfo.id is principalId in scopedRoleMembers)
          let principalId = null;
          
          // Standard structure
          if (assignment.roleMemberInfo && assignment.roleMemberInfo.id) {
            principalId = assignment.roleMemberInfo.id;
            console.log(`Using principalId from roleMemberInfo.id: ${principalId}`);
          } 
          // Alternate structure
          else if (assignment.principalId) {
            principalId = assignment.principalId;
            console.log(`Using principalId directly: ${principalId}`);
          }
          // Another alternate structure
          else if (assignment.principal && assignment.principal.id) {
            principalId = assignment.principal.id;
            console.log(`Using principalId from principal.id: ${principalId}`);
          }
          
          if (!principalId) {
            console.error('Failed to determine principalId. Raw assignment object:', assignment);
            throw new Error('principalId not found');
          }
          
          console.log(`Fetching user info for principalId ${principalId}`);
          
          // Fetch user info
          const userResponse = await this.client
            .api(`/users/${principalId}`)
            .select('id,displayName,userPrincipalName,mail')
            .get();
            
          console.log('Retrieved user info:', JSON.stringify(userResponse, null, 2));
          
          return {
            id: assignment.id,
            roleId: assignment.roleId,
            user: userResponse
          };
        } catch (userError: any) {
          console.error(`Error while retrieving user info: ${userError.message}`, userError);
          
          // Debug error response
          if (userError.response) {
            console.error('Error response:', userError.response);
            
            // Parse response body if present
            if (userError.response.body) {
              try {
                const errorBody = typeof userError.response.body === 'string' 
                  ? JSON.parse(userError.response.body) 
                  : userError.response.body;
                
                console.error('Error body:', errorBody);
                
                if (errorBody.error) {
                  console.error('Error code:', errorBody.error.code);
                  console.error('Error message:', errorBody.error.message);
                }
              } catch (e) {
                console.error('Failed parsing error body:', e);
              }
            }
          }
          
          // Determine fallback principalId
          let principalIdForFallback = null;
          if (assignment.roleMemberInfo && assignment.roleMemberInfo.id) {
            principalIdForFallback = assignment.roleMemberInfo.id;
          } else if (assignment.principalId) {
            principalIdForFallback = assignment.principalId;
          } else if (assignment.principal && assignment.principal.id) {
            principalIdForFallback = assignment.principal.id;
          }
          
          // Return basic info on error
          return {
            id: assignment.id,
            roleId: assignment.roleId,
            user: {
              id: principalIdForFallback || 'unknown',
              displayName: 'Failed to retrieve user info',
              userPrincipalName: principalIdForFallback || 'unknown'
            }
          };
        }
      });
      
      // Await all promises
      const assignments = await Promise.all(assignmentsPromises);
      console.log(`Returning ${assignments.length} role assignments:`, JSON.stringify(assignments, null, 2));
      return assignments;
    } catch (error: any) {
      console.error('Role assignment retrieval error:', error);
      
      // Log detailed error info
      if (error.statusCode) {
        console.error(`Status code: ${error.statusCode}`);
      }
      
      if (error.message) {
        console.error(`Error message: ${error.message}`);
      }
      
      if (error.response) {
        console.error('Error response:', JSON.stringify(error.response, null, 2));
        
        // Parse error details if present
        if (error.response.body) {
          try {
            const errorBody = typeof error.response.body === 'string' 
              ? JSON.parse(error.response.body) 
              : error.response.body;
            
            console.error('Graph error response:', errorBody);
            
            // Detailed error message
            if (errorBody.error) {
              console.error('Error code:', errorBody.error.code);
              console.error('Error message:', errorBody.error.message);
            }
          } catch (e) {
            console.error('Failed to parse error response:', e);
          }
        }
      }
      
      // Return empty array on error to continue processing
      return [];
    }
  }
  
  async assignCloudDeviceAdminRoleToUser(administrativeUnitId: string, userId: string): Promise<any> {
    try {
      console.log(`Assigning Cloud Device Administrator role on Administrative Unit ${administrativeUnitId} to user ${userId} ...`);
      
      // Get role ID
      const roleId = await this.getCloudDeviceAdministratorRoleId();
      console.log(`Retrieved Cloud Device Administrator role ID: ${roleId}`);
      
      // Assign scoped role
      const requestBody = {
        roleId: roleId,
        roleMemberInfo: {
          id: userId
        }
      };
      console.log('Request body:', JSON.stringify(requestBody, null, 2));
      
      const response = await this.client
        .api(`/directory/administrativeUnits/${administrativeUnitId}/scopedRoleMembers`)
        .post(requestBody);
      
      console.log('Role assignment succeeded:', JSON.stringify(response, null, 2));
      return response;
    } catch (error: any) {
      console.error('Role assignment error:', error);
      
      // Detailed error info
      if (error.statusCode) {
        console.error(`Status code: ${error.statusCode}`);
      }
      
      if (error.message) {
        console.error(`Error message: ${error.message}`);
      }
      
      if (error.response) {
        console.error('Error response:', JSON.stringify(error.response, null, 2));
      }
      
      throw new Error(`Role assignment failed: ${error.message || 'Unknown error'}`);
    }
  }
  
  async removeRoleAssignmentFromUser(administrativeUnitId: string, roleAssignmentId: string): Promise<void> {
    try {
      console.log(`Removing assignment ${roleAssignmentId} from Administrative Unit ${administrativeUnitId} ...`);
      
      await this.client
        .api(`/directory/administrativeUnits/${administrativeUnitId}/scopedRoleMembers/${roleAssignmentId}`)
        .delete();
      
      console.log('Role assignment removal succeeded');
    } catch (error: any) {
      console.error('Role assignment removal error:', error);
      
      // Detailed error info
      if (error.statusCode) {
        console.error(`Status code: ${error.statusCode}`);
      }
      
      if (error.message) {
        console.error(`Error message: ${error.message}`);
      }
      
      if (error.response) {
        console.error('Error response:', JSON.stringify(error.response, null, 2));
      }
      
      throw new Error(`Role assignment removal failed: ${error.message || 'Unknown error'}`);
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
      console.error('User search error:', error);
      return [];
    }
  }

  // User OU related methods
  
  // Create User OU (U_OU=) group
  async createUserOUGroup(displayName: string, parentOuPath: string, tenantId: string, extensionPropertyName: string): Promise<any> {
    try {
      console.log(`Creating User OU ${displayName}, parent OU: ${parentOuPath}`);
      
      // Get extension property ID
      const extensionPropertyId = await this.getExtensionPropertyId(extensionPropertyName);
      if (!extensionPropertyId) {
        throw new Error(`Extension property ${extensionPropertyName} ID not found.`);
      }
      
      // Get isOU extension property ID
      const appId = require('../config/authConfig').appConfig.clientId;
      const appIdWithoutDashes = appId.replace(/-/g, '');
      const isOUExtensionId = `extension_${appIdWithoutDashes}_isOU`;
      
      try {
        // Create isOU extension property if absent
        await this.createIsOUExtensionProperty(appId);
        console.log('isOU extension property ID:', isOUExtensionId);
      } catch (isOUError) {
        console.error('Error processing isOU extension property:', isOUError);
      }
      
      // Build group name & description (user OU uses U_OU= prefix)
      const groupName = `U_OU=${displayName}`;
      
      // Build full path by appending own OU to parent path
      // Example: "TID=xxx,D_OU=OrgRoot" + ",U_OU=Sales" => "TID=xxx,D_OU=OrgRoot,U_OU=Sales"
      const fullOUPath = parentOuPath ? `${parentOuPath},U_OU=${displayName}` : `TID=${tenantId},U_OU=${displayName}`;
      
      console.log(`Creating user OU group: ${groupName}, full path: ${fullOUPath}`);
      
      // Create dynamic user group
      const group: any = {
        displayName: groupName,
        description: `User Organizational Unit: ${fullOUPath}`,
        mailEnabled: false,
        mailNickname: `user-ou-${displayName.toLowerCase().replace(/[^a-z0-9]/g, '-')}`,
        securityEnabled: true,
        groupTypes: ['DynamicMembership'],
        membershipRule: `user.${extensionPropertyId} startsWith "${fullOUPath}"`,
        membershipRuleProcessingState: 'On',
        // Set extension property value
        [extensionPropertyId]: fullOUPath,
        // Set isOU=1
        [isOUExtensionId]: 1
      };
      
      console.log('User OU group creation request:', JSON.stringify(group, null, 2));
      
      // Create group
      const response = await this.client.api('/groups').post(group);
      
      console.log('User OU group creation result:', response);
      
      // Attach ouPath to response object
      response.ouPath = fullOUPath;
      
      return response;
    } catch (error: any) {
      console.error('Failed to create User OU group:', error);
      
      if (error.response) {
        console.error('Error response:', error.response);
      }
      
      throw error;
    }
  }

  // Get users belonging to a specific OU path
  async getUsersByOUPath(ouPath: string, extensionPropertyName: string): Promise<IUser[]> {
    try {
      console.log(`Searching users under OU Path: ${ouPath} ...`);
      
      // Get application ID
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      console.log(`App ID used for user search: ${appId}`);
      
      // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // Build full extension property name
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('Constructed full extension property name:', fullExtensionPropertyName);
      
      // Query users with specified OU path
      const response = await this.client
        .api('/users')
        .filter(`${fullExtensionPropertyName} eq '${ouPath}'`)
        .select(`id,displayName,userPrincipalName,mail,companyName,department,${fullExtensionPropertyName}`)
        .get();
      
      console.log(`Users found for OU Path ${ouPath}:`, response.value ? response.value.length : 0);
      
      // Add ouPath property
      if (response.value) {
        response.value.forEach((user: any) => {
          if (user[fullExtensionPropertyName]) {
            user.ouPath = user[fullExtensionPropertyName];
          } else {
            user.ouPath = ouPath; // Explicit fallback
          }
        });
      }
      
      return response.value || [];
    } catch (error) {
      console.error(`Error searching users for OU Path ${ouPath}:`, error);
      return [];
    }
  }

  // Retrieve all users including OU Path extension attribute
  async getAllUsers(extensionPropertyName: string): Promise<IUser[]> {
    try {
      console.log('Retrieving all users...');
      
      // Get application ID
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      console.log(`App ID used for user retrieval: ${appId}`);
      
      // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // Build full extension property name
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('Constructed full extension property name:', fullExtensionPropertyName);
      
      // Retrieve all users
      const response = await this.client
        .api('/users')
        .select(`id,displayName,userPrincipalName,mail,companyName,department,${fullExtensionPropertyName}`)
        .top(999) // 最大数を取得（実際のユーザー数に応じて調整が必要）
        .get();
      
      console.log('Total users retrieved:', response.value ? response.value.length : 0);
      
      // Add ouPath
      if (response.value) {
        response.value.forEach((user: any) => {
          if (user[fullExtensionPropertyName]) {
            user.ouPath = user[fullExtensionPropertyName];
          } else {
            user.ouPath = ''; // Empty if unset
          }
        });
      }
      
      return response.value || [];
    } catch (error) {
      console.error('Error retrieving all users:', error);
      return [];
    }
  }

  // Retrieve users not belonging to any specified OU path
  async getUnmanagedUsers(allOUPaths: string[], extensionPropertyName: string): Promise<IUser[]> {
    try {
      console.log('Searching unmanaged users...');
      
      // Get application ID
      const { appConfig } = require('../config/authConfig');
      const appId = appConfig.clientId;
      
      // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // Build full extension property name
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('Extension property name:', fullExtensionPropertyName);
      
      // Retrieve all users
      const allUsers = await this.getAllUsers(extensionPropertyName);
      console.log(`Total users retrieved: ${allUsers.length}`);
      
      // Filter users without OU path or not matching specified paths
      const unmanagedUsers = allUsers.filter(user => {
        // Keep users whose OU path is unset or not one of the specified paths
        return !user.ouPath || !allOUPaths.some(ouPath => user.ouPath === ouPath);
      });
      
      console.log(`Unmanaged users count: ${unmanagedUsers.length}`);
      return unmanagedUsers;
    } catch (error) {
      console.error('Error retrieving unmanaged users:', error);
      return [];
    }
  }

  // Update user's OU Path
  async updateUserOUPath(userId: string, ouPath: string, extensionPropertyName: string): Promise<IUser> {
    try {
      console.log(`Updating OU Path for user ${userId} to ${ouPath} ...`);
      
      // Get application ID
      const appId = require('../config/authConfig').appConfig.clientId;
      
      // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // Build full extension property name
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('Extension property name:', fullExtensionPropertyName);
      
      // Build update payload
      const payload = {
        [fullExtensionPropertyName]: ouPath
      };
      
      console.log('User update payload:', payload);
      
      // Update user
      const response = await this.client
        .api(`/users/${userId}`)
        .update(payload);
        
      console.log('User update response:', response);
      
      // Retrieve updated user
      const updatedUser = await this.client
        .api(`/users/${userId}`)
        .select(`id,displayName,userPrincipalName,mail,companyName,department,${fullExtensionPropertyName}`)
        .get();
        
      console.log('Updated user info:', updatedUser);
      
      // Attach ouPath property
      if (updatedUser[fullExtensionPropertyName]) {
        updatedUser.ouPath = updatedUser[fullExtensionPropertyName];
      } else {
        updatedUser.ouPath = ouPath; // Fallback to requested value
      }
      
      return updatedUser;
    } catch (error) {
      console.error('Error updating user OU Path:', error);
      throw error;
    }
  }

  // Remove user's OU Path
  async removeUserOUPath(userId: string, extensionPropertyName: string): Promise<IUser> {
    try {
      console.log(`Removing OU Path for user ${userId} ...`);
      
      // Get application ID
      const appId = require('../config/authConfig').appConfig.clientId;
      
      // Remove dashes from GUID
      const appIdWithoutDashes = appId.replace(/-/g, '');
      
      // Build full extension property name
      const fullExtensionPropertyName = `extension_${appIdWithoutDashes}_${extensionPropertyName}`;
      console.log('Full extension property name:', fullExtensionPropertyName);
      
      // Build payload (null to remove)
      const payload = {
        [fullExtensionPropertyName]: null
      };
      
      console.log('User update payload (OU Path removal):', payload);
      
      // Update user
      const response = await this.client
        .api(`/users/${userId}`)
        .update(payload);
        
      console.log('User update response:', response);
      
      // Retrieve updated user
      const updatedUser = await this.client
        .api(`/users/${userId}`)
        .select(`id,displayName,userPrincipalName,mail,companyName,department,${fullExtensionPropertyName}`)
        .get();
        
      console.log('Updated user info:', updatedUser);
      
      // Reset ouPath property
      updatedUser.ouPath = '';
      
      return updatedUser;
    } catch (error) {
      console.error('Error removing user OU Path:', error);
      throw error;
    }
  }

  // OU related general methods
  
  // Create both device and user OU groups
  async createBothOUGroups(ouName: string, parentOuPath: string, tenantId: string, extensionPropertyName: string): Promise<{deviceGroup: any, userGroup: any}> {
    try {
      console.log(`Creating both device and user OU groups: ${ouName}, parent OU: ${parentOuPath}`);
      
      // Create device OU group
      const deviceGroup = await this.createOUGroup(ouName, parentOuPath, tenantId, extensionPropertyName);
      console.log(`Created device OU group: ${deviceGroup.displayName}`);
      
      // Create user OU group
      const userGroup = await this.createUserOUGroup(ouName, parentOuPath, tenantId, extensionPropertyName);
      console.log(`Created user OU group: ${userGroup.displayName}`);
      
      return { deviceGroup, userGroup };
    } catch (error) {
      console.error('Error creating both OU groups:', error);
      throw error;
    }
  }

  // Ensure both device and user groups exist for the specified OU path
  async ensureOUGroupsExist(ouPath: string, tenantId: string, extensionPropertyName: string): Promise<{deviceGroup: any, userGroup: any}> {
    try {
      console.log(`Ensuring OU groups exist for path ${ouPath} ...`);
      
      // Extract OU name from last segment
      const pathSegments = ouPath.split(',');
      const lastSegment = pathSegments[pathSegments.length - 1];
      
      let deviceGroup = null;
      let userGroup = null;
      
      // Check device OU group
      if (lastSegment.startsWith('D_OU=')) {
        // Build device OU group name
        const ouName = lastSegment.substring(5); // after 'D_OU='
        const deviceGroupName = `D_OU=${ouName}`;
        
        // Search for group
        const deviceGroups = await this.client
          .api('/groups')
          .filter(`displayName eq '${deviceGroupName}'`)
          .select('id,displayName')
          .get();
        
        if (deviceGroups.value && deviceGroups.value.length > 0) {
          deviceGroup = deviceGroups.value[0];
          console.log(`Found existing device OU group: ${deviceGroup.displayName}`);
        } else {
          // Build parent OU path
          const parentPath = pathSegments.slice(0, pathSegments.length - 1).join(',');
          
          // Create group
          deviceGroup = await this.createOUGroup(ouName, parentPath, tenantId, extensionPropertyName);
          console.log(`Created device OU group: ${deviceGroup.displayName}`);
        }
        
        // Build corresponding user OU group name
        const userGroupName = `U_OU=${ouName}`;
        
        // Search user group
        const userGroups = await this.client
          .api('/groups')
          .filter(`displayName eq '${userGroupName}'`)
          .select('id,displayName')
          .get();
        
        if (userGroups.value && userGroups.value.length > 0) {
          userGroup = userGroups.value[0];
          console.log(`Found existing user OU group: ${userGroup.displayName}`);
        } else {
          // Build parent OU path (same level as device OU)
          const parentPath = pathSegments.slice(0, pathSegments.length - 1).join(',');
          
          // Create group
          userGroup = await this.createUserOUGroup(ouName, parentPath, tenantId, extensionPropertyName);
          console.log(`Created user OU group: ${userGroup.displayName}`);
        }
      } 
      // Check user OU group
      else if (lastSegment.startsWith('U_OU=')) {
        // Build user OU group name
        const ouName = lastSegment.substring(5); // after 'U_OU='
        const userGroupName = `U_OU=${ouName}`;
        
        // Search for group
        const userGroups = await this.client
          .api('/groups')
          .filter(`displayName eq '${userGroupName}'`)
          .select('id,displayName')
          .get();
        
        if (userGroups.value && userGroups.value.length > 0) {
          userGroup = userGroups.value[0];
          console.log(`Found existing user OU group: ${userGroup.displayName}`);
        } else {
          // Build parent path
          const parentPath = pathSegments.slice(0, pathSegments.length - 1).join(',');
          
          // Create group
          userGroup = await this.createUserOUGroup(ouName, parentPath, tenantId, extensionPropertyName);
          console.log(`Created user OU group: ${userGroup.displayName}`);
        }
        
        // Build corresponding device OU group name
        const deviceGroupName = `D_OU=${ouName}`;
        
        // Search device group
        const deviceGroups = await this.client
          .api('/groups')
          .filter(`displayName eq '${deviceGroupName}'`)
          .select('id,displayName')
          .get();
        
        if (deviceGroups.value && deviceGroups.value.length > 0) {
          deviceGroup = deviceGroups.value[0];
          console.log(`Found existing device OU group: ${deviceGroup.displayName}`);
        } else {
          // Build parent path (same level as user OU)
          const parentPath = pathSegments.slice(0, pathSegments.length - 1).join(',');
          
          // Create group
          deviceGroup = await this.createOUGroup(ouName, parentPath, tenantId, extensionPropertyName);
          console.log(`Created device OU group: ${deviceGroup.displayName}`);
        }
      }
      
      return { deviceGroup, userGroup };
    } catch (error) {
      console.error('Error ensuring OU groups exist:', error);
      throw error;
    }
  }
}
