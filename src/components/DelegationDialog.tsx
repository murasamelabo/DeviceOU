import React, { useState, useEffect } from 'react';
import { Dialog, DialogType, DialogFooter } from '@fluentui/react/lib/Dialog';
import { PrimaryButton, DefaultButton } from '@fluentui/react/lib/Button';
import { TextField } from '@fluentui/react/lib/TextField';
import { DetailsList, DetailsListLayoutMode, IColumn } from '@fluentui/react/lib/DetailsList';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { IconButton } from '@fluentui/react/lib/Button';
import { SearchBox } from '@fluentui/react/lib/SearchBox';

interface IDelegationDialogProps {
  isOpen: boolean;
  onClose: () => void;
  groupId: string;
  groupName: string;
  ouPath: string;
  graphService: any;
}

interface IUserAssignment {
  id: string;
  roleId: string;
  user: {
    id: string;
    displayName: string;
    userPrincipalName: string;
  };
}

interface ISearchUser {
  id: string;
  displayName: string;
  userPrincipalName: string;
  mail?: string;
}

const DelegationDialog: React.FC<IDelegationDialogProps> = ({ 
  isOpen, 
  onClose, 
  groupId, 
  groupName,
  ouPath, 
  graphService 
}) => {
  const [isLoading, setIsLoading] = useState<boolean>(true);
  const [error, setError] = useState<string | null>(null);
  const [success, setSuccess] = useState<string | null>(null);
  const [administrativeUnit, setAdministrativeUnit] = useState<any | null>(null);
  const [roleAssignments, setRoleAssignments] = useState<IUserAssignment[]>([]);
  
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [searchResults, setSearchResults] = useState<ISearchUser[]>([]);
  const [isSearching, setIsSearching] = useState<boolean>(false);
  
  // Column definitions
  const roleAssignmentColumns: IColumn[] = [
    { 
      key: 'user', 
      name: 'User Name', 
      fieldName: 'displayName', 
      minWidth: 150, 
      maxWidth: 200,
      onRender: (item: IUserAssignment) => item.user?.displayName || 'Unknown User'
    },
    { 
      key: 'userPrincipalName', 
      name: 'Email Address', 
      fieldName: 'userPrincipalName', 
      minWidth: 200, 
      maxWidth: 300,
      onRender: (item: IUserAssignment) => item.user?.userPrincipalName || '-'
    },
    { 
      key: 'actions', 
      name: 'Actions', 
      minWidth: 100, 
      maxWidth: 100,
      isResizable: false,
      onRender: (item: IUserAssignment) => {
        console.log('Rendering assignment item:', item);
        return (
          <div style={{ display: 'flex', justifyContent: 'center', width: '100%' }}>
            <DefaultButton
              iconProps={{ iconName: 'Delete' }}
              text="Remove"
              onClick={() => handleRemoveRoleAssignment(item.id)}
              styles={{
                root: { 
                  backgroundColor: '#d13438', 
                  color: 'white',
                  minWidth: '80px',
                  height: '32px',
                  borderWidth: '2px',
                  boxShadow: '0 2px 4px rgba(0, 0, 0, 0.2)'
                },
                icon: { 
                  fontSize: '16px',
                  color: 'white' 
                }
              }}
            />
          </div>
        );
      }
    }
  ];

  const searchResultColumns: IColumn[] = [
    { 
      key: 'displayName', 
  name: 'User Name', 
      fieldName: 'displayName', 
      minWidth: 150, 
      maxWidth: 200 
    },
    { 
      key: 'userPrincipalName', 
  name: 'Email Address', 
      fieldName: 'userPrincipalName', 
      minWidth: 200, 
      maxWidth: 300 
    },
    { 
      key: 'actions', 
  name: 'Actions', 
      minWidth: 100, 
      maxWidth: 100,
      isResizable: false,
      onRender: (item: ISearchUser) => {
    console.log('Search result item:', item);
        return (
          <div style={{ display: 'flex', justifyContent: 'center', width: '100%' }}>
            <PrimaryButton
              iconProps={{ iconName: 'Add' }}
      text="Add"
              onClick={() => handleAssignRole(item.id)}
              styles={{
                root: { 
                  minWidth: '80px',
                  height: '32px',
                  borderWidth: '2px'
                },
                icon: { 
                  fontSize: '16px'
                }
              }}
            />
          </div>
        );
      }
    }
  ];

  // Load data when dialog is opened
  useEffect(() => {
    if (isOpen) {
      loadAdministrativeUnitAndRoles();
    }
  }, [isOpen]);

  // Load Administrative Unit and Role Assignments
  const loadAdministrativeUnitAndRoles = async () => {
    setIsLoading(true);
    setError(null);
    try {
      // Find Administrative Unit by OU path
      let adminUnit = await graphService.getAdministrativeUnitByOUPath(ouPath);
      
      // Create Administrative Unit if not found
      if (!adminUnit) {
        console.log('Administrative Unit not found. Creating new one...');
        adminUnit = await graphService.createAdministrativeUnit(`AU_${groupName.replace('D_OU=', '')}`, ouPath);
      }
      
      setAdministrativeUnit(adminUnit);
      
      // Retrieve role assignments
      if (adminUnit && adminUnit.id) {
        const assignments = await graphService.getAdministrativeUnitRoleAssignments(adminUnit.id);
        console.log('Retrieved role assignments:', JSON.stringify(assignments, null, 2));
        setRoleAssignments(assignments);
      }
    } catch (err) {
      console.error('Error loading Administrative Unit:', err);
      setError('Failed to load Administrative Unit data.');
    } finally {
      setIsLoading(false);
    }
  };

  // Remove role assignment
  const handleRemoveRoleAssignment = async (assignmentId: string) => {
    if (!administrativeUnit?.id) {
      setError('Administrative Unit not found.');
      return;
    }
    
    if (!assignmentId) {
      console.error('Assignment ID not specified');
      setError('Cannot identify assignment to remove.');
      return;
    }
    
    setIsLoading(true);
    setError(null);
    setSuccess(null);
    
    try {
      console.log(`Removing assignment ${assignmentId} ...`);
      await graphService.removeRoleAssignmentFromUser(administrativeUnit.id, assignmentId);
      
      console.log('Role assignment removal succeeded');
      
      // Update list on success
      setRoleAssignments(prevAssignments => {
        const filtered = prevAssignments.filter(assignment => assignment.id !== assignmentId);
        console.log(`Remaining assignments: ${filtered.length}`);
        return filtered;
      });
      
      setSuccess('Role assignment removed.');
    } catch (err: any) {
      console.error('Error removing role assignment:', err);
      setError(`Failed to remove role assignment: ${err.message || 'Unknown error'}`);
    } finally {
      setIsLoading(false);
    }
  };

  // Search users
  const handleSearch = async () => {
    if (!searchQuery || searchQuery.length < 3) {
      setError('Enter at least 3 characters to search.');
      return;
    }
    
    setIsSearching(true);
    setError(null);
    
    try {
      const users = await graphService.searchUsers(searchQuery);
      setSearchResults(users);
    } catch (err) {
    console.error('Error searching users:', err);
    setError('Failed to search users.');
    } finally {
      setIsSearching(false);
    }
  };

  // Assign role
  const handleAssignRole = async (userId: string) => {
    if (!administrativeUnit?.id) {
    setError('Administrative Unit not found.');
      return;
    }
    
    setIsLoading(true);
    setError(null);
    setSuccess(null);
    
    try {
  console.log(`Assigning role to user ${userId} ...`);
      const assignment = await graphService.assignCloudDeviceAdminRoleToUser(administrativeUnit.id, userId);
      
  console.log('Role assignment succeeded:', assignment);
      
  // Reload list on success
      await loadAdministrativeUnitAndRoles();
      
  setSuccess('Cloud Device Administrator role assigned.');
      
  // Clear search results so assigned user isn't shown again
      setSearchResults([]);
      setSearchQuery('');
    } catch (err: any) {
  console.error('Error assigning role:', err);
  setError(`Failed to assign role: ${err.message || 'Unknown error'}`);
    } finally {
      setIsLoading(false);
    }
  };

  return (
    <Dialog
      hidden={!isOpen}
      onDismiss={onClose}
      dialogContentProps={{
        type: DialogType.largeHeader,
        title: 'Delegation Settings',
        subText: `Manage users delegated device management permissions for ${groupName}.`
      }}
      minWidth={700}
      maxWidth={800}
    >
      {isLoading ? (
        <Spinner size={SpinnerSize.large} label="Loading..." />
      ) : (
        <>
          {error && (
            <MessageBar 
              messageBarType={MessageBarType.error} 
              isMultiline={true} 
              dismissButtonAriaLabel="Close"
              onDismiss={() => setError(null)}
              styles={{ root: { marginBottom: 10 } }}
            >
              {error}
            </MessageBar>
          )}
          
          {success && (
            <MessageBar 
              messageBarType={MessageBarType.success} 
              isMultiline={false} 
              dismissButtonAriaLabel="Close"
              onDismiss={() => setSuccess(null)}
              styles={{ root: { marginBottom: 10 } }}
            >
              {success}
            </MessageBar>
          )}
          
          <div style={{ marginTop: 20, marginBottom: 20 }}>
            <h3>Current Assignments</h3>
            {roleAssignments.length === 0 ? (
              <p>No Cloud Device Administrator assignments.</p>
            ) : (
              <DetailsList
                items={roleAssignments}
                columns={roleAssignmentColumns}
                layoutMode={DetailsListLayoutMode.fixedColumns}
                selectionMode={0}
                getKey={(item) => item.id}
                styles={{
                  root: { width: '100%' },
                  headerWrapper: { paddingTop: 8 }
                }}
              />
            )}
          </div>
          
          <div style={{ marginTop: 20, marginBottom: 20 }}>
            <h3>Add User</h3>
            <div style={{ display: 'flex', marginBottom: 10 }}>
              <SearchBox
                placeholder="Enter user name or email address"
                onChange={(_, newValue) => setSearchQuery(newValue || '')}
                onSearch={handleSearch}
                disabled={isSearching}
                styles={{ root: { width: '100%', marginRight: 10 } }}
              />
              <PrimaryButton 
                onClick={handleSearch} 
                disabled={isSearching || !searchQuery || searchQuery.length < 3}
              >
                Search
              </PrimaryButton>
            </div>
            
            {isSearching ? (
              <Spinner label="Searching..." />
            ) : searchResults.length > 0 ? (
              <DetailsList
                items={searchResults}
                columns={searchResultColumns}
                layoutMode={DetailsListLayoutMode.fixedColumns}
                selectionMode={0}
                getKey={(item) => item.id}
                styles={{
                  root: { width: '100%' },
                  headerWrapper: { paddingTop: 8 }
                }}
              />
            ) : searchQuery.length >= 3 ? (
      <p>No search results</p>
            ) : null}
          </div>
        </>
      )}
      
      <DialogFooter>
    <PrimaryButton onClick={onClose}>Close</PrimaryButton>
      </DialogFooter>
    </Dialog>
  );
};

export default DelegationDialog;
