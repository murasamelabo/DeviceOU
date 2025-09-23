import React, { useState, useEffect } from 'react';
import type { IUser, IGroup } from '../types';

interface MoveUserDialogProps {
  isOpen: boolean;
  onClose: () => void;
  onMoveUser: (user: IUser, targetOUPath: string) => Promise<void>;
  user: IUser | null;
  groups: IGroup[];
  rootGroup: IGroup | null;
}

const MoveUserDialog: React.FC<MoveUserDialogProps> = ({ isOpen, onClose, onMoveUser, user, groups, rootGroup }) => {
  const [selectedGroup, setSelectedGroup] = useState<IGroup | null>(null);
  const [searchTerm, setSearchTerm] = useState<string>('');
  const [filteredGroups, setFilteredGroups] = useState<IGroup[]>([]);
  const [isMoving, setIsMoving] = useState<boolean>(false);
  
  // Function to flatten the group list
  const flattenGroups = (groups: IGroup[], result: IGroup[] = []): IGroup[] => {
    if (!Array.isArray(groups)) return result;
    
    groups.forEach(group => {
  // Only include groups whose displayName starts with U_OU= or D_OU=
      if (group.displayName && (group.displayName.startsWith('U_OU=') || group.displayName.startsWith('D_OU='))) {
        result.push(group);
      }
      
      if (group.children && group.children.length > 0) {
        flattenGroups(group.children, result);
      }
    });
    
    return result;
  };

  // Apply filtering whenever the search term changes
  useEffect(() => {
    const flatGroups = flattenGroups(groups);
    
    if (searchTerm.trim() === '') {
      setFilteredGroups(flatGroups);
      return;
    }
    
    const filtered = flatGroups.filter(group => 
      group.displayName.toLowerCase().includes(searchTerm.toLowerCase()) || 
      (group.ouPath && group.ouPath.toLowerCase().includes(searchTerm.toLowerCase()))
    );
    
    setFilteredGroups(filtered);
  }, [searchTerm, groups]);

  // Move operation
  const handleMove = async () => {
    if (!user || !selectedGroup || !selectedGroup.ouPath) return;
    
    setIsMoving(true);
    try {
      await onMoveUser(user, selectedGroup.ouPath);
      onClose();
    } catch (error) {
  console.error('An error occurred while moving the user:', error);
  alert(`An error occurred while moving the user: ${error instanceof Error ? error.message : 'Unknown error'}`);
    } finally {
      setIsMoving(false);
    }
  };

  // Reset state when the dialog is closed
  const handleClose = () => {
    setSelectedGroup(null);
    setSearchTerm('');
    onClose();
  };

  if (!isOpen) return null;

  // Convert the OU name for display (remove D_OU= or U_OU= prefix)
  const getDisplayOUName = (name: string): string => {
    if (name.startsWith('D_OU=')) return name.substring(5);
    if (name.startsWith('U_OU=')) return name.substring(5);
    return name;
  };

  return (
    <div className="dialog-overlay">
      <div className="dialog">
        <div className="dialog-header">
          <h2>Move User</h2>
          <button className="close-button" onClick={handleClose}>×</button>
        </div>
        
        <div className="dialog-content">
          <p>Select the target OU to move user <strong>{user?.displayName}</strong> to:</p>
          
          <div className="search-container">
            <input
              type="text"
              placeholder="Search by OU name..."
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
            />
          </div>
          
          <div className="group-list-container">
            {filteredGroups.length > 0 ? (
              <ul className="group-list">
                {filteredGroups.map((group) => (
                  <li
                    key={group.id}
                    className={`group-list-item ${selectedGroup?.id === group.id ? 'selected' : ''}`}
                    onClick={() => setSelectedGroup(group)}
                  >
                    <span className="group-name">{getDisplayOUName(group.displayName)}</span>
                    <span className="group-path">{group.ouPath}</span>
                  </li>
                ))}
              </ul>
            ) : (
              <div className="empty-message">No OU groups match the criteria.</div>
            )}
          </div>
        </div>
        
        <div className="dialog-actions">
          <button
            className="cancel-button"
            onClick={handleClose}
            disabled={isMoving}
          >
            Cancel
          </button>
          <button
            className="primary-button"
            onClick={handleMove}
            disabled={!selectedGroup || isMoving}
          >
            {isMoving ? 'Moving...' : 'Move'}
          </button>
        </div>
      </div>
    </div>
  );
};

export default MoveUserDialog;
