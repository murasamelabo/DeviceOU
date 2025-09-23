import React, { useEffect, useState } from 'react';
import type { IGroup, IDevice, IUser } from '../types';

// Entity can be either IDevice or IUser
export type Entity = IDevice | IUser;

interface MoveEntityDialogProps {
  isOpen: boolean;
  onClose: () => void;
  onMoveEntity: (entity: Entity, targetOUPath: string) => Promise<void>;
  entity: Entity | null;
  groups: IGroup[];
  rootGroup: IGroup | null;
  entityType: 'device' | 'user'; // Specify the entity type
}

const MoveEntityDialog: React.FC<MoveEntityDialogProps> = ({
  isOpen,
  onClose,
  onMoveEntity,
  entity,
  groups,
  rootGroup,
  entityType
}) => {
  const [selectedOUPath, setSelectedOUPath] = useState<string | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    // Reset selection state every time the dialog opens
    if (isOpen) {
      setSelectedOUPath(null);
      setError(null);
    }
  }, [isOpen]);

  const handleMove = async () => {
    if (!selectedOUPath || !entity) {
      setError('Please select a destination organizational unit.');
      return;
    }

    setIsProcessing(true);
    setError(null);

    try {
      await onMoveEntity(entity, selectedOUPath);
      onClose();
    } catch (error) {
      console.error(`${entityType === 'device' ? 'Device' : 'User'} move error:`, error);
      setError(`Failed to move the ${entityType === 'device' ? 'device' : 'user'}.`);
    } finally {
      setIsProcessing(false);
    }
  };

  // Render tree structure recursively
  const renderGroupTree = (group: IGroup, level: number = 0) => {
    if (!group) return null;
    
  // Filter groups depending on the entity type
  // Show only groups starting with U_OU= for user OU or D_OU= for device OU
    const prefix = entityType === 'user' ? 'U_OU=' : 'D_OU=';
    
  // Show only when displayName starts with the prefix or is the OrgRoot group
    const shouldDisplay = group.displayName.startsWith(prefix) || group.displayName === 'OrgRoot';
    
    if (!shouldDisplay) return null;

    return (
      <div key={group.id}>
        <div
          className={`tree-node ${selectedOUPath === group.ouPath ? 'tree-node-selected' : ''}`}
          style={{ paddingLeft: `${level * 20}px` }}
          onClick={() => setSelectedOUPath(group.ouPath || null)}
        >
          <span className="tree-node-icon">
            {group.children && group.children.length > 0 ? '📁' : '📄'}
          </span>
          <span className="tree-node-label">
            {group.displayName.startsWith('D_OU=') ? group.displayName.substring(5) : 
             group.displayName.startsWith('U_OU=') ? group.displayName.substring(5) : 
             group.displayName}
          </span>
        </div>
        {group.children && group.children
          .filter(child => child.displayName.startsWith(prefix))
          .map((child: IGroup) => renderGroupTree(child, level + 1))}
      </div>
    );
  };

  if (!isOpen) return null;

  return (
    <div className="modal">
      <div className="modal-content" style={{ width: '500px', maxHeight: '80vh', display: 'flex', flexDirection: 'column' }}>
        <div className="modal-header">
          <h3 className="modal-title">
            Move {entityType === 'device' ? 'Device' : 'User'}
          </h3>
          <button className="modal-close" onClick={onClose}>&times;</button>
        </div>
        <div className="modal-body" style={{ overflow: 'auto', flex: 1, minHeight: '300px' }}>
          <p>
            Select the organizational unit to move <strong>{entity?.displayName}</strong> to.
          </p>
          
          <div className="tree-container-modal" style={{ height: '300px', overflow: 'auto', border: '1px solid #ddd', padding: '10px', marginBottom: '10px' }}>
            {rootGroup && renderGroupTree(rootGroup)}
          </div>
          
          {error && (
            <div className="error">{error}</div>
          )}
          
          {selectedOUPath && (
            <div className="selected-ou">
              <p><strong>Selected destination: </strong> {selectedOUPath.replace(/[DU]_OU=/g, '')}</p>
            </div>
          )}
        </div>
        <div className="modal-footer">
          <button
            className="button button-secondary"
            onClick={onClose}
            disabled={isProcessing}
          >
            Cancel
          </button>
          <button
            className="button button-primary"
            onClick={handleMove}
            disabled={isProcessing || !selectedOUPath}
          >
            {isProcessing ? (
              <>
                <span className="spinner"></span> Processing...
              </>
            ) : (
              'Move'
            )}
          </button>
        </div>
      </div>
    </div>
  );
};

export default MoveEntityDialog;
