import React, { useState } from 'react';
import type { IGroup, IContextMenuProps } from '../types';

interface TreeViewProps {
  groups: IGroup[];
  selectedGroup: IGroup | null;
  onSelectGroup: (group: IGroup) => void;
  onContextMenu: (event: React.MouseEvent, group: IGroup) => void;
  onExpandGroup: (group: IGroup) => void;
  isLoading: boolean;
  title?: string; // Optional section title
}

const TreeView: React.FC<TreeViewProps> = ({
  groups,
  selectedGroup,
  onSelectGroup,
  onContextMenu,
  onExpandGroup,
  isLoading,
  title
}) => {
  const renderGroupNode = (group: IGroup) => {
    if (!group || !group.id) {
      return null; // Do not render if group is invalid
    }
    
    const isSelected = selectedGroup?.id === group.id;
    const hasChildren = group.children && Array.isArray(group.children) && group.children.length > 0;
    
    return (
      <div key={`group-${group.id}`}>
        <div
          className={`tree-node ${isSelected ? 'tree-node-selected' : ''}`}
          style={{ paddingLeft: `${(group.level || 0) * 20}px` }}
          onClick={() => onSelectGroup(group)}
          onContextMenu={(e) => onContextMenu(e, group)}
        >
          <span 
            className="tree-node-icon" 
            onClick={(e) => {
              e.stopPropagation();
              onExpandGroup(group);
            }}
          >
            {hasChildren ? (group.isExpanded ? '－' : '＋') : ''}
          </span>
          <span className="tree-node-label">
            {group.displayName || 'Unnamed Group'}
          </span>
        </div>
        {group.isExpanded && hasChildren && group.children && (
          <div className="tree-node-children">
            {group.children.map((child: IGroup, index: number) => (
              <React.Fragment key={`child-${child.id || index}`}>
                {renderGroupNode(child)}
              </React.Fragment>
            ))}
          </div>
        )}
      </div>
    );
  };

  return (
    <div className="tree-view-content" title={title}>
      {title && <h4 className="tree-section-title">{title}</h4>}
      {isLoading ? (
        <div className="loading">Loading...</div>
      ) : !groups || groups.length === 0 ? (
        <div className="empty-tree">No groups to display</div>
      ) : (
        <div className="tree-nodes-container">
          {groups.map((group, index) => (
            <React.Fragment key={`root-${group.id || index}`}>
              {renderGroupNode(group)}
            </React.Fragment>
          ))}
        </div>
      )}
    </div>
  );
};

export const ContextMenu: React.FC<IContextMenuProps> = ({ x, y, group, onCreateOU, onDeleteOU, onApplyIntunePolicy, onSetDelegation, onManageConditionalAccess, onManageEnterpriseApps }) => {
  // Improved event handling for context menu item clicks
  const handleMenuItemClick = (handler?: () => void) => (e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (handler) {
      handler();
    }
  };
  
  const isUserOU = group?.displayName?.startsWith('U_OU=');

  return (
    <div className="context-menu" style={{ top: y, left: x }}>
      <div className="context-menu-item" onClick={handleMenuItemClick(onCreateOU)}>Create OU</div>
      <div className="context-menu-item" onClick={handleMenuItemClick(onDeleteOU)}>Delete OU</div>
      <div className="context-menu-item" onClick={handleMenuItemClick(onApplyIntunePolicy)}>Apply Intune Policy</div>
      {isUserOU && onManageConditionalAccess && (
        <div className="context-menu-item" onClick={handleMenuItemClick(onManageConditionalAccess)}>Apply Conditional Access...</div>
      )}
      {isUserOU && onManageEnterpriseApps && (
        <div className="context-menu-item" onClick={handleMenuItemClick(onManageEnterpriseApps)}>Apply Enterprise Apps...</div>
      )}
      {onSetDelegation && (
        <div className="context-menu-item" onClick={handleMenuItemClick(onSetDelegation)}>Set Delegation</div>
      )}
    </div>
  );
};

export default TreeView;
