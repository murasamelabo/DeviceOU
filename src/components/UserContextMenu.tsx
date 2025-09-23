import React from 'react';
import type { IUser } from '../types';

interface UserContextMenuProps {
  x: number;
  y: number;
  visible: boolean;
  onClose: () => void;
  onMoveUser: () => void;
  onRemoveUserFromOU: () => void;
}

const UserContextMenu: React.FC<UserContextMenuProps> = ({
  x, 
  y, 
  visible, 
  onClose,
  onMoveUser, 
  onRemoveUserFromOU
}) => {
  if (!visible) return null;
  
  // Prevent event propagation to parent on click
  const handleClick = (e: React.MouseEvent) => {
    e.stopPropagation();
  };

  // Adjust menu position to keep it within viewport
  const adjustPosition = () => {
    const menuWidth = 200;
    const menuHeight = 120;
    
    const docWidth = document.documentElement.clientWidth;
    const docHeight = document.documentElement.clientHeight;
    
    const adjustedX = Math.min(x, docWidth - menuWidth - 10);
    const adjustedY = Math.min(y, docHeight - menuHeight - 10);
    
    return { left: adjustedX, top: adjustedY };
  };

  return (
    <div 
      className="context-menu" 
      style={adjustPosition()}
      onClick={handleClick}
    >
      <div className="context-menu-header">User Actions</div>
      <div 
        className="context-menu-item"
        onClick={onMoveUser}
      >
        Move to another OU
      </div>
      <div 
        className="context-menu-item destructive"
        onClick={onRemoveUserFromOU}
      >
        Remove from OU
      </div>
    </div>
  );
};

export default UserContextMenu;
