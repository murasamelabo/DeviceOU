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
  
  // クリック時に親要素へのイベント伝播を防止
  const handleClick = (e: React.MouseEvent) => {
    e.stopPropagation();
  };

  // メニューの位置調整（画面外にはみ出さないように）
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
      <div className="context-menu-header">
        ユーザー操作
      </div>
      <div 
        className="context-menu-item"
        onClick={onMoveUser}
      >
        別のOUに移動
      </div>
      <div 
        className="context-menu-item destructive"
        onClick={onRemoveUserFromOU}
      >
        OUから削除
      </div>
    </div>
  );
};

export default UserContextMenu;
