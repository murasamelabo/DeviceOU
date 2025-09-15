import React from 'react';

interface DeviceContextMenuProps {
  x: number;
  y: number;
  onMoveDevice: () => void;
  onMakeUnmanaged: () => void;
}

const DeviceContextMenu: React.FC<DeviceContextMenuProps> = ({ x, y, onMoveDevice, onMakeUnmanaged }) => {
  return (
    <div className="context-menu" style={{ top: y, left: x }}>
      <div className="context-menu-item" onClick={onMoveDevice}>OUを移動</div>
      <div className="context-menu-item" onClick={onMakeUnmanaged}>UnManagedに戻す</div>
    </div>
  );
};

export default DeviceContextMenu;
