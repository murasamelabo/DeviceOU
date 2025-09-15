import React from 'react';
import type { IConfigurationContextMenuProps } from '../types';

const ConfigurationContextMenu: React.FC<IConfigurationContextMenuProps> = ({ x, y, config, configuration, onRemoveAssignment }) => {
  // configもconfigurationも受け取れるようにする
  const configData = config || configuration;
  
  return (
    <div className="context-menu" style={{ top: y, left: x }}>
      <div className="context-menu-item" onClick={onRemoveAssignment}>
        Intuneポリシーの割り当てを解除
      </div>
    </div>
  );
};

export default ConfigurationContextMenu;
