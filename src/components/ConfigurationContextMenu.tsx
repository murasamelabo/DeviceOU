import React from 'react';
import type { IConfigurationContextMenuProps } from '../types';

const ConfigurationContextMenu: React.FC<IConfigurationContextMenuProps> = ({ x, y, config, configuration, onRemoveAssignment }) => {
  // Accept both 'config' and 'configuration' props for flexibility
  const configData = config || configuration;
  
  return (
    <div className="context-menu" style={{ top: y, left: x }}>
      <div className="context-menu-item" onClick={onRemoveAssignment}>
        Remove Intune policy assignment
      </div>
    </div>
  );
};

export default ConfigurationContextMenu;
