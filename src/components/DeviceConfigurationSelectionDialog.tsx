import React, { useState, useEffect, useMemo } from 'react';
import type { IDeviceConfigurationSelectionDialogProps, IDeviceConfiguration } from '../types';

const DeviceConfigurationSelectionDialog: React.FC<IDeviceConfigurationSelectionDialogProps> = ({
  isOpen,
  onClose,
  onSelectConfiguration,
  configurations,
  isLoading
}) => {
  const [searchTerm, setSearchTerm] = useState('');
  
  // Case-insensitive search while filtering
  const filteredConfigurations = useMemo(() => {
    return configurations.filter((config: IDeviceConfiguration) => 
      config.displayName?.toLowerCase().includes(searchTerm.toLowerCase()) || 
      config.description?.toLowerCase().includes(searchTerm.toLowerCase())
    );
  }, [configurations, searchTerm]);

  // Reset search term when modal closes
  useEffect(() => {
    if (!isOpen) {
      setSearchTerm('');
    }
  }, [isOpen]);

  if (!isOpen) return null;

  const formatDate = (dateString: string | undefined) => {
    if (!dateString) return '';
  return new Date(dateString).toLocaleString('en-US');
  };

  return (
    <div className="modal">
      <div className="modal-content" style={{ maxHeight: '80vh', display: 'flex', flexDirection: 'column' }}>
        <div className="modal-header">
          <h2 className="modal-title">Select Intune Policy</h2>
          <button className="modal-close" onClick={onClose}>&times;</button>
        </div>
        
        {!isLoading && configurations.length > 0 && (
          <div className="modal-search" style={{ padding: '10px 15px', borderBottom: '1px solid #e0e0e0' }}>
            <input
              type="text"
              placeholder="Search by policy name..."
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              style={{
                width: '100%',
                padding: '8px 12px',
                fontSize: '14px',
                border: '1px solid #ccc',
                borderRadius: '4px'
              }}
            />
          </div>
        )}
        
        <div className="modal-body" style={{ overflow: 'auto', flex: 1 }}>
          {isLoading ? (
            <div className="loading">
              <div className="spinner"></div>
        <div>Loading device configurations...</div>
            </div>
          ) : configurations.length === 0 ? (
            <div className="empty-state">
        No device configurations found. Please create device configurations in Intune.
            </div>
          ) : (
            <div className="configuration-list">
              {filteredConfigurations.length === 0 ? (
                <div className="empty-state" style={{ padding: '20px' }}>
          No policies match the search criteria.
                </div>
              ) : (
                <table className="device-table" style={{ width: '100%', borderCollapse: 'collapse' }}>
                  <thead>
                    <tr>
            <th>Name</th>
            <th>Description</th>
            <th>Last Modified</th>
            <th>Action</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredConfigurations.map((config: IDeviceConfiguration) => (
                      <tr key={config.id}>
                        <td>{config.displayName}</td>
                        <td>{config.description || '-'}</td>
                        <td>{formatDate(config.lastModifiedDateTime)}</td>
                        <td>
                          <button
                            className="button button-primary"
                            onClick={() => onSelectConfiguration(config.id)}
                          >
                            Select
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          )}
        </div>
        
        <div className="modal-footer" style={{ borderTop: '1px solid #e0e0e0', padding: '15px' }}>
          <button className="button button-secondary" onClick={onClose}>Cancel</button>
        </div>
      </div>
    </div>
  );
};

export default DeviceConfigurationSelectionDialog;
