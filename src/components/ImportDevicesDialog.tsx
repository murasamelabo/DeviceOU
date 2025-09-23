import React, { useState } from 'react';

interface ImportDevicesDialogProps {
  isOpen: boolean;
  onClose: () => void;
  onImport: (deviceIds: string[], targetOUPath: string) => Promise<void>;
  targetOUPath: string;
}

const ImportDevicesDialog: React.FC<ImportDevicesDialogProps> = ({ isOpen, onClose, onImport, targetOUPath }) => {
  const [deviceIds, setDeviceIds] = useState<string>('');
  const [isImporting, setIsImporting] = useState<boolean>(false);

  if (!isOpen) return null;

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!deviceIds.trim()) return;

    const deviceIdArray = deviceIds
      .split('\n')
      .map(id => id.trim())
      .filter(id => id !== '');

    if (deviceIdArray.length === 0) return;

    setIsImporting(true);
    try {
      await onImport(deviceIdArray, targetOUPath);
      onClose();
      setDeviceIds('');
    } catch (error) {
      console.error('Error occurred while importing devices:', error);
      alert(`An error occurred while importing devices: ${error instanceof Error ? error.message : 'Unknown error'}`);
    } finally {
      setIsImporting(false);
    }
  };

  return (
    <div className="dialog-overlay">
      <div className="dialog-content">
  <h3>Import Devices</h3>
        <form onSubmit={handleSubmit}>
          <div className="form-group">
            <label>
              Device IDs (enter one ID per line):
              <textarea
                value={deviceIds}
                onChange={(e) => setDeviceIds(e.target.value)}
                rows={10}
                cols={50}
                placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx&#10;xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx&#10;..."
              />
            </label>
          </div>
          <div className="form-group">
            <label>
              Target OU:
              <input type="text" value={targetOUPath} disabled />
            </label>
          </div>
          <div className="button-group">
            <button type="submit" disabled={isImporting}>
              {isImporting ? 'Importing...' : 'Import'}
            </button>
            <button type="button" onClick={onClose} disabled={isImporting}>
              Cancel
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};

export default ImportDevicesDialog;
