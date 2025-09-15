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
      console.error('デバイスのインポート中にエラーが発生しました:', error);
      alert(`デバイスのインポート中にエラーが発生しました: ${error instanceof Error ? error.message : '不明なエラー'}`);
    } finally {
      setIsImporting(false);
    }
  };

  return (
    <div className="dialog-overlay">
      <div className="dialog-content">
        <h3>デバイスのインポート</h3>
        <form onSubmit={handleSubmit}>
          <div className="form-group">
            <label>
              デバイスID (1行に1つのIDを入力):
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
              インポート先のOU:
              <input type="text" value={targetOUPath} disabled />
            </label>
          </div>
          <div className="button-group">
            <button type="submit" disabled={isImporting}>
              {isImporting ? 'インポート中...' : 'インポート'}
            </button>
            <button type="button" onClick={onClose} disabled={isImporting}>
              キャンセル
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};

export default ImportDevicesDialog;
