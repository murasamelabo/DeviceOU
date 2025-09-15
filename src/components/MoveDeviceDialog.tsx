import React, { useEffect, useState } from 'react';
import type { IGroup, IDevice } from '../types';

interface MoveDeviceDialogProps {
  isOpen: boolean;
  onClose: () => void;
  onMoveDevice: (targetOUPath: string) => Promise<void>;
  device: IDevice | null;
  groups: IGroup[];
  rootGroup: IGroup | null;
}

const MoveDeviceDialog: React.FC<MoveDeviceDialogProps> = ({
  isOpen,
  onClose,
  onMoveDevice,
  device,
  groups,
  rootGroup
}) => {
  const [selectedOUPath, setSelectedOUPath] = useState<string | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    // ダイアログが開かれるたびに選択状態をリセット
    if (isOpen) {
      setSelectedOUPath(null);
      setError(null);
    }
  }, [isOpen]);

  const handleMove = async () => {
    if (!selectedOUPath) {
      setError('移動先の組織単位を選択してください');
      return;
    }

    setIsProcessing(true);
    setError(null);

    try {
      await onMoveDevice(selectedOUPath);
      onClose();
    } catch (error) {
      console.error('デバイス移動エラー:', error);
      setError('デバイスの移動に失敗しました');
    } finally {
      setIsProcessing(false);
    }
  };

  // ツリー構造を再帰的にレンダリング
  const renderGroupTree = (group: IGroup, level: number = 0) => {
    if (!group) return null;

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
            {group.displayName}
          </span>
        </div>
        {group.children && group.children.map((child: IGroup) => renderGroupTree(child, level + 1))}
      </div>
    );
  };

  if (!isOpen) return null;

  return (
    <div className="modal">
      <div className="modal-content" style={{ width: '500px', maxHeight: '80vh', display: 'flex', flexDirection: 'column' }}>
        <div className="modal-header">
          <h3 className="modal-title">デバイスの移動</h3>
          <button className="modal-close" onClick={onClose}>&times;</button>
        </div>
        <div className="modal-body" style={{ overflow: 'auto', flex: 1, minHeight: '300px' }}>
          <p><strong>{device?.displayName}</strong> を移動する組織単位を選択してください</p>
          
          <div className="tree-container-modal" style={{ height: '300px', overflow: 'auto', border: '1px solid #ddd', padding: '10px', marginBottom: '10px' }}>
            {rootGroup && renderGroupTree(rootGroup)}
          </div>
          
          {error && (
            <div className="error">{error}</div>
          )}
          
          {selectedOUPath && (
            <div className="selected-ou">
              <p><strong>選択中の移動先: </strong> {selectedOUPath}</p>
            </div>
          )}
        </div>
        <div className="modal-footer">
          <button
            className="button button-secondary"
            onClick={onClose}
            disabled={isProcessing}
          >
            キャンセル
          </button>
          <button
            className="button button-primary"
            onClick={handleMove}
            disabled={isProcessing || !selectedOUPath}
          >
            {isProcessing ? (
              <>
                <span className="spinner"></span> 処理中...
              </>
            ) : (
              '移動'
            )}
          </button>
        </div>
      </div>
    </div>
  );
};

export default MoveDeviceDialog;
