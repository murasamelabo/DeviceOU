import React, { useEffect, useState } from 'react';
import type { IGroup, IDevice, IUser } from '../types';

// エンティティは IDevice または IUser のいずれか
export type Entity = IDevice | IUser;

interface MoveEntityDialogProps {
  isOpen: boolean;
  onClose: () => void;
  onMoveEntity: (entity: Entity, targetOUPath: string) => Promise<void>;
  entity: Entity | null;
  groups: IGroup[];
  rootGroup: IGroup | null;
  entityType: 'device' | 'user'; // エンティティタイプを指定
}

const MoveEntityDialog: React.FC<MoveEntityDialogProps> = ({
  isOpen,
  onClose,
  onMoveEntity,
  entity,
  groups,
  rootGroup,
  entityType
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
    if (!selectedOUPath || !entity) {
      setError(`移動先の組織単位を選択してください`);
      return;
    }

    setIsProcessing(true);
    setError(null);

    try {
      await onMoveEntity(entity, selectedOUPath);
      onClose();
    } catch (error) {
      console.error(`${entityType === 'device' ? 'デバイス' : 'ユーザー'}移動エラー:`, error);
      setError(`${entityType === 'device' ? 'デバイス' : 'ユーザー'}の移動に失敗しました`);
    } finally {
      setIsProcessing(false);
    }
  };

  // ツリー構造を再帰的にレンダリング
  const renderGroupTree = (group: IGroup, level: number = 0) => {
    if (!group) return null;
    
    // エンティティタイプに応じてグループをフィルタリング
    // ユーザーOUの場合はU_OU=で始まるグループのみを表示し、デバイスOUの場合はD_OU=で始まるグループのみを表示
    const prefix = entityType === 'user' ? 'U_OU=' : 'D_OU=';
    
    // 表示名がプレフィックスで始まるか、またはOrgRootグループである場合のみ表示
    const shouldDisplay = group.displayName.startsWith(prefix) || group.displayName === 'OrgRoot';
    
    if (!shouldDisplay) return null;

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
            {group.displayName.startsWith('D_OU=') ? group.displayName.substring(5) : 
             group.displayName.startsWith('U_OU=') ? group.displayName.substring(5) : 
             group.displayName}
          </span>
        </div>
        {group.children && group.children
          .filter(child => child.displayName.startsWith(prefix))
          .map((child: IGroup) => renderGroupTree(child, level + 1))}
      </div>
    );
  };

  if (!isOpen) return null;

  return (
    <div className="modal">
      <div className="modal-content" style={{ width: '500px', maxHeight: '80vh', display: 'flex', flexDirection: 'column' }}>
        <div className="modal-header">
          <h3 className="modal-title">
            {entityType === 'device' ? 'デバイス' : 'ユーザー'}の移動
          </h3>
          <button className="modal-close" onClick={onClose}>&times;</button>
        </div>
        <div className="modal-body" style={{ overflow: 'auto', flex: 1, minHeight: '300px' }}>
          <p>
            <strong>{entity?.displayName}</strong> を移動する組織単位を選択してください
          </p>
          
          <div className="tree-container-modal" style={{ height: '300px', overflow: 'auto', border: '1px solid #ddd', padding: '10px', marginBottom: '10px' }}>
            {rootGroup && renderGroupTree(rootGroup)}
          </div>
          
          {error && (
            <div className="error">{error}</div>
          )}
          
          {selectedOUPath && (
            <div className="selected-ou">
              <p><strong>選択中の移動先: </strong> {selectedOUPath.replace(/[DU]_OU=/g, '')}</p>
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

export default MoveEntityDialog;
