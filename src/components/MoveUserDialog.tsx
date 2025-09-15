import React, { useState, useEffect } from 'react';
import type { IUser, IGroup } from '../types';

interface MoveUserDialogProps {
  isOpen: boolean;
  onClose: () => void;
  onMoveUser: (user: IUser, targetOUPath: string) => Promise<void>;
  user: IUser | null;
  groups: IGroup[];
  rootGroup: IGroup | null;
}

const MoveUserDialog: React.FC<MoveUserDialogProps> = ({ isOpen, onClose, onMoveUser, user, groups, rootGroup }) => {
  const [selectedGroup, setSelectedGroup] = useState<IGroup | null>(null);
  const [searchTerm, setSearchTerm] = useState<string>('');
  const [filteredGroups, setFilteredGroups] = useState<IGroup[]>([]);
  const [isMoving, setIsMoving] = useState<boolean>(false);
  
  // グループリストをフラット化する関数
  const flattenGroups = (groups: IGroup[], result: IGroup[] = []): IGroup[] => {
    if (!Array.isArray(groups)) return result;
    
    groups.forEach(group => {
      // グループ名が U_OU= または D_OU= で始まるものだけをフィルタリング
      if (group.displayName && (group.displayName.startsWith('U_OU=') || group.displayName.startsWith('D_OU='))) {
        result.push(group);
      }
      
      if (group.children && group.children.length > 0) {
        flattenGroups(group.children, result);
      }
    });
    
    return result;
  };

  // 検索条件が変更されたときにフィルタリングを適用
  useEffect(() => {
    const flatGroups = flattenGroups(groups);
    
    if (searchTerm.trim() === '') {
      setFilteredGroups(flatGroups);
      return;
    }
    
    const filtered = flatGroups.filter(group => 
      group.displayName.toLowerCase().includes(searchTerm.toLowerCase()) || 
      (group.ouPath && group.ouPath.toLowerCase().includes(searchTerm.toLowerCase()))
    );
    
    setFilteredGroups(filtered);
  }, [searchTerm, groups]);

  // 移動処理
  const handleMove = async () => {
    if (!user || !selectedGroup || !selectedGroup.ouPath) return;
    
    setIsMoving(true);
    try {
      await onMoveUser(user, selectedGroup.ouPath);
      onClose();
    } catch (error) {
      console.error('ユーザーの移動中にエラーが発生しました:', error);
      alert(`ユーザーの移動中にエラーが発生しました: ${error instanceof Error ? error.message : '不明なエラー'}`);
    } finally {
      setIsMoving(false);
    }
  };

  // ダイアログが閉じられたときにステートをリセット
  const handleClose = () => {
    setSelectedGroup(null);
    setSearchTerm('');
    onClose();
  };

  if (!isOpen) return null;

  // OU名を表示用に変換する関数（D_OU= や U_OU= プレフィックスを除去）
  const getDisplayOUName = (name: string): string => {
    if (name.startsWith('D_OU=')) return name.substring(5);
    if (name.startsWith('U_OU=')) return name.substring(5);
    return name;
  };

  return (
    <div className="dialog-overlay">
      <div className="dialog">
        <div className="dialog-header">
          <h2>ユーザーの移動</h2>
          <button className="close-button" onClick={handleClose}>×</button>
        </div>
        
        <div className="dialog-content">
          <p>ユーザー <strong>{user?.displayName}</strong> を移動先のOUを選択してください：</p>
          
          <div className="search-container">
            <input
              type="text"
              placeholder="OU名で検索..."
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
            />
          </div>
          
          <div className="group-list-container">
            {filteredGroups.length > 0 ? (
              <ul className="group-list">
                {filteredGroups.map((group) => (
                  <li
                    key={group.id}
                    className={`group-list-item ${selectedGroup?.id === group.id ? 'selected' : ''}`}
                    onClick={() => setSelectedGroup(group)}
                  >
                    <span className="group-name">{getDisplayOUName(group.displayName)}</span>
                    <span className="group-path">{group.ouPath}</span>
                  </li>
                ))}
              </ul>
            ) : (
              <div className="empty-message">条件に一致するOUグループがありません</div>
            )}
          </div>
        </div>
        
        <div className="dialog-actions">
          <button
            className="cancel-button"
            onClick={handleClose}
            disabled={isMoving}
          >
            キャンセル
          </button>
          <button
            className="primary-button"
            onClick={handleMove}
            disabled={!selectedGroup || isMoving}
          >
            {isMoving ? '移動中...' : '移動'}
          </button>
        </div>
      </div>
    </div>
  );
};

export default MoveUserDialog;
