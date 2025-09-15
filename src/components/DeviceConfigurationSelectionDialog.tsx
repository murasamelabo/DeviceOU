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
  
  // 検索するとき、大文字と小文字を区別せずに検索
  const filteredConfigurations = useMemo(() => {
    return configurations.filter((config: IDeviceConfiguration) => 
      config.displayName?.toLowerCase().includes(searchTerm.toLowerCase()) || 
      config.description?.toLowerCase().includes(searchTerm.toLowerCase())
    );
  }, [configurations, searchTerm]);

  // モーダルが閉じられた時に検索語をリセット
  useEffect(() => {
    if (!isOpen) {
      setSearchTerm('');
    }
  }, [isOpen]);

  if (!isOpen) return null;

  const formatDate = (dateString: string | undefined) => {
    if (!dateString) return '';
    return new Date(dateString).toLocaleString('ja-JP');
  };

  return (
    <div className="modal">
      <div className="modal-content" style={{ maxHeight: '80vh', display: 'flex', flexDirection: 'column' }}>
        <div className="modal-header">
          <h2 className="modal-title">Intuneポリシーの選択</h2>
          <button className="modal-close" onClick={onClose}>&times;</button>
        </div>
        
        {!isLoading && configurations.length > 0 && (
          <div className="modal-search" style={{ padding: '10px 15px', borderBottom: '1px solid #e0e0e0' }}>
            <input
              type="text"
              placeholder="ポリシー名で検索..."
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
              <div>デバイス構成を読み込み中...</div>
            </div>
          ) : configurations.length === 0 ? (
            <div className="empty-state">
              デバイス構成が見つかりません。Intuneでデバイス構成を作成してください。
            </div>
          ) : (
            <div className="configuration-list">
              {filteredConfigurations.length === 0 ? (
                <div className="empty-state" style={{ padding: '20px' }}>
                  検索条件に一致するポリシーが見つかりません。
                </div>
              ) : (
                <table className="device-table" style={{ width: '100%', borderCollapse: 'collapse' }}>
                  <thead>
                    <tr>
                      <th>名前</th>
                      <th>説明</th>
                      <th>最終更新日時</th>
                      <th>操作</th>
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
                            選択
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
          <button className="button button-secondary" onClick={onClose}>キャンセル</button>
        </div>
      </div>
    </div>
  );
};

export default DeviceConfigurationSelectionDialog;
