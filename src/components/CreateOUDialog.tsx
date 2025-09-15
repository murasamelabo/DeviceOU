import React, { useState, useEffect } from 'react';
import type { ICreateOUDialogProps } from '../types';

const CreateOUDialog: React.FC<ICreateOUDialogProps> = ({ isOpen, onDismiss, onCreate, parentGroup }) => {
  console.log('CreateOUDialog props:', { isOpen, parentGroup });
  const [ouName, setOUName] = useState('');
  const [entityType, setEntityType] = useState<'device' | 'user'>('device');
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [error, setError] = useState<string | null>(null);

  // 親グループに応じて自動的にOU種別を設定
  useEffect(() => {
    if (parentGroup) {
      // 親グループの名前でOU種別を判断
      if (parentGroup.displayName?.startsWith('U_OU=')) {
        setEntityType('user');
        console.log('親がユーザーOUのため、ユーザーOU種別を自動選択しました');
      } else if (parentGroup.displayName?.startsWith('D_OU=')) {
        setEntityType('device');
        console.log('親がデバイスOUのため、デバイスOU種別を自動選択しました');
      }
    } else {
      // 親グループがnullまたはundefinedの場合はデフォルトをデバイスOUに設定
      setEntityType('device');
      console.log('親グループが存在しないため、デフォルトでデバイスOU種別を選択しました');
    }
  }, [parentGroup]);

  if (!isOpen) return null;

  const handleSubmit = async () => {
    if (!ouName.trim()) {
      setError('OUの名前を入力してください。');
      return;
    }

    try {
      setIsSubmitting(true);
      setError(null);
      await onCreate(ouName, entityType);
      setOUName('');
      onDismiss();
    } catch (err) {
      setError(`OUの作成に失敗しました: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setIsSubmitting(false);
    }
  };

  return (
    <div className="modal">
      <div className="modal-content">
        <div className="modal-header">
          <h3 className="modal-title">OUの作成</h3>
          <button className="modal-close" onClick={onDismiss}>&times;</button>
        </div>
        <div className="modal-body">
          <div className="form-group">
            <label className="form-label">OU名:</label>
            <input 
              type="text" 
              className="form-input" 
              value={ouName}
              onChange={(e) => setOUName(e.target.value)}
              placeholder="例: Sales、Marketing など"
            />
          </div>
          <div className="form-group" style={{ marginTop: '10px' }}>
            <label className="form-label">OU種別:</label>
            <div style={{ display: 'flex', gap: '15px', marginTop: '5px' }}>
              <div>
                <input 
                  type="radio" 
                  id="device-ou" 
                  name="entity-type" 
                  value="device"
                  checked={entityType === 'device'} 
                  onChange={() => setEntityType('device')}
                  disabled={!!parentGroup && parentGroup.displayName?.startsWith('U_OU=')} // ユーザーOUの下では無効化
                />
                <label htmlFor="device-ou" style={{ 
                  marginLeft: '5px',
                  opacity: !!parentGroup && parentGroup.displayName?.startsWith('U_OU=') ? 0.5 : 1
                }}>デバイスOU</label>
              </div>
              <div>
                <input 
                  type="radio" 
                  id="user-ou" 
                  name="entity-type" 
                  value="user"
                  checked={entityType === 'user'} 
                  onChange={() => setEntityType('user')}
                  disabled={!!parentGroup && parentGroup.displayName?.startsWith('D_OU=')} // デバイスOUの下では無効化
                />
                <label htmlFor="user-ou" style={{ 
                  marginLeft: '5px',
                  opacity: !!parentGroup && parentGroup.displayName?.startsWith('D_OU=') ? 0.5 : 1
                }}>ユーザーOU</label>
              </div>
            </div>
            {/* 親グループに基づくヘルプメッセージ */}
            {parentGroup && (
              <div style={{ marginTop: '5px', fontSize: '0.8em', color: '#666' }}>
                {parentGroup.displayName?.startsWith('D_OU=') 
                  ? '親がデバイスOUのため、デバイスOUのみ作成可能です' 
                  : parentGroup.displayName?.startsWith('U_OU=')
                    ? '親がユーザーOUのため、ユーザーOUのみ作成可能です'
                    : 'OUの種別を選択してください'}
              </div>
            )}
            {!parentGroup && (
              <div style={{ marginTop: '5px', fontSize: '0.8em', color: '#666' }}>
                作成するOUの種別を選択してください
              </div>
            )}
          </div>
          {error && <div className="error">{error}</div>}
        </div>
        <div className="modal-footer">
          <button 
            className="button button-secondary" 
            onClick={onDismiss} 
            disabled={isSubmitting}
          >
            キャンセル
          </button>
          <button 
            className="button button-primary" 
            onClick={handleSubmit}
            disabled={isSubmitting}
          >
            {isSubmitting ? '作成中...' : '作成'}
          </button>
        </div>
      </div>
    </div>
  );
};

export default CreateOUDialog;
