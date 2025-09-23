import React, { useState, useEffect } from 'react';
import type { ICreateOUDialogProps } from '../types';

const CreateOUDialog: React.FC<ICreateOUDialogProps> = ({ isOpen, onDismiss, onCreate, parentGroup }) => {
  console.log('CreateOUDialog props:', { isOpen, parentGroup });
  const [ouName, setOUName] = useState('');
  const [entityType, setEntityType] = useState<'device' | 'user'>('device');
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [error, setError] = useState<string | null>(null);

  // Auto-select OU entity type based on parent group
  useEffect(() => {
    if (parentGroup) {
      // Determine OU type from parent group displayName
      if (parentGroup.displayName?.startsWith('U_OU=')) {
        setEntityType('user');
        console.log('Parent is a User OU; automatically selecting user type');
      } else if (parentGroup.displayName?.startsWith('D_OU=')) {
        setEntityType('device');
        console.log('Parent is a Device OU; automatically selecting device type');
      }
    } else {
      // Default to device OU if no parent
      setEntityType('device');
      console.log('No parent group; defaulting to device OU');
    }
  }, [parentGroup]);

  if (!isOpen) return null;

  const handleSubmit = async () => {
    if (!ouName.trim()) {
      setError('Please enter an OU name.');
      return;
    }

    try {
      setIsSubmitting(true);
      setError(null);
      await onCreate(ouName, entityType);
      setOUName('');
      onDismiss();
    } catch (err) {
      setError(`Failed to create OU: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setIsSubmitting(false);
    }
  };

  return (
    <div className="modal">
      <div className="modal-content">
        <div className="modal-header">
          <h3 className="modal-title">Create OU</h3>
          <button className="modal-close" onClick={onDismiss}>&times;</button>
        </div>
        <div className="modal-body">
          <div className="form-group">
            <label className="form-label">OU Name:</label>
            <input 
              type="text" 
              className="form-input" 
              value={ouName}
              onChange={(e) => setOUName(e.target.value)}
              placeholder="e.g., Sales, Marketing"
            />
          </div>
          <div className="form-group" style={{ marginTop: '10px' }}>
            <label className="form-label">OU Type:</label>
            <div style={{ display: 'flex', gap: '15px', marginTop: '5px' }}>
              <div>
                <input 
                  type="radio" 
                  id="device-ou" 
                  name="entity-type" 
                  value="device"
                  checked={entityType === 'device'} 
                  onChange={() => setEntityType('device')}
                  disabled={!!parentGroup && parentGroup.displayName?.startsWith('U_OU=')} // Disable under a User OU
                />
                <label htmlFor="device-ou" style={{ 
                  marginLeft: '5px',
                  opacity: !!parentGroup && parentGroup.displayName?.startsWith('U_OU=') ? 0.5 : 1
                }}>Device OU</label>
              </div>
              <div>
                <input 
                  type="radio" 
                  id="user-ou" 
                  name="entity-type" 
                  value="user"
                  checked={entityType === 'user'} 
                  onChange={() => setEntityType('user')}
                  disabled={!!parentGroup && parentGroup.displayName?.startsWith('D_OU=')} // Disable under a Device OU
                />
                <label htmlFor="user-ou" style={{ 
                  marginLeft: '5px',
                  opacity: !!parentGroup && parentGroup.displayName?.startsWith('D_OU=') ? 0.5 : 1
                }}>User OU</label>
              </div>
            </div>
            {/* Help message based on parent group */}
            {parentGroup && (
              <div style={{ marginTop: '5px', fontSize: '0.8em', color: '#666' }}>
                {parentGroup.displayName?.startsWith('D_OU=') 
                  ? 'Parent is a Device OU; only device OU can be created.' 
                  : parentGroup.displayName?.startsWith('U_OU=')
                    ? 'Parent is a User OU; only user OU can be created.'
                    : 'Select OU type.'}
              </div>
            )}
            {!parentGroup && (
              <div style={{ marginTop: '5px', fontSize: '0.8em', color: '#666' }}>
                Select the type of OU to create.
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
            Cancel
          </button>
          <button 
            className="button button-primary" 
            onClick={handleSubmit}
            disabled={isSubmitting}
          >
            {isSubmitting ? 'Creating...' : 'Create'}
          </button>
        </div>
      </div>
    </div>
  );
};

export default CreateOUDialog;
