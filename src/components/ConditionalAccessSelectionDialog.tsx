import React, { useState, useEffect, useMemo } from 'react';
import { IConditionalAccessPolicy } from '../types';

interface IConditionalAccessSelectionDialogProps {
  isOpen: boolean;
  onClose: () => void;
  policies: IConditionalAccessPolicy[];
  isLoading: boolean;
  // target group info
  targetGroupId: string | null;
  // currently assigned policy IDs for this group (resolved outside)
  assignedPolicyIds: string[];
  onAssign: (policyId: string) => Promise<void> | void;
  onUnassign: (policyId: string) => Promise<void> | void;
}

const ConditionalAccessSelectionDialog: React.FC<IConditionalAccessSelectionDialogProps> = ({
  isOpen,
  onClose,
  policies,
  isLoading,
  targetGroupId,
  assignedPolicyIds,
  onAssign,
  onUnassign
}) => {
  const [searchTerm, setSearchTerm] = useState('');
  const [working, setWorking] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (!isOpen) {
      setSearchTerm('');
      setWorking(null);
      setError(null);
    }
  }, [isOpen]);

  const filtered = useMemo(() => {
    return policies.filter(p =>
      (p.displayName || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
      (p.state || '').toLowerCase().includes(searchTerm.toLowerCase())
    );
  }, [policies, searchTerm]);

  if (!isOpen) return null;

  const handleAssign = async (policyId: string) => {
    try {
      setWorking(policyId);
      setError(null);
      await onAssign(policyId);
    } catch (e: any) {
      setError(e?.message || 'Failed to assign policy');
    } finally {
      setWorking(null);
    }
  };

  const handleUnassign = async (policyId: string) => {
    try {
      setWorking(policyId);
      setError(null);
      await onUnassign(policyId);
    } catch (e: any) {
      setError(e?.message || 'Failed to remove policy');
    } finally {
      setWorking(null);
    }
  };

  return (
    <div className="modal">
      <div className="modal-content" style={{ maxHeight: '80vh', display: 'flex', flexDirection: 'column', width: '900px' }}>
        <div className="modal-header">
          <h2 className="modal-title">Conditional Access Policies</h2>
          <button className="modal-close" onClick={onClose}>&times;</button>
        </div>
        {error && (
          <div style={{ color: 'red', padding: '8px 16px', background: '#ffecec', borderBottom: '1px solid #e0a0a0' }}>{error}</div>
        )}
        {!isLoading && policies.length > 0 && (
          <div className="modal-search" style={{ padding: '10px 15px', borderBottom: '1px solid #e0e0e0' }}>
            <input
              type="text"
              placeholder="Search policies..."
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              style={{ width: '100%', padding: '8px 12px', fontSize: '14px', border: '1px solid #ccc', borderRadius: '4px' }}
            />
          </div>
        )}
        <div className="modal-body" style={{ overflow: 'auto', flex: 1 }}>
          {isLoading ? (
            <div className="loading">
              <div className="spinner"></div>
              <div>Loading policies...</div>
            </div>
          ) : policies.length === 0 ? (
            <div className="empty-state">No conditional access policies found.</div>
          ) : (
            <table style={{ width: '100%', borderCollapse: 'collapse' }}>
              <thead>
                <tr>
                  <th>Name</th>
                  <th>State</th>
                  <th>Assignments</th>
                  <th>Action</th>
                </tr>
              </thead>
              <tbody>
                {filtered.map(p => {
                  const isAssigned = assignedPolicyIds.includes(p.id);
                  const disabled = working === p.id;
                  return (
                    <tr key={p.id} style={{ borderBottom: '1px solid #eee' }}>
                      <td>{p.displayName}</td>
                      <td>{p.state}</td>
                      <td>{isAssigned ? 'Assigned' : '-'}</td>
                      <td>
                        {isAssigned ? (
                          <button className="button button-secondary" disabled={disabled} onClick={() => handleUnassign(p.id)}>
                            {disabled ? 'Removing...' : 'Remove'}
                          </button>
                        ) : (
                          <button className="button button-primary" disabled={disabled || !targetGroupId} onClick={() => handleAssign(p.id)}>
                            {disabled ? 'Assigning...' : 'Assign'}
                          </button>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          )}
        </div>
        <div className="modal-footer" style={{ borderTop: '1px solid #e0e0e0', padding: '15px' }}>
          <button className="button button-secondary" onClick={onClose}>Close</button>
        </div>
      </div>
    </div>
  );
};

export default ConditionalAccessSelectionDialog;
