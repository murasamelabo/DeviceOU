import React, { useState, useEffect, useMemo } from 'react';
import { IEnterpriseApplicationSummary } from '../types';

interface IEnterpriseAppSelectionDialogProps {
  isOpen: boolean;
  onClose: () => void;
  applications: IEnterpriseApplicationSummary[];
  isLoading: boolean;
  targetGroupId: string | null;
  // assignment map: appId -> assignment objects[] (resolve in parent for quick lookup)
  assignedAppIds: string[];
  onAssign: (servicePrincipalId: string) => Promise<void> | void;
  onUnassign: (servicePrincipalId: string, assignmentId: string) => Promise<void> | void;
  // function to fetch assignments for a given app lazily (optional for expansion)
  onLoadAssignments?: (servicePrincipalId: string) => Promise<void> | void;
}

const EnterpriseAppSelectionDialog: React.FC<IEnterpriseAppSelectionDialogProps> = ({
  isOpen,
  onClose,
  applications,
  isLoading,
  targetGroupId,
  assignedAppIds,
  onAssign,
  onUnassign,
  onLoadAssignments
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
    return applications.filter(a => (a.displayName || '').toLowerCase().includes(searchTerm.toLowerCase()));
  }, [applications, searchTerm]);

  if (!isOpen) return null;

  const handleAssign = async (spId: string) => {
    try {
      setWorking(spId);
      setError(null);
      await onAssign(spId);
    } catch (e: any) {
      setError(e?.message || 'Failed to assign application');
    } finally {
      setWorking(null);
    }
  };

  const handleUnassign = async (spId: string) => {
    try {
      setWorking(spId);
      setError(null);
      // For simplicity we assume single assignment per group/app (common pattern)
      await onUnassign(spId, spId /* placeholder if mapping is 1:1; parent will adjust */);
    } catch (e: any) {
      setError(e?.message || 'Failed to remove application assignment');
    } finally {
      setWorking(null);
    }
  };

  return (
    <div className="modal">
      <div className="modal-content" style={{ maxHeight: '80vh', display: 'flex', flexDirection: 'column', width: '900px' }}>
        <div className="modal-header">
          <h2 className="modal-title">Enterprise Applications</h2>
          <button className="modal-close" onClick={onClose}>&times;</button>
        </div>
        {error && (
          <div style={{ color: 'red', padding: '8px 16px', background: '#ffecec', borderBottom: '1px solid #e0a0a0' }}>{error}</div>
        )}
        {!isLoading && applications.length > 0 && (
          <div className="modal-search" style={{ padding: '10px 15px', borderBottom: '1px solid #e0e0e0' }}>
            <input
              type="text"
              placeholder="Search applications..."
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
              <div>Loading applications...</div>
            </div>
          ) : applications.length === 0 ? (
            <div className="empty-state">No enterprise applications found.</div>
          ) : (
            <table style={{ width: '100%', borderCollapse: 'collapse' }}>
              <thead>
                <tr>
                  <th>Name</th>
                  <th>App ID</th>
                  <th>Roles</th>
                  <th>Assigned</th>
                  <th>Action</th>
                </tr>
              </thead>
              <tbody>
                {filtered.map(app => {
                  const isAssigned = assignedAppIds.includes(app.id);
                  const disabled = working === app.id;
                  return (
                    <tr key={app.id} style={{ borderBottom: '1px solid #eee' }}>
                      <td>{app.displayName}</td>
                      <td style={{ fontFamily: 'monospace', fontSize: '12px' }}>{app.appId}</td>
                      <td>{app.appRoles && app.appRoles.length > 0 ? app.appRoles.filter((r:any) => r.isEnabled).length : '-'}</td>
                      <td>{isAssigned ? 'Yes' : '-'}</td>
                      <td>
                        {isAssigned ? (
                          <button className="button button-secondary" disabled={disabled} onClick={() => handleUnassign(app.id)}>
                            {disabled ? 'Removing...' : 'Remove'}
                          </button>
                        ) : (
                          <button className="button button-primary" disabled={disabled || !targetGroupId} onClick={() => handleAssign(app.id)}>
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

export default EnterpriseAppSelectionDialog;
