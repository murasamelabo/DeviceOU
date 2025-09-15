import React, { useState, useEffect } from 'react';
import { Dialog, DialogType, DialogFooter } from '@fluentui/react/lib/Dialog';
import { PrimaryButton, DefaultButton } from '@fluentui/react/lib/Button';
import { TextField } from '@fluentui/react/lib/TextField';
import { DetailsList, DetailsListLayoutMode, IColumn } from '@fluentui/react/lib/DetailsList';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { IconButton } from '@fluentui/react/lib/Button';
import { SearchBox } from '@fluentui/react/lib/SearchBox';

interface IDelegationDialogProps {
  isOpen: boolean;
  onClose: () => void;
  groupId: string;
  groupName: string;
  ouPath: string;
  graphService: any;
}

interface IUserAssignment {
  id: string;
  roleId: string;
  user: {
    id: string;
    displayName: string;
    userPrincipalName: string;
  };
}

interface ISearchUser {
  id: string;
  displayName: string;
  userPrincipalName: string;
  mail?: string;
}

const DelegationDialog: React.FC<IDelegationDialogProps> = ({ 
  isOpen, 
  onClose, 
  groupId, 
  groupName,
  ouPath, 
  graphService 
}) => {
  const [isLoading, setIsLoading] = useState<boolean>(true);
  const [error, setError] = useState<string | null>(null);
  const [success, setSuccess] = useState<string | null>(null);
  const [administrativeUnit, setAdministrativeUnit] = useState<any | null>(null);
  const [roleAssignments, setRoleAssignments] = useState<IUserAssignment[]>([]);
  
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [searchResults, setSearchResults] = useState<ISearchUser[]>([]);
  const [isSearching, setIsSearching] = useState<boolean>(false);
  
  // カラム定義
  const roleAssignmentColumns: IColumn[] = [
    { 
      key: 'user', 
      name: 'ユーザー名', 
      fieldName: 'displayName', 
      minWidth: 150, 
      maxWidth: 200,
      onRender: (item: IUserAssignment) => item.user?.displayName || 'Unknown User'
    },
    { 
      key: 'userPrincipalName', 
      name: 'メールアドレス', 
      fieldName: 'userPrincipalName', 
      minWidth: 200, 
      maxWidth: 300,
      onRender: (item: IUserAssignment) => item.user?.userPrincipalName || '-'
    },
    { 
      key: 'actions', 
      name: 'アクション', 
      minWidth: 100, 
      maxWidth: 100,
      isResizable: false,
      onRender: (item: IUserAssignment) => {
        console.log('レンダリング対象アイテム:', item);
        return (
          <div style={{ display: 'flex', justifyContent: 'center', width: '100%' }}>
            <DefaultButton
              iconProps={{ iconName: 'Delete' }}
              text="削除"
              onClick={() => handleRemoveRoleAssignment(item.id)}
              styles={{
                root: { 
                  backgroundColor: '#d13438', 
                  color: 'white',
                  minWidth: '80px',
                  height: '32px',
                  borderWidth: '2px',
                  boxShadow: '0 2px 4px rgba(0, 0, 0, 0.2)'
                },
                icon: { 
                  fontSize: '16px',
                  color: 'white' 
                }
              }}
            />
          </div>
        );
      }
    }
  ];

  const searchResultColumns: IColumn[] = [
    { 
      key: 'displayName', 
      name: 'ユーザー名', 
      fieldName: 'displayName', 
      minWidth: 150, 
      maxWidth: 200 
    },
    { 
      key: 'userPrincipalName', 
      name: 'メールアドレス', 
      fieldName: 'userPrincipalName', 
      minWidth: 200, 
      maxWidth: 300 
    },
    { 
      key: 'actions', 
      name: 'アクション', 
      minWidth: 100, 
      maxWidth: 100,
      isResizable: false,
      onRender: (item: ISearchUser) => {
        console.log('検索結果アイテム:', item);
        return (
          <div style={{ display: 'flex', justifyContent: 'center', width: '100%' }}>
            <PrimaryButton
              iconProps={{ iconName: 'Add' }}
              text="追加"
              onClick={() => handleAssignRole(item.id)}
              styles={{
                root: { 
                  minWidth: '80px',
                  height: '32px',
                  borderWidth: '2px'
                },
                icon: { 
                  fontSize: '16px'
                }
              }}
            />
          </div>
        );
      }
    }
  ];

  // ダイアログが開かれたときにデータを読み込む
  useEffect(() => {
    if (isOpen) {
      loadAdministrativeUnitAndRoles();
    }
  }, [isOpen]);

  // Administrative UnitとRole Assignmentsを読み込む
  const loadAdministrativeUnitAndRoles = async () => {
    setIsLoading(true);
    setError(null);
    try {
      // OUPathに対応するAdministrative Unitを検索
      let adminUnit = await graphService.getAdministrativeUnitByOUPath(ouPath);
      
      // Administrative Unitが存在しなければ作成
      if (!adminUnit) {
        console.log('Administrative Unitが見つかりませんでした。新規作成します...');
        adminUnit = await graphService.createAdministrativeUnit(`AU_${groupName.replace('D_OU=', '')}`, ouPath);
      }
      
      setAdministrativeUnit(adminUnit);
      
      // 役割の割り当てを取得
      if (adminUnit && adminUnit.id) {
        const assignments = await graphService.getAdministrativeUnitRoleAssignments(adminUnit.id);
        console.log('取得したロール割り当て:', JSON.stringify(assignments, null, 2));
        setRoleAssignments(assignments);
      }
    } catch (err) {
      console.error('Administrative Unitの読み込み中にエラーが発生しました:', err);
      setError('管理ユニットデータの読み込み中にエラーが発生しました。');
    } finally {
      setIsLoading(false);
    }
  };

  // ロール割り当てを削除
  const handleRemoveRoleAssignment = async (assignmentId: string) => {
    if (!administrativeUnit?.id) {
      setError('管理ユニットが見つかりません。');
      return;
    }
    
    if (!assignmentId) {
      console.error('割り当てIDが指定されていません');
      setError('削除する割り当てが特定できません。');
      return;
    }
    
    setIsLoading(true);
    setError(null);
    setSuccess(null);
    
    try {
      console.log(`割り当て ${assignmentId} を削除します...`);
      await graphService.removeRoleAssignmentFromUser(administrativeUnit.id, assignmentId);
      
      console.log('ロール割り当て解除成功');
      
      // 成功した場合、リストを更新
      setRoleAssignments(prevAssignments => {
        const filtered = prevAssignments.filter(assignment => assignment.id !== assignmentId);
        console.log(`残りの割り当て: ${filtered.length} 件`);
        return filtered;
      });
      
      setSuccess('ロールの割り当てを解除しました。');
    } catch (err: any) {
      console.error('ロールの割り当て解除中にエラーが発生しました:', err);
      setError(`ロールの割り当て解除に失敗しました: ${err.message || 'Unknown error'}`);
    } finally {
      setIsLoading(false);
    }
  };

  // ユーザー検索
  const handleSearch = async () => {
    if (!searchQuery || searchQuery.length < 3) {
      setError('検索するには3文字以上入力してください。');
      return;
    }
    
    setIsSearching(true);
    setError(null);
    
    try {
      const users = await graphService.searchUsers(searchQuery);
      setSearchResults(users);
    } catch (err) {
      console.error('ユーザー検索中にエラーが発生しました:', err);
      setError('ユーザーの検索に失敗しました。');
    } finally {
      setIsSearching(false);
    }
  };

  // ロールを割り当て
  const handleAssignRole = async (userId: string) => {
    if (!administrativeUnit?.id) {
      setError('管理ユニットが見つかりません。');
      return;
    }
    
    setIsLoading(true);
    setError(null);
    setSuccess(null);
    
    try {
      console.log(`ユーザー ${userId} にロールを割り当てます...`);
      const assignment = await graphService.assignCloudDeviceAdminRoleToUser(administrativeUnit.id, userId);
      
      console.log('ロール割り当て成功:', assignment);
      
      // 成功した場合、リストを更新するため再読み込み
      await loadAdministrativeUnitAndRoles();
      
      setSuccess('クラウドデバイス管理者ロールを割り当てました。');
      
      // 検索結果をクリアして、割り当てた人が検索結果の中で再度表示されないようにする
      setSearchResults([]);
      setSearchQuery('');
    } catch (err: any) {
      console.error('ロールの割り当て中にエラーが発生しました:', err);
      // エラーメッセージをより具体的に表示
      setError(`ロールの割り当てに失敗しました: ${err.message || 'Unknown error'}`);
    } finally {
      setIsLoading(false);
    }
  };

  return (
    <Dialog
      hidden={!isOpen}
      onDismiss={onClose}
      dialogContentProps={{
        type: DialogType.largeHeader,
        title: '委任設定',
        subText: `${groupName} のデバイス管理権限を委任するユーザーを管理します。`
      }}
      minWidth={700}
      maxWidth={800}
    >
      {isLoading ? (
        <Spinner size={SpinnerSize.large} label="読み込み中..." />
      ) : (
        <>
          {error && (
            <MessageBar 
              messageBarType={MessageBarType.error} 
              isMultiline={true} 
              dismissButtonAriaLabel="閉じる"
              onDismiss={() => setError(null)}
              styles={{ root: { marginBottom: 10 } }}
            >
              {error}
            </MessageBar>
          )}
          
          {success && (
            <MessageBar 
              messageBarType={MessageBarType.success} 
              isMultiline={false} 
              dismissButtonAriaLabel="閉じる"
              onDismiss={() => setSuccess(null)}
              styles={{ root: { marginBottom: 10 } }}
            >
              {success}
            </MessageBar>
          )}
          
          <div style={{ marginTop: 20, marginBottom: 20 }}>
            <h3>現在の割り当て</h3>
            {roleAssignments.length === 0 ? (
              <p>クラウドデバイス管理者の割り当てはありません。</p>
            ) : (
              <DetailsList
                items={roleAssignments}
                columns={roleAssignmentColumns}
                layoutMode={DetailsListLayoutMode.fixedColumns}
                selectionMode={0}
                getKey={(item) => item.id}
                styles={{
                  root: { width: '100%' },
                  headerWrapper: { paddingTop: 8 }
                }}
              />
            )}
          </div>
          
          <div style={{ marginTop: 20, marginBottom: 20 }}>
            <h3>ユーザーを追加</h3>
            <div style={{ display: 'flex', marginBottom: 10 }}>
              <SearchBox
                placeholder="ユーザー名またはメールアドレスを入力"
                onChange={(_, newValue) => setSearchQuery(newValue || '')}
                onSearch={handleSearch}
                disabled={isSearching}
                styles={{ root: { width: '100%', marginRight: 10 } }}
              />
              <PrimaryButton 
                onClick={handleSearch} 
                disabled={isSearching || !searchQuery || searchQuery.length < 3}
              >
                検索
              </PrimaryButton>
            </div>
            
            {isSearching ? (
              <Spinner label="検索中..." />
            ) : searchResults.length > 0 ? (
              <DetailsList
                items={searchResults}
                columns={searchResultColumns}
                layoutMode={DetailsListLayoutMode.fixedColumns}
                selectionMode={0}
                getKey={(item) => item.id}
                styles={{
                  root: { width: '100%' },
                  headerWrapper: { paddingTop: 8 }
                }}
              />
            ) : searchQuery.length >= 3 ? (
              <p>検索結果はありません</p>
            ) : null}
          </div>
        </>
      )}
      
      <DialogFooter>
        <PrimaryButton onClick={onClose}>閉じる</PrimaryButton>
      </DialogFooter>
    </Dialog>
  );
};

export default DelegationDialog;
