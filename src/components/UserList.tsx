import React, { useEffect, useState, useRef } from 'react';
import type { IUser } from '../types';

export interface UserListProps {
  users: IUser[];
  isLoading: boolean;
  onUserContextMenu: (e: React.MouseEvent, user: IUser) => void;
  selectedGroupName?: string;
  selectedGroupId?: string;
  selectedGroupOUPath?: string;
}

const UserList: React.FC<UserListProps> = ({ 
  users, 
  isLoading, 
  onUserContextMenu, 
  selectedGroupName, 
  selectedGroupId, 
  selectedGroupOUPath 
}) => {
  // 状態管理
  const [searchTerm, setSearchTerm] = useState<string>('');
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [usersPerPage] = useState<number>(10);
  const [filteredUsers, setFilteredUsers] = useState<IUser[]>([]);
  const [columnWidths, setColumnWidths] = useState<{[key: string]: number}>({
    displayName: 150,
    userPrincipalName: 200,
    mail: 180,
    companyName: 120,
    department: 120,
    id: 100
  });
  
  // 列幅調整のための状態
  const [resizingColumn, setResizingColumn] = useState<string | null>(null);
  const [startX, setStartX] = useState<number>(0);
  const [startWidth, setStartWidth] = useState<number>(0);
  const tableRef = useRef<HTMLTableElement>(null);

  // 検索条件が変わるたびにフィルター適用
  useEffect(() => {
    // 空の検索語の場合はすべてのユーザーを表示
    if (searchTerm.trim() === '') {
      setFilteredUsers(users);
      setCurrentPage(1);
      return;
    }

    // 検索条件に基づいてユーザーをフィルタリング
    const filtered = users.filter(user => 
      (user.displayName?.toLowerCase().includes(searchTerm.toLowerCase()) || 
       user.userPrincipalName?.toLowerCase().includes(searchTerm.toLowerCase()) || 
       user.mail?.toLowerCase().includes(searchTerm.toLowerCase()) ||
       user.companyName?.toLowerCase().includes(searchTerm.toLowerCase()) ||
       user.department?.toLowerCase().includes(searchTerm.toLowerCase()))
    );
    
    setFilteredUsers(filtered);
    setCurrentPage(1);
  }, [searchTerm, users]);

  // ページネーション処理
  const indexOfLastUser = currentPage * usersPerPage;
  const indexOfFirstUser = indexOfLastUser - usersPerPage;
  const currentUsers = filteredUsers.slice(indexOfFirstUser, indexOfLastUser);
  const totalPages = Math.max(1, Math.ceil(filteredUsers.length / usersPerPage));

  // 前のページへ
  const goToPreviousPage = () => {
    if (currentPage > 1) {
      setCurrentPage(currentPage - 1);
    }
  };

  // 次のページへ
  const goToNextPage = () => {
    if (currentPage < totalPages) {
      setCurrentPage(currentPage + 1);
    }
  };

  // 列の幅調整開始
  const handleResizeStart = (e: React.MouseEvent, columnName: string, initialWidth: number) => {
    e.preventDefault();
    setResizingColumn(columnName);
    setStartX(e.clientX);
    setStartWidth(initialWidth);
    
    // マウスの移動と解放のイベントをウィンドウに追加
    document.addEventListener('mousemove', handleResize);
    document.addEventListener('mouseup', handleResizeEnd);
  };

  // 列の幅調整中
  const handleResize = (e: MouseEvent) => {
    if (resizingColumn) {
      const diff = e.clientX - startX;
      const newWidth = Math.max(50, startWidth + diff); // 最小幅を50pxに設定
      
      setColumnWidths(prev => ({
        ...prev,
        [resizingColumn]: newWidth
      }));
    }
  };

  // 列の幅調整終了
  const handleResizeEnd = () => {
    setResizingColumn(null);
    // イベントリスナーを削除
    document.removeEventListener('mousemove', handleResize);
    document.removeEventListener('mouseup', handleResizeEnd);
  };

  // 表のヘッダーとデータをレンダリング
  const renderTableHeader = () => (
    <tr>
      <th style={{ width: columnWidths.displayName }}>
        表示名
        <div 
          className="resize-handle"
          onMouseDown={(e) => handleResizeStart(e, 'displayName', columnWidths.displayName)}
        />
      </th>
      <th style={{ width: columnWidths.userPrincipalName }}>
        UPN
        <div 
          className="resize-handle"
          onMouseDown={(e) => handleResizeStart(e, 'userPrincipalName', columnWidths.userPrincipalName)}
        />
      </th>
      <th style={{ width: columnWidths.mail }}>
        メール
        <div 
          className="resize-handle"
          onMouseDown={(e) => handleResizeStart(e, 'mail', columnWidths.mail)}
        />
      </th>
      <th style={{ width: columnWidths.companyName }}>
        会社名
        <div 
          className="resize-handle"
          onMouseDown={(e) => handleResizeStart(e, 'companyName', columnWidths.companyName)}
        />
      </th>
      <th style={{ width: columnWidths.department }}>
        部署
        <div 
          className="resize-handle"
          onMouseDown={(e) => handleResizeStart(e, 'department', columnWidths.department)}
        />
      </th>
      <th style={{ width: columnWidths.id }}>
        Object ID
        <div 
          className="resize-handle"
          onMouseDown={(e) => handleResizeStart(e, 'id', columnWidths.id)}
        />
      </th>
    </tr>
  );

  const renderTableContent = () => {
    if (isLoading) {
      return (
        <tr>
          <td colSpan={6} className="loading-message">ユーザー情報を読み込み中...</td>
        </tr>
      );
    }
    
    if (users.length === 0) {
      return (
        <tr>
          <td colSpan={6} className="empty-message">このOUには登録されているユーザーがありません</td>
        </tr>
      );
    }
    
    if (currentUsers.length === 0) {
      return (
        <tr>
          <td colSpan={6} className="empty-message">検索条件に一致するユーザーがありません</td>
        </tr>
      );
    }

    return currentUsers.map((user, index) => (
      <tr 
        key={user.id || index} 
        onContextMenu={(e) => onUserContextMenu(e, user)}
      >
        <td title={user.displayName}>{user.displayName || '(名前なし)'}</td>
        <td title={user.userPrincipalName}>{user.userPrincipalName || '-'}</td>
        <td title={user.mail}>{user.mail || '-'}</td>
        <td title={user.companyName}>{user.companyName || '-'}</td>
        <td title={user.department}>{user.department || '-'}</td>
        <td title={user.id}>{user.id || '-'}</td>
      </tr>
    ));
  };

  return (
    <div className="user-list-container">
      <div className="user-list-header">
        <h2>ユーザー一覧{selectedGroupName ? ` - ${selectedGroupName}` : ''}</h2>
        <div className="search-container">
          <input
            type="text"
            placeholder="ユーザー検索..."
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
          />
          <span className="search-count">{filteredUsers.length} ユーザー</span>
        </div>
      </div>

      <div className="table-container">
        <table ref={tableRef} className="user-table">
          <thead>
            {renderTableHeader()}
          </thead>
          <tbody>
            {renderTableContent()}
          </tbody>
        </table>
      </div>

      <div className="pagination">
        <button 
          onClick={goToPreviousPage} 
          disabled={currentPage === 1}
        >
          前へ
        </button>
        <span className="page-info">
          ページ {currentPage} / {totalPages}
        </span>
        <button 
          onClick={goToNextPage} 
          disabled={currentPage === totalPages}
        >
          次へ
        </button>
      </div>
    </div>
  );
};

export default UserList;
