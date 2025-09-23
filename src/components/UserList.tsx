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
  // State management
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
  
  // Column resizing state
  const [resizingColumn, setResizingColumn] = useState<string | null>(null);
  const [startX, setStartX] = useState<number>(0);
  const [startWidth, setStartWidth] = useState<number>(0);
  const tableRef = useRef<HTMLTableElement>(null);

  // Apply filter each time the search term changes
  useEffect(() => {
  // Show all users if search term is empty
    if (searchTerm.trim() === '') {
      setFilteredUsers(users);
      setCurrentPage(1);
      return;
    }

  // Filter users based on search term across multiple fields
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

  // Pagination calculations
  const indexOfLastUser = currentPage * usersPerPage;
  const indexOfFirstUser = indexOfLastUser - usersPerPage;
  const currentUsers = filteredUsers.slice(indexOfFirstUser, indexOfLastUser);
  const totalPages = Math.max(1, Math.ceil(filteredUsers.length / usersPerPage));

  // Go to previous page
  const goToPreviousPage = () => {
    if (currentPage > 1) {
      setCurrentPage(currentPage - 1);
    }
  };

  // Go to next page
  const goToNextPage = () => {
    if (currentPage < totalPages) {
      setCurrentPage(currentPage + 1);
    }
  };

  // Begin column resize
  const handleResizeStart = (e: React.MouseEvent, columnName: string, initialWidth: number) => {
    e.preventDefault();
    setResizingColumn(columnName);
    setStartX(e.clientX);
    setStartWidth(initialWidth);
    
  // Attach mouse move/up listeners to window
    document.addEventListener('mousemove', handleResize);
    document.addEventListener('mouseup', handleResizeEnd);
  };

  // Column resizing in progress
  const handleResize = (e: MouseEvent) => {
    if (resizingColumn) {
      const diff = e.clientX - startX;
  const newWidth = Math.max(50, startWidth + diff); // Enforce 50px minimum width
      
      setColumnWidths(prev => ({
        ...prev,
        [resizingColumn]: newWidth
      }));
    }
  };

  // End column resize
  const handleResizeEnd = () => {
    setResizingColumn(null);
  // Remove listeners
    document.removeEventListener('mousemove', handleResize);
    document.removeEventListener('mouseup', handleResizeEnd);
  };

  // Render table header row
  const renderTableHeader = () => (
    <tr>
      <th style={{ width: columnWidths.displayName }}>
  Display Name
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
  Mail
        <div 
          className="resize-handle"
          onMouseDown={(e) => handleResizeStart(e, 'mail', columnWidths.mail)}
        />
      </th>
      <th style={{ width: columnWidths.companyName }}>
  Company
        <div 
          className="resize-handle"
          onMouseDown={(e) => handleResizeStart(e, 'companyName', columnWidths.companyName)}
        />
      </th>
      <th style={{ width: columnWidths.department }}>
  Department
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
          <td colSpan={6} className="loading-message">Loading user information...</td>
        </tr>
      );
    }
    
    if (users.length === 0) {
      return (
        <tr>
          <td colSpan={6} className="empty-message">No users registered in this OU.</td>
        </tr>
      );
    }
    
    if (currentUsers.length === 0) {
      return (
        <tr>
          <td colSpan={6} className="empty-message">No users match the search criteria.</td>
        </tr>
      );
    }

    return currentUsers.map((user, index) => (
      <tr 
        key={user.id || index} 
        onContextMenu={(e) => onUserContextMenu(e, user)}
      >
  <td title={user.displayName}>{user.displayName || '(No name)'}</td>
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
  <h2>User List{selectedGroupName ? ` - ${selectedGroupName}` : ''}</h2>
        <div className="search-container">
          <input
            type="text"
            placeholder="Search users..."
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
          />
          <span className="search-count">{filteredUsers.length} users</span>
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
          Prev
        </button>
        <span className="page-info">
          Page {currentPage} / {totalPages}
        </span>
        <button 
          onClick={goToNextPage} 
          disabled={currentPage === totalPages}
        >
          Next
        </button>
      </div>
    </div>
  );
};

export default UserList;
