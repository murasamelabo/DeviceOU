import React, { useState, useEffect, useRef } from 'react';
import type { IDevice } from '../types';

export interface DeviceListProps {
  devices: IDevice[];
  isLoading: boolean;
  onDeviceContextMenu: (e: React.MouseEvent, device: IDevice) => void;
  selectedGroupName?: string;
  selectedGroupId?: string;
  selectedGroupOUPath?: string;
  onImportDevices?: (deviceIds: string[], ouPath: string) => Promise<void>;
  schemaExtensionId?: string;
}

const DeviceList: React.FC<DeviceListProps> = ({ devices, isLoading, onDeviceContextMenu, selectedGroupName, selectedGroupId, selectedGroupOUPath, onImportDevices, schemaExtensionId }) => {
  // State management
  const [searchTerm, setSearchTerm] = useState<string>('');
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [devicesPerPage] = useState<number>(10);
  const [filteredDevices, setFilteredDevices] = useState<IDevice[]>([]);
  const [columnWidths, setColumnWidths] = useState<{[key: string]: number}>({
    name: 150,
    id: 150,
    os: 100,
    version: 100,
    manufacturer: 120,
    model: 120,
    date: 100
  });
  
  // State for column resizing
  const [resizingColumn, setResizingColumn] = useState<string | null>(null);
  const [startX, setStartX] = useState<number>(0);
  const [startWidth, setStartWidth] = useState<number>(0);
  const tableRef = useRef<HTMLTableElement>(null);

  // Apply filtering whenever the search term changes
  useEffect(() => {
  // If search term is empty show all devices
    if (searchTerm.trim() === '') {
      setFilteredDevices(devices);
      setCurrentPage(1);
      return;
    }

  // Filter devices by search criteria (display name or object ID)
    const filtered = devices.filter(device => 
      (device.displayName?.toLowerCase().includes(searchTerm.toLowerCase()) || 
      device.id?.toLowerCase().includes(searchTerm.toLowerCase()))
    );
    
    setFilteredDevices(filtered);
  setCurrentPage(1); // Reset to page 1 after filtering
  }, [searchTerm, devices]);

  // Pagination calculations
  const indexOfLastDevice = currentPage * devicesPerPage;
  const indexOfFirstDevice = indexOfLastDevice - devicesPerPage;
  const currentDevices = filteredDevices.slice(indexOfFirstDevice, indexOfLastDevice);
  const totalPages = Math.ceil(filteredDevices.length / devicesPerPage);

  // Page change handler
  const handlePageChange = (pageNumber: number) => {
    if (pageNumber < 1 || pageNumber > totalPages) return;
    setCurrentPage(pageNumber);
  };

  // Column resize handlers
  const handleResizeMouseDown = (e: React.MouseEvent, columnName: string) => {
    e.preventDefault();
    setResizingColumn(columnName);
    setStartX(e.clientX);
    setStartWidth(columnWidths[columnName]);
    
    document.addEventListener('mousemove', handleResizeMouseMove);
    document.addEventListener('mouseup', handleResizeMouseUp);
  };
  
  const handleResizeMouseMove = (e: MouseEvent) => {
    if (!resizingColumn) return;
    
    const diffX = e.clientX - startX;
  const newWidth = Math.max(50, startWidth + diffX); // Enforce minimum width 50px
    
    setColumnWidths(prevWidths => ({
      ...prevWidths,
      [resizingColumn]: newWidth
    }));
  };
  
  const handleResizeMouseUp = () => {
    setResizingColumn(null);
    document.removeEventListener('mousemove', handleResizeMouseMove);
    document.removeEventListener('mouseup', handleResizeMouseUp);
  };
  
  // CSV export handler
  const handleExport = () => {
    if (filteredDevices.length === 0) {
      window.alert('No devices to export.');
      return;
    }
    
  // CSV headers
    const headers = [
      'DeviceName',
      'DeviceID',
      'OS',
      'Version',
      'Manufacturer',
      'Model',
      'EnrollmentDate',
      'ObjectID'
    ];
    
  // Convert each device to a CSV row (quote values, escape quotes)
    const csvRows = filteredDevices.map(device => [
      device.displayName || '',
      device.deviceId || '',
      device.operatingSystem || '',
      device.operatingSystemVersion || '',
      device.manufacturer || '',
      device.model || '',
      device.enrolledDateTime ? new Date(device.enrolledDateTime).toLocaleDateString() : '',
      device.id || ''
    ].map(value => `"${value.replace(/"/g, '""')}"`).join(','));
    
  // Build CSV data
    const csvContent = [headers.join(','), ...csvRows].join('\n');
    
  // Create blob with BOM for Excel compatibility
    const blob = new Blob(['\uFEFF' + csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    
  // Create download link element
    const link = document.createElement('a');
    const now = new Date();
    const timestamp = now.toISOString().replace(/[:.]/g, '-').substring(0, 19);
    const groupName = selectedGroupName || 'unknown-group';
    link.download = `devices_${groupName}_${timestamp}.csv`;
    link.href = url;
    
  // Trigger download
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    
  // Revoke object URL (delayed)
    setTimeout(() => URL.revokeObjectURL(url), 100);
  };
  
  // CSV import handler
  const handleImport = () => {
    if (!selectedGroupId || !selectedGroupOUPath || !onImportDevices) {
      window.alert('No OU group selected or import feature unavailable.');
      return;
    }
    
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.csv';
    
    input.onchange = async (e: Event) => {
      const file = (e.target as HTMLInputElement).files?.[0];
      if (!file) return;
      
      const reader = new FileReader();
      reader.onload = async (event) => {
        try {
          const csvContent = event.target?.result as string;
          console.log('Loaded CSV file:', csvContent.substring(0, 200) + '...');
          
          // Remove BOM if present
          const content = csvContent.replace(/^\uFEFF/, '');
          
          // Parse CSV
          const lines = content.split('\n');
          
          // Extract and sanitize header row
          const headers = lines[0].split(',').map(header => 
            header.trim().replace(/^"(.*)"$/, '$1') // Strip surrounding quotes
          );
          
          // Locate ObjectID column
          const objectIdColumnIndex = headers.findIndex(header => 
            header.toLowerCase() === 'objectid'
          );
          
          if (objectIdColumnIndex === -1) {
            window.alert('Required column "ObjectID" not found in CSV.');
            return;
          }
          
          // Process data rows
          const deviceIds: string[] = [];
          
          for (let i = 1; i < lines.length; i++) {
            if (!lines[i].trim()) continue; // Skip empty lines
            
            const values = lines[i].split(',').map(value => 
              value.trim().replace(/^"(.*)"$/, '$1') // Strip surrounding quotes
            );
            
            if (values.length <= objectIdColumnIndex) continue;
            
            const objectId = values[objectIdColumnIndex];
            if (objectId) deviceIds.push(objectId);
          }
          
          console.log(`Found ${deviceIds.length} device IDs in CSV`);
          
          // Enforce import limit
          if (deviceIds.length > 20) {
            window.alert(`Up to 20 devices can be processed at once. Currently ${deviceIds.length} devices specified.`);
            return;
          }
          
          if (deviceIds.length === 0) {
            window.alert('No devices found to import.');
            return;
          }
          
      // Confirmation dialog
      if (window.confirm(`Assign ${deviceIds.length} devices to group "${selectedGroupName}"?`)) {
            try {
        // Perform import
              await onImportDevices(deviceIds, selectedGroupOUPath);
              
        // Success message
        window.alert(`Successfully assigned ${deviceIds.length} devices to group "${selectedGroupName}".`);
            } catch (importError) {
        console.error('Device import error:', importError);
        window.alert(`Error assigning devices: ${importError instanceof Error ? importError.message : String(importError)}`);
            }
          }
        } catch (error) {
      console.error('Failed to parse CSV:', error);
      window.alert('Failed to load CSV file. Please verify the file format.');
        }
      };
      
      reader.readAsText(file, 'UTF-8');
    };
    
    input.click();
  };
  
  // Render pagination controls
  const renderPagination = () => {
    if (totalPages <= 1) return null;

  // Build page list (show up to 5 pages centered around current page)
    let pages: number[] = [];
    const maxVisiblePages = 5;
    
    if (totalPages <= maxVisiblePages) {
  // Show all pages when total pages <= maxVisiblePages
      pages = Array.from({ length: totalPages }, (_, i) => i + 1);
    } else {
  // Center current page
      const leftOffset = Math.floor(maxVisiblePages / 2);
      let startPage = Math.max(1, currentPage - leftOffset);
      const endPage = Math.min(totalPages, startPage + maxVisiblePages - 1);
      
  // Adjust left edge when reaching end
      if (endPage - startPage < maxVisiblePages - 1) {
        startPage = Math.max(1, endPage - maxVisiblePages + 1);
      }
      
      pages = Array.from({ length: endPage - startPage + 1 }, (_, i) => startPage + i);
    }

    return (
      <div className="pagination">
        <button 
          onClick={() => handlePageChange(1)} 
          disabled={currentPage === 1}
          className="pagination-button"
        >
          &laquo;
        </button>
        <button 
          onClick={() => handlePageChange(currentPage - 1)} 
          disabled={currentPage === 1}
          className="pagination-button"
        >
          &lt;
        </button>

        {pages.map(page => (
          <button 
            key={page}
            onClick={() => handlePageChange(page)}
            className={`pagination-button ${currentPage === page ? 'active' : ''}`}
          >
            {page}
          </button>
        ))}

        <button 
          onClick={() => handlePageChange(currentPage + 1)} 
          disabled={currentPage === totalPages}
          className="pagination-button"
        >
          &gt;
        </button>
        <button 
          onClick={() => handlePageChange(totalPages)} 
          disabled={currentPage === totalPages}
          className="pagination-button"
        >
          &raquo;
        </button>
        
        <div className="pagination-info">
          {filteredDevices.length > 0 ? 
            `${indexOfFirstDevice + 1}-${Math.min(indexOfLastDevice, filteredDevices.length)} / ${filteredDevices.length} devices` :
            '0'
          }
        </div>
      </div>
    );
  };

  return (
    <div className="device-list-container">
      <div className="device-list-toolbar">
        <div className="search-box">
          <input
            type="text"
            placeholder="Search by device name or object ID"
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
            className="search-input"
          />
          {searchTerm && (
            <button 
              className="clear-search" 
              onClick={() => setSearchTerm('')}
              title="Clear search"
            >
              ✕
            </button>
          )}
        </div>
        
        <div className="device-list-buttons">
          <button 
            className="button button-small" 
            onClick={handleExport}
            disabled={isLoading || filteredDevices.length === 0}
            title="Export device list as CSV"
          >
            Export
          </button>
          <button 
            className="button button-small" 
            onClick={handleImport}
            disabled={isLoading}
            title="Import devices from CSV"
          >
            Import
          </button>
        </div>
      </div>

      {isLoading ? (
  <div className="loading">Loading device information...</div>
      ) : currentDevices.length > 0 ? (
        <>
          <div className="device-list">
            <table className="device-table" ref={tableRef}>
              <thead>
                <tr>
                  <th className="resizable-column" style={{width: `${columnWidths.name}px`}}>
                    Name
                    <div 
                      className="resize-handle" 
                      onMouseDown={(e) => handleResizeMouseDown(e, 'name')}
                    />
                  </th>
                  <th className="resizable-column" style={{width: `${columnWidths.id}px`}}>
                    Device ID
                    <div 
                      className="resize-handle" 
                      onMouseDown={(e) => handleResizeMouseDown(e, 'id')}
                    />
                  </th>
                  <th className="resizable-column" style={{width: `${columnWidths.os}px`}}>
                    OS
                    <div 
                      className="resize-handle" 
                      onMouseDown={(e) => handleResizeMouseDown(e, 'os')}
                    />
                  </th>
                  <th className="resizable-column" style={{width: `${columnWidths.version}px`}}>
                    Version
                    <div 
                      className="resize-handle" 
                      onMouseDown={(e) => handleResizeMouseDown(e, 'version')}
                    />
                  </th>
                  <th className="resizable-column" style={{width: `${columnWidths.manufacturer}px`}}>
                    Manufacturer
                    <div 
                      className="resize-handle" 
                      onMouseDown={(e) => handleResizeMouseDown(e, 'manufacturer')}
                    />
                  </th>
                  <th className="resizable-column" style={{width: `${columnWidths.model}px`}}>
                    Model
                    <div 
                      className="resize-handle" 
                      onMouseDown={(e) => handleResizeMouseDown(e, 'model')}
                    />
                  </th>
                  <th className="resizable-column" style={{width: `${columnWidths.date}px`}}>
                    Enrollment Date
                    <div 
                      className="resize-handle" 
                      onMouseDown={(e) => handleResizeMouseDown(e, 'date')}
                    />
                  </th>
                </tr>
              </thead>
              <tbody>
                {currentDevices.map(device => (
                  <tr 
                    key={device.id} 
                    className="device-item"
                    onContextMenu={(e) => onDeviceContextMenu(e, device)}
                  >
                    <td style={{width: `${columnWidths.name}px`}}>{device.displayName}</td>
                    <td style={{width: `${columnWidths.id}px`}}>{device.deviceId || '-'}</td>
                    <td style={{width: `${columnWidths.os}px`}}>{device.operatingSystem || '-'}</td>
                    <td style={{width: `${columnWidths.version}px`}}>{device.operatingSystemVersion || '-'}</td>
                    <td style={{width: `${columnWidths.manufacturer}px`}}>{device.manufacturer || '-'}</td>
                    <td style={{width: `${columnWidths.model}px`}}>{device.model || '-'}</td>
                    <td style={{width: `${columnWidths.date}px`}}>{device.enrolledDateTime ? 
                      new Date(device.enrolledDateTime).toLocaleDateString() : 
                      '-'}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          
          {renderPagination()}
        </>
      ) : (
        <div className="no-devices">
          {searchTerm ? 
            'No devices match the search criteria.' : 
            'No devices in this OU.'
          }
        </div>
      )}
    </div>
  );
};

export default DeviceList;
