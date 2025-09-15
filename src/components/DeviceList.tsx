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
  // 状態管理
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
  
  // 列幅調整のための状態
  const [resizingColumn, setResizingColumn] = useState<string | null>(null);
  const [startX, setStartX] = useState<number>(0);
  const [startWidth, setStartWidth] = useState<number>(0);
  const tableRef = useRef<HTMLTableElement>(null);

  // 検索条件が変わるたびにフィルター適用
  useEffect(() => {
    // 空の検索語の場合はすべてのデバイスを表示
    if (searchTerm.trim() === '') {
      setFilteredDevices(devices);
      setCurrentPage(1);
      return;
    }

    // 検索条件に基づいてデバイスをフィルタリング
    const filtered = devices.filter(device => 
      (device.displayName?.toLowerCase().includes(searchTerm.toLowerCase()) || 
      device.id?.toLowerCase().includes(searchTerm.toLowerCase()))
    );
    
    setFilteredDevices(filtered);
    setCurrentPage(1); // フィルタリングした時は1ページ目に戻る
  }, [searchTerm, devices]);

  // ページングのための処理
  const indexOfLastDevice = currentPage * devicesPerPage;
  const indexOfFirstDevice = indexOfLastDevice - devicesPerPage;
  const currentDevices = filteredDevices.slice(indexOfFirstDevice, indexOfLastDevice);
  const totalPages = Math.ceil(filteredDevices.length / devicesPerPage);

  // ページ変更処理
  const handlePageChange = (pageNumber: number) => {
    if (pageNumber < 1 || pageNumber > totalPages) return;
    setCurrentPage(pageNumber);
  };

  // 列幅調整の処理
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
    const newWidth = Math.max(50, startWidth + diffX); // 最小幅を50pxに制限
    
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
  
  // CSVエクスポートの処理
  const handleExport = () => {
    if (filteredDevices.length === 0) {
      window.alert('エクスポートするデバイスがありません。');
      return;
    }
    
    // CSVヘッダー (英語表記)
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
    
    // デバイスデータをCSV行に変換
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
    
    // CSVデータの作成
    const csvContent = [headers.join(','), ...csvRows].join('\n');
    
    // BOMを含めたCSVファイルの作成
    const blob = new Blob(['\uFEFF' + csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    
    // ダウンロードリンクの作成
    const link = document.createElement('a');
    const now = new Date();
    const timestamp = now.toISOString().replace(/[:.]/g, '-').substring(0, 19);
    const groupName = selectedGroupName || 'unknown-group';
    link.download = `devices_${groupName}_${timestamp}.csv`;
    link.href = url;
    
    // クリックしてダウンロード
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    
    // URLの解放
    setTimeout(() => URL.revokeObjectURL(url), 100);
  };
  
  // CSVインポートの処理
  const handleImport = () => {
    if (!selectedGroupId || !selectedGroupOUPath || !onImportDevices) {
      window.alert('OUグループが選択されていないか、インポート機能が利用できません。');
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
          console.log('CSVファイルを読み込みました:', csvContent.substring(0, 200) + '...');
          
          // BOMの削除
          const content = csvContent.replace(/^\uFEFF/, '');
          
          // CSVをパースする
          const lines = content.split('\n');
          
          // ヘッダー行を取得して確認
          const headers = lines[0].split(',').map(header => 
            header.trim().replace(/^"(.*)"$/, '$1') // ダブルクォート処理
          );
          
          // ObjectID列のインデックスを検索
          const objectIdColumnIndex = headers.findIndex(header => 
            header.toLowerCase() === 'objectid'
          );
          
          if (objectIdColumnIndex === -1) {
            window.alert('CSVファイルに必須列 "ObjectID" が見つかりません。');
            return;
          }
          
          // データ行を処理
          const deviceIds: string[] = [];
          
          for (let i = 1; i < lines.length; i++) {
            if (!lines[i].trim()) continue; // 空行はスキップ
            
            const values = lines[i].split(',').map(value => 
              value.trim().replace(/^"(.*)"$/, '$1') // ダブルクォート処理
            );
            
            if (values.length <= objectIdColumnIndex) continue;
            
            const objectId = values[objectIdColumnIndex];
            if (objectId) deviceIds.push(objectId);
          }
          
          console.log(`CSV から ${deviceIds.length} 個のデバイスIDが見つかりました`);
          
          // 上限チェック
          if (deviceIds.length > 20) {
            window.alert(`一度に処理できるデバイスは最大20台です。現在 ${deviceIds.length} 台のデバイスが指定されています。`);
            return;
          }
          
          if (deviceIds.length === 0) {
            window.alert('インポートするデバイスが見つかりませんでした。');
            return;
          }
          
          // 確認ダイアログ
          if (window.confirm(`${deviceIds.length} 台のデバイスを "${selectedGroupName}" グループに割り当てますか？`)) {
            try {
              // インポート処理を実行
              await onImportDevices(deviceIds, selectedGroupOUPath);
              
              // 成功メッセージ
              window.alert(`${deviceIds.length} 台のデバイスを "${selectedGroupName}" グループに正常に割り当てました。`);
            } catch (importError) {
              console.error('デバイスインポートエラー:', importError);
              window.alert(`デバイスの割り当て中にエラーが発生しました: ${importError instanceof Error ? importError.message : String(importError)}`);
            }
          }
        } catch (error) {
          console.error('CSVの解析に失敗しました:', error);
          window.alert('CSVファイルの読み込みに失敗しました。ファイル形式を確認してください。');
        }
      };
      
      reader.readAsText(file, 'UTF-8');
    };
    
    input.click();
  };
  
  // ページネーションコントロールをレンダリング
  const renderPagination = () => {
    if (totalPages <= 1) return null;

    // ページネーション用の配列を生成
    // 最大5ページ分表示し、現在のページを中心に表示
    let pages: number[] = [];
    const maxVisiblePages = 5;
    
    if (totalPages <= maxVisiblePages) {
      // 合計ページが5以下の場合はすべてのページを表示
      pages = Array.from({ length: totalPages }, (_, i) => i + 1);
    } else {
      // 中央に現在のページを配置する
      const leftOffset = Math.floor(maxVisiblePages / 2);
      let startPage = Math.max(1, currentPage - leftOffset);
      const endPage = Math.min(totalPages, startPage + maxVisiblePages - 1);
      
      // 右端に達した場合は左側を調整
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
            `${indexOfFirstDevice + 1}-${Math.min(indexOfLastDevice, filteredDevices.length)} / ${filteredDevices.length}件` :
            '0件'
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
            placeholder="デバイス名またはオブジェクトIDで検索"
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
            className="search-input"
          />
          {searchTerm && (
            <button 
              className="clear-search" 
              onClick={() => setSearchTerm('')}
              title="検索をクリア"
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
            title="デバイス一覧をCSVでエクスポート"
          >
            エクスポート
          </button>
          <button 
            className="button button-small" 
            onClick={handleImport}
            disabled={isLoading}
            title="CSVからデバイスをインポート"
          >
            インポート
          </button>
        </div>
      </div>

      {isLoading ? (
        <div className="loading">デバイス情報を読み込み中...</div>
      ) : currentDevices.length > 0 ? (
        <>
          <div className="device-list">
            <table className="device-table" ref={tableRef}>
              <thead>
                <tr>
                  <th className="resizable-column" style={{width: `${columnWidths.name}px`}}>
                    名前
                    <div 
                      className="resize-handle" 
                      onMouseDown={(e) => handleResizeMouseDown(e, 'name')}
                    />
                  </th>
                  <th className="resizable-column" style={{width: `${columnWidths.id}px`}}>
                    デバイスID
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
                    バージョン
                    <div 
                      className="resize-handle" 
                      onMouseDown={(e) => handleResizeMouseDown(e, 'version')}
                    />
                  </th>
                  <th className="resizable-column" style={{width: `${columnWidths.manufacturer}px`}}>
                    製造元
                    <div 
                      className="resize-handle" 
                      onMouseDown={(e) => handleResizeMouseDown(e, 'manufacturer')}
                    />
                  </th>
                  <th className="resizable-column" style={{width: `${columnWidths.model}px`}}>
                    モデル
                    <div 
                      className="resize-handle" 
                      onMouseDown={(e) => handleResizeMouseDown(e, 'model')}
                    />
                  </th>
                  <th className="resizable-column" style={{width: `${columnWidths.date}px`}}>
                    登録日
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
            '検索条件に一致するデバイスがありません。' : 
            'このOUにデバイスはありません。'
          }
        </div>
      )}
    </div>
  );
};

export default DeviceList;
