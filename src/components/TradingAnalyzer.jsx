import React, { useState } from 'react';
import { BarChart, Bar, LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer } from 'recharts';
import { Upload, Download, Loader2, ChevronDown, ChevronRight } from 'lucide-react';
import * as XLSX from 'xlsx';

export default function TradingAnalyzer() {
  const [data, setData] = useState(null);
  const [summaryData, setSummaryData] = useState(null);
  const [timelineData, setTimelineData] = useState(null);
  const [acctSizeTimelineData, setAcctSizeTimelineData] = useState(null);
  const [isDragging, setIsDragging] = useState(false);
  const [isProcessing, setIsProcessing] = useState(false);
  const [expandedCommissionRows, setExpandedCommissionRows] = useState(new Set());
  const [expandedPLRows, setExpandedPLRows] = useState(new Set());

  const processExcelFile = (file) => {
    setIsProcessing(true);
    const reader = new FileReader();
    
    reader.onload = (e) => {
      try {
        const workbook = XLSX.read(e.target.result, { type: 'binary' });
        const tradesSheet = workbook.Sheets['trades'];
        
        if (!tradesSheet) {
          alert('No "trades" tab found in the Excel file');
          setIsProcessing(false);
          return;
        }
        
        const jsonData = XLSX.utils.sheet_to_json(tradesSheet, { header: 1 });
        
        // Column indices
        const dateIdx = 1; // Column B
        const acctSizeIdx = 8; // Column I
        const symbolIdx = 10; // Column K (Instrument)
        const positionEffectIdx = 21; // Column V
        const commissionIdx = 22; // Column W
        const tradePLIdx = 23; // Column X
        
        // Process data
        const processedRows = [];
        for (let i = 1; i < jsonData.length; i++) {
          const row = jsonData[i];
          
          if (row[positionEffectIdx] === 'Opening' || !row[acctSizeIdx]) {
            continue;
          }
          
          processedRows.push({
            date: row[dateIdx],
            acctSize: row[acctSizeIdx],
            symbol: row[symbolIdx],
            positionEffect: row[positionEffectIdx],
            commission: parseFloat(row[commissionIdx]) || 0,
            tradePL: parseFloat(row[tradePLIdx]) || 0
          });
        }
        
        // Calculate summary by AcctSize
        const summary = {};
        processedRows.forEach(row => {
          if (!summary[row.acctSize]) {
            summary[row.acctSize] = {
              acctSize: row.acctSize,
              totalCommission: 0,
              totalTradePL: 0
            };
          }
          summary[row.acctSize].totalCommission += row.commission;
          summary[row.acctSize].totalTradePL += row.tradePL;
        });
        
        const summaryArray = Object.values(summary);
        summaryArray.forEach(item => {
          const absCommission = Math.abs(item.totalCommission);
          const absPL = Math.abs(item.totalTradePL);
          const absTotal = absCommission + absPL;
          
          item.commissionPct = (absCommission / absTotal * 100).toFixed(2);
          item.tradePLPct = (absPL / absTotal * 100).toFixed(2);
        });
        
        // Prepare overall timeline data
        const timelineMap = {};
        processedRows.forEach(row => {
          let dateObj;
          if (typeof row.date === 'number') {
            const excelEpoch = new Date(1899, 11, 30);
            dateObj = new Date(excelEpoch.getTime() + row.date * 86400000);
          } else {
            dateObj = new Date(row.date);
          }
          
          const dateStr = dateObj.toLocaleDateString('en-US', { 
            month: '2-digit', 
            day: '2-digit', 
            year: 'numeric' 
          });
          
          if (!timelineMap[dateStr]) {
            timelineMap[dateStr] = {
              date: dateStr,
              commission: 0,
              tradePL: 0
            };
          }
          timelineMap[dateStr].commission += row.commission;
          timelineMap[dateStr].tradePL += row.tradePL;
        });
        
        const timelineArray = Object.values(timelineMap).sort((a, b) => 
          new Date(a.date) - new Date(b.date)
        );
        
        timelineArray.forEach(item => {
          item.totalPL = item.commission + item.tradePL;
        });
        
        // Prepare account size timeline data
        const acctSizes = [...new Set(processedRows.map(r => r.acctSize))].sort((a, b) => a - b);
        const acctTimelineMap = {};
        
        processedRows.forEach(row => {
          let dateObj;
          if (typeof row.date === 'number') {
            const excelEpoch = new Date(1899, 11, 30);
            dateObj = new Date(excelEpoch.getTime() + row.date * 86400000);
          } else {
            dateObj = new Date(row.date);
          }
          
          const dateStr = dateObj.toLocaleDateString('en-US', { 
            month: '2-digit', 
            day: '2-digit', 
            year: 'numeric' 
          });
          
          if (!acctTimelineMap[dateStr]) {
            acctTimelineMap[dateStr] = { date: dateStr };
            acctSizes.forEach(size => {
              acctTimelineMap[dateStr][`size_${size}`] = 0;
            });
          }
          
          acctTimelineMap[dateStr][`size_${row.acctSize}`] += row.commission + row.tradePL;
        });
        
        const acctTimelineArray = Object.values(acctTimelineMap).sort((a, b) => 
          new Date(a.date) - new Date(b.date)
        );
        
        console.log('Account sizes:', acctSizes);
        console.log('First 3 data points:', acctTimelineArray.slice(0, 3));
        
        // Calculate symbol rankings
        const symbolStats = {};
        const symbolByAcctSize = {};
        
        processedRows.forEach(row => {
          if (!row.symbol) return;
          
          // Overall symbol stats
          if (!symbolStats[row.symbol]) {
            symbolStats[row.symbol] = {
              symbol: row.symbol,
              totalCommission: 0,
              totalPL: 0
            };
          }
          symbolStats[row.symbol].totalCommission += Math.abs(row.commission);
          symbolStats[row.symbol].totalPL += row.tradePL;
          
          // By account size
          if (!symbolByAcctSize[row.symbol]) {
            symbolByAcctSize[row.symbol] = {};
          }
          if (!symbolByAcctSize[row.symbol][row.acctSize]) {
            symbolByAcctSize[row.symbol][row.acctSize] = {
              acctSize: row.acctSize,
              commission: 0,
              pl: 0
            };
          }
          symbolByAcctSize[row.symbol][row.acctSize].commission += Math.abs(row.commission);
          symbolByAcctSize[row.symbol][row.acctSize].pl += row.tradePL;
        });
        
        const symbolArray = Object.values(symbolStats);
        
        // Calculate grand totals for percentages
        const grandTotalCommission = symbolArray.reduce((sum, item) => sum + item.totalCommission, 0);
        const grandTotalPL = symbolArray.reduce((sum, item) => sum + item.totalPL, 0);
        
        // Add percentages and account size breakdown to each symbol
        symbolArray.forEach(item => {
          item.commissionPct = (item.totalCommission / grandTotalCommission * 100);
          item.plPct = (item.totalPL / grandTotalPL * 100);
          item.byAcctSize = Object.values(symbolByAcctSize[item.symbol] || {}).sort((a, b) => a.acctSize - b.acctSize);
        });
        
        // Top 10 by commission
        const topCommissionSymbols = [...symbolArray]
          .sort((a, b) => b.totalCommission - a.totalCommission)
          .slice(0, 10);
        
        // Top 10 by most negative P&L
        const topNegativePLSymbols = [...symbolArray]
          .sort((a, b) => a.totalPL - b.totalPL)
          .slice(0, 10);
        
        // Top 10 by commission percentage
        const topCommissionPctSymbols = [...symbolArray]
          .sort((a, b) => b.commissionPct - a.commissionPct)
          .slice(0, 10);
        
        // Top 10 by negative P&L percentage
        const topNegativePLPctSymbols = [...symbolArray]
          .sort((a, b) => a.plPct - b.plPct)
          .slice(0, 10);
        
        setSummaryData(summaryArray);
        setTimelineData(timelineArray);
        setAcctSizeTimelineData({ data: acctTimelineArray, sizes: acctSizes });
        setData({
          rows: processedRows,
          topCommissionSymbols,
          topNegativePLSymbols,
          topCommissionPctSymbols,
          topNegativePLPctSymbols
        });
        setIsProcessing(false);
        
      } catch (error) {
        console.error('Error processing file:', error);
        alert('Error processing file. Please make sure it is a valid Excel file.');
        setIsProcessing(false);
      }
    };
    
    reader.readAsBinaryString(file);
  };

  const handleFileUpload = (e) => {
    const file = e.target.files[0];
    if (file) {
      processExcelFile(file);
    }
  };

  const handleDrop = (e) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files[0];
    if (file) {
      processExcelFile(file);
    }
  };

  const handleDragOver = (e) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const handleDragLeave = () => {
    setIsDragging(false);
  };

  const formatCurrency = (value) => {
    return new Intl.NumberFormat('en-US', {
      style: 'currency',
      currency: 'USD'
    }).format(value);
  };

  const toggleCommissionRow = (idx) => {
    const newExpanded = new Set(expandedCommissionRows);
    if (newExpanded.has(idx)) {
      newExpanded.delete(idx);
    } else {
      newExpanded.add(idx);
    }
    setExpandedCommissionRows(newExpanded);
  };

  const togglePLRow = (idx) => {
    const newExpanded = new Set(expandedPLRows);
    if (newExpanded.has(idx)) {
      newExpanded.delete(idx);
    } else {
      newExpanded.add(idx);
    }
    setExpandedPLRows(newExpanded);
  };

  const downloadSummaryTable = () => {
    const exportData = summaryData.map(row => ({
      'Account Size': row.acctSize,
      'Total Commission': row.totalCommission,
      'Total Trade P&L': row.totalTradePL,
      'Commission %': row.commissionPct + '%',
      'Trade P&L %': row.tradePLPct + '%'
    }));
    
    const totalComm = summaryData.reduce((sum, r) => sum + r.totalCommission, 0);
    const totalPL = summaryData.reduce((sum, r) => sum + r.totalTradePL, 0);
    const totalCommAbs = Math.abs(totalComm);
    const totalPLAbs = Math.abs(totalPL);
    
    exportData.push({
      'Account Size': 'Total',
      'Total Commission': totalComm,
      'Total Trade P&L': totalPL,
      'Commission %': ((totalCommAbs / (totalCommAbs + totalPLAbs)) * 100).toFixed(2) + '%',
      'Trade P&L %': ((totalPLAbs / (totalCommAbs + totalPLAbs)) * 100).toFixed(2) + '%'
    });
    
    const ws = XLSX.utils.json_to_sheet(exportData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Summary by Account Size');
    
    XLSX.writeFile(wb, 'trading_summary_by_account_size.xlsx');
  };

  return (
    <div className="min-h-screen bg-gray-900 text-gray-100 p-8">
      <div className="max-w-7xl mx-auto">
        <h1 className="text-3xl font-bold mb-2 text-white">Trading P&L Commission Analyzer</h1>
        <p className="text-gray-400 mb-8">Upload your trading data to analyze commission vs P&L attribution</p>
        
        {isProcessing ? (
          <div className="flex flex-col items-center justify-center py-20">
            <Loader2 className="h-16 w-16 text-blue-500 animate-spin mb-4" />
            <p className="text-gray-300 text-lg">Processing your data...</p>
          </div>
        ) : !data ? (
          <div
            className={`border-2 border-dashed rounded-lg p-12 text-center transition-colors ${
              isDragging ? 'border-blue-500 bg-blue-500/10' : 'border-gray-600 bg-gray-800'
            }`}
            onDrop={handleDrop}
            onDragOver={handleDragOver}
            onDragLeave={handleDragLeave}
          >
            <Upload className="mx-auto h-12 w-12 text-gray-400 mb-4" />
            <p className="text-lg mb-2 text-gray-300">Drop your Excel file here or click to browse</p>
            <p className="text-sm text-gray-500 mb-4">Excel file with "trades" and "acct_info" tabs</p>
            <input
              type="file"
              accept=".xlsx,.xls"
              onChange={handleFileUpload}
              className="hidden"
              id="file-upload"
            />
            <label
              htmlFor="file-upload"
              className="inline-block px-6 py-3 bg-blue-600 hover:bg-blue-700 text-white rounded-lg cursor-pointer transition-colors"
            >
              Select File
            </label>
          </div>
        ) : (
          <div className="space-y-8">
            <div className="bg-gray-800 rounded-lg p-6">
              <div className="flex justify-between items-center mb-4">
                <h2 className="text-xl font-semibold text-white">Summary by Account Size</h2>
                <button
                  onClick={downloadSummaryTable}
                  className="flex items-center gap-2 px-4 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-lg transition-colors"
                >
                  <Download className="h-4 w-4" />
                  Download Table
                </button>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full">
                  <thead>
                    <tr className="border-b border-gray-700">
                      <th className="text-left py-3 px-4 text-gray-300">Account Size</th>
                      <th className="text-right py-3 px-4 text-gray-300">Total Commission</th>
                      <th className="text-right py-3 px-4 text-gray-300">Total Trade P&L</th>
                      <th className="text-right py-3 px-4 text-gray-300">Commission %</th>
                      <th className="text-right py-3 px-4 text-gray-300">Trade P&L %</th>
                    </tr>
                  </thead>
                  <tbody>
                    {summaryData.map((row, idx) => (
                      <tr key={idx} className="border-b border-gray-700 hover:bg-gray-750">
                        <td className="py-3 px-4 text-white">{row.acctSize}</td>
                        <td className={`text-right py-3 px-4 ${row.totalCommission < 0 ? 'text-red-400' : 'text-green-400'}`}>
                          {formatCurrency(row.totalCommission)}
                        </td>
                        <td className={`text-right py-3 px-4 ${row.totalTradePL < 0 ? 'text-red-400' : 'text-green-400'}`}>
                          {formatCurrency(row.totalTradePL)}
                        </td>
                        <td className="text-right py-3 px-4 text-gray-300">{row.commissionPct}%</td>
                        <td className="text-right py-3 px-4 text-gray-300">{row.tradePLPct}%</td>
                      </tr>
                    ))}
                    <tr className="border-t-2 border-gray-600 font-semibold">
                      <td className="py-3 px-4 text-white">Total</td>
                      <td className={`text-right py-3 px-4 ${summaryData.reduce((sum, r) => sum + r.totalCommission, 0) < 0 ? 'text-red-400' : 'text-green-400'}`}>
                        {formatCurrency(summaryData.reduce((sum, r) => sum + r.totalCommission, 0))}
                      </td>
                      <td className={`text-right py-3 px-4 ${summaryData.reduce((sum, r) => sum + r.totalTradePL, 0) < 0 ? 'text-red-400' : 'text-green-400'}`}>
                        {formatCurrency(summaryData.reduce((sum, r) => sum + r.totalTradePL, 0))}
                      </td>
                      <td className="text-right py-3 px-4 text-gray-300">
                        {(() => {
                          const totalComm = Math.abs(summaryData.reduce((sum, r) => sum + r.totalCommission, 0));
                          const totalPL = Math.abs(summaryData.reduce((sum, r) => sum + r.totalTradePL, 0));
                          return ((totalComm / (totalComm + totalPL)) * 100).toFixed(2);
                        })()}%
                      </td>
                      <td className="text-right py-3 px-4 text-gray-300">
                        {(() => {
                          const totalComm = Math.abs(summaryData.reduce((sum, r) => sum + r.totalCommission, 0));
                          const totalPL = Math.abs(summaryData.reduce((sum, r) => sum + r.totalTradePL, 0));
                          return ((totalPL / (totalComm + totalPL)) * 100).toFixed(2);
                        })()}%
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>

            <div className="bg-gray-800 rounded-lg p-6">
              <h2 className="text-xl font-semibold mb-4 text-white">Commission vs P&L Over Time</h2>
              <ResponsiveContainer width="100%" height={400}>
                <LineChart data={timelineData}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#374151" />
                  <XAxis 
                    dataKey="date" 
                    stroke="#9CA3AF"
                    tick={{ fill: '#9CA3AF' }}
                  />
                  <YAxis 
                    stroke="#9CA3AF"
                    tick={{ fill: '#9CA3AF' }}
                    tickFormatter={(value) => `$${value.toFixed(0)}`}
                  />
                  <Tooltip 
                    contentStyle={{ 
                      backgroundColor: '#1F2937', 
                      border: '1px solid #374151',
                      borderRadius: '8px'
                    }}
                    labelStyle={{ color: '#F3F4F6' }}
                    formatter={(value) => formatCurrency(value)}
                  />
                  <Legend wrapperStyle={{ color: '#9CA3AF' }} />
                  <Line 
                    type="monotone" 
                    dataKey="commission" 
                    stroke="#F59E0B" 
                    strokeWidth={2}
                    name="Commission"
                    dot={false}
                  />
                  <Line 
                    type="monotone" 
                    dataKey="tradePL" 
                    stroke="#3B82F6" 
                    strokeWidth={2}
                    name="Trade P&L"
                    dot={false}
                  />
                  <Line 
                    type="monotone" 
                    dataKey="totalPL" 
                    stroke="#8B5CF6" 
                    strokeWidth={2}
                    name="Total P&L"
                    dot={false}
                  />
                </LineChart>
              </ResponsiveContainer>
            </div>

            <div className="bg-gray-800 rounded-lg p-6">
              <h2 className="text-xl font-semibold mb-4 text-white">Daily P&L by Account Size</h2>
              {acctSizeTimelineData && (
                <ResponsiveContainer width="100%" height={400}>
                  <LineChart data={acctSizeTimelineData.data}>
                    <CartesianGrid strokeDasharray="3 3" stroke="#374151" />
                    <XAxis 
                      dataKey="date" 
                      stroke="#9CA3AF"
                      tick={{ fill: '#9CA3AF', fontSize: 12 }}
                    />
                    <YAxis 
                      stroke="#9CA3AF"
                      tick={{ fill: '#9CA3AF' }}
                      tickFormatter={(value) => `$${value.toFixed(0)}`}
                    />
                    <Tooltip 
                      contentStyle={{ 
                        backgroundColor: '#1F2937', 
                        border: '1px solid #374151',
                        borderRadius: '8px'
                      }}
                      labelStyle={{ color: '#F3F4F6' }}
                      formatter={(value, name) => [formatCurrency(value), name.replace('size_', 'Account ')]}
                    />
                    <Legend 
                      wrapperStyle={{ color: '#9CA3AF' }}
                      formatter={(value) => value.replace('size_', 'Acct ')}
                    />
                    {acctSizeTimelineData.sizes.map((size, idx) => {
                      const colors = ['#8B5CF6', '#EC4899', '#10B981', '#F59E0B', '#3B82F6', '#EF4444'];
                      return (
                        <Line 
                          key={size}
                          type="monotone" 
                          dataKey={`size_${size}`}
                          stroke={colors[idx % colors.length]} 
                          strokeWidth={2}
                          name={`size_${size}`}
                          dot={false}
                        />
                      );
                    })}
                  </LineChart>
                </ResponsiveContainer>
              )}
            </div>

            <div className="bg-gray-800 rounded-lg p-6">
              <h2 className="text-xl font-semibold mb-4 text-white">Top 10 Symbols Analysis</h2>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                <div>
                  <h3 className="text-lg font-medium mb-3 text-gray-300">Top 10 by Commission Usage</h3>
                  <div className="overflow-x-auto">
                    <table className="w-full">
                      <thead>
                        <tr className="border-b border-gray-700">
                          <th className="w-8"></th>
                          <th className="text-left py-2 px-3 text-gray-400 text-sm">Rank</th>
                          <th className="text-left py-2 px-3 text-gray-400 text-sm">Symbol</th>
                          <th className="text-right py-2 px-3 text-gray-400 text-sm">Commission</th>
                          <th className="text-right py-2 px-3 text-gray-400 text-sm">% of Total</th>
                        </tr>
                      </thead>
                      <tbody>
                        {data.topCommissionSymbols.map((item, idx) => (
                          <React.Fragment key={idx}>
                            <tr className="border-b border-gray-700 hover:bg-gray-750 cursor-pointer" onClick={() => toggleCommissionRow(idx)}>
                              <td className="py-2 px-2">
                                {expandedCommissionRows.has(idx) ? (
                                  <ChevronDown className="h-4 w-4 text-gray-400" />
                                ) : (
                                  <ChevronRight className="h-4 w-4 text-gray-400" />
                                )}
                              </td>
                              <td className="py-2 px-3 text-gray-300">{idx + 1}</td>
                              <td className="py-2 px-3 text-white font-medium">{item.symbol}</td>
                              <td className="text-right py-2 px-3 text-orange-400">
                                {formatCurrency(item.totalCommission)}
                              </td>
                              <td className="text-right py-2 px-3 text-gray-300">
                                {item.commissionPct.toFixed(2)}%
                              </td>
                            </tr>
                            {expandedCommissionRows.has(idx) && item.byAcctSize.map((acct, acctIdx) => (
                              <tr key={`${idx}-${acctIdx}`} className="bg-gray-750 border-b border-gray-700">
                                <td></td>
                                <td></td>
                                <td className="py-2 px-3 pl-8 text-gray-400 text-sm">Account {acct.acctSize}</td>
                                <td className="text-right py-2 px-3 text-orange-300 text-sm">
                                  {formatCurrency(acct.commission)}
                                </td>
                                <td className="text-right py-2 px-3 text-gray-400 text-sm">
                                  {(acct.commission / item.totalCommission * 100).toFixed(2)}%
                                </td>
                              </tr>
                            ))}
                          </React.Fragment>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
                
                <div>
                  <h3 className="text-lg font-medium mb-3 text-gray-300">Top 10 by Negative P&L</h3>
                  <div className="overflow-x-auto">
                    <table className="w-full">
                      <thead>
                        <tr className="border-b border-gray-700">
                          <th className="w-8"></th>
                          <th className="text-left py-2 px-3 text-gray-400 text-sm">Rank</th>
                          <th className="text-left py-2 px-3 text-gray-400 text-sm">Symbol</th>
                          <th className="text-right py-2 px-3 text-gray-400 text-sm">P&L</th>
                          <th className="text-right py-2 px-3 text-gray-400 text-sm">% of Total</th>
                        </tr>
                      </thead>
                      <tbody>
                        {data.topNegativePLSymbols.map((item, idx) => (
                          <React.Fragment key={idx}>
                            <tr className="border-b border-gray-700 hover:bg-gray-750 cursor-pointer" onClick={() => togglePLRow(idx)}>
                              <td className="py-2 px-2">
                                {expandedPLRows.has(idx) ? (
                                  <ChevronDown className="h-4 w-4 text-gray-400" />
                                ) : (
                                  <ChevronRight className="h-4 w-4 text-gray-400" />
                                )}
                              </td>
                              <td className="py-2 px-3 text-gray-300">{idx + 1}</td>
                              <td className="py-2 px-3 text-white font-medium">{item.symbol}</td>
                              <td className={`text-right py-2 px-3 ${item.totalPL < 0 ? 'text-red-400' : 'text-green-400'}`}>
                                {formatCurrency(item.totalPL)}
                              </td>
                              <td className="text-right py-2 px-3 text-gray-300">
                                {item.plPct.toFixed(2)}%
                              </td>
                            </tr>
                            {expandedPLRows.has(idx) && item.byAcctSize.map((acct, acctIdx) => (
                              <tr key={`${idx}-${acctIdx}`} className="bg-gray-750 border-b border-gray-700">
                                <td></td>
                                <td></td>
                                <td className="py-2 px-3 pl-8 text-gray-400 text-sm">Account {acct.acctSize}</td>
                                <td className={`text-right py-2 px-3 text-sm ${acct.pl < 0 ? 'text-red-300' : 'text-green-300'}`}>
                                  {formatCurrency(acct.pl)}
                                </td>
                                <td className="text-right py-2 px-3 text-gray-400 text-sm">
                                  {(acct.pl / item.totalPL * 100).toFixed(2)}%
                                </td>
                              </tr>
                            ))}
                          </React.Fragment>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            </div>

            <button
              onClick={() => {
                setData(null);
                setSummaryData(null);
                setTimelineData(null);
                setAcctSizeTimelineData(null);
              }}
              className="px-6 py-3 bg-gray-700 hover:bg-gray-600 text-white rounded-lg transition-colors"
            >
              Upload New File
            </button>
          </div>
        )}
      </div>
    </div>
  );
}

