import React, { useState, useMemo } from 'react';
import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, ScatterChart, Scatter, Cell, LineChart, Line, AreaChart, Area, PieChart, Pie, RadarChart, PolarGrid, PolarAngleAxis, PolarRadiusAxis, Radar } from 'recharts';
import { ChevronDown } from 'lucide-react';

const ParameterVisualizer = () => {

  return (
  );
};

export default ParameterVisualizer;

  return (
    <div className="w-full h-screen bg-gradient-to-br from-slate-50 to-slate-100 p-6 overflow-auto">
      <div className="max-w-7xl mx-auto">
        <div className="bg-white rounded-xl shadow-lg p-6 mb-6 flex justify-between">
          <div>
          <h1 className="text-3xl font-bold text-slate-800 mb-2">Water Quality Parameter Analysis</h1>
          <p className="text-slate-600">Explore completeness metrics across 130+ parameters</p>
          </div>
          <button onClick={handleButton} className='bg-green-600 hover:bg-green-700 text-white px-6 py-2 rounded-lg flex items-center justify-center gap-2 transition-colors'>Dashboard</button>
        </div>

        <div className="bg-white rounded-xl shadow-lg p-6 mb-6">
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4 mb-6">
            <div>
              <label className="block text-sm font-medium text-slate-700 mb-2">Column to Plot</label>
              <select 
                value={selectedColumn}
                onChange={(e) => setSelectedColumn(e.target.value)}
                className="w-full px-4 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent"
              >
                {columns.map(col => (
                  <option key={col} value={col}>{col}</option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-sm font-medium text-slate-700 mb-2">Plot Type</label>
              <select 
                value={plotType}
                onChange={(e) => setPlotType(e.target.value)}
                className="w-full px-4 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent"
              >
                <option value="bar">Bar Chart</option>
                <option value="scatter">Scatter Plot</option>
              </select>
            </div>

            <div>
              <label className="block text-sm font-medium text-slate-700 mb-2">Sort By</label>
              <select 
                value={sortBy}
                onChange={(e) => setSortBy(e.target.value)}
                className="w-full px-4 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent"
              >
                <option value="value">Value (High to Low)</option>
                <option value="alpha">Alphabetical</option>
                <option value="original">Original Order</option>
              </select>
            </div>

            <div>
              <label className="block text-sm font-medium text-slate-700 mb-2">Search Parameter</label>
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                placeholder="e.g., pH, Nitrogen..."
                className="w-full px-4 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent"
              />
            </div>
          </div>

          <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-6">
            <div className="bg-blue-50 rounded-lg p-4">
              <div className="text-sm text-blue-600 font-medium">Min</div>
              <div className="text-2xl font-bold text-blue-900">{stats.min}</div>
            </div>
            <div className="bg-green-50 rounded-lg p-4">
              <div className="text-sm text-green-600 font-medium">Max</div>
              <div className="text-2xl font-bold text-green-900">{stats.max}</div>
            </div>
            <div className="bg-purple-50 rounded-lg p-4">
              <div className="text-sm text-purple-600 font-medium">Mean</div>
              <div className="text-2xl font-bold text-purple-900">{stats.mean}</div>
            </div>
            <div className="bg-orange-50 rounded-lg p-4">
              <div className="text-sm text-orange-600 font-medium">Median</div>
              <div className="text-2xl font-bold text-orange-900">{stats.median}</div>
            </div>
          </div>
        </div>

        <div className="bg-white rounded-xl shadow-lg p-6">
          <h2 className="text-xl font-semibold text-slate-800 mb-4">
            {selectedColumn} Distribution ({filteredAndSortedData.length} parameters)
          </h2>
          
          <div style={{ width: '100%', height: '600px' }}>
            {plotType === 'bar' ? (
              <ResponsiveContainer>
                <BarChart data={filteredAndSortedData} margin={{ top: 20, right: 30, left: 80, bottom: 120 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                  <XAxis 
                    dataKey="Parameter" 
                    angle={-45} 
                    textAnchor="end"
                    height={120}
                    interval={0}
                    tick={{ fontSize: 10 }}
                  />
                  <YAxis />
                  <Tooltip 
                    contentStyle={{ backgroundColor: '#D3D3D3', border: 'none', borderRadius: '8px', color: '#000000' }}
                  />
                  <Bar dataKey={selectedColumn} radius={[8, 8, 0, 0]}>
                    {filteredAndSortedData.map((entry, index) => (
                      <Cell key={`cell-${index}`} fill={getColor(entry[selectedColumn], stats.max)} />
                    ))}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            ) : (
              <ResponsiveContainer>
                <ScatterChart margin={{ top: 20, right: 30, left: 80, bottom: 120 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                  <XAxis 
                    dataKey="Parameter" 
                    angle={-45} 
                    textAnchor="end"
                    height={120}
                    interval={0}
                    tick={{ fontSize: 10 }}
                    type="category"
                  />
                  <YAxis dataKey={selectedColumn} />
                  <Tooltip 
                    contentStyle={{ backgroundColor: '#1e293b', border: 'none', borderRadius: '8px', color: '#fff' }}
                    cursor={{ strokeDasharray: '3 3' }}
                  />
                  <Scatter data={filteredAndSortedData} fill="#3b82f6">
                    {filteredAndSortedData.map((entry, index) => (
                      <Cell key={`cell-${index}`} fill={getColor(entry[selectedColumn], stats.max)} />
                    ))}
                  </Scatter>
                </ScatterChart>
              </ResponsiveContainer>
            )}
          </div>
        </div>

        <div className="mt-6 bg-white rounded-xl shadow-lg p-6">
          <h3 className="text-lg font-semibold text-slate-800 mb-4">Top 10 Parameters by {selectedColumn}</h3>
          <div className="overflow-x-auto">
            <table className="w-full text-sm">
              <thead>
                <tr className="border-b border-slate-200">
                  <th className="text-left py-3 px-4 font-semibold text-slate-700">Rank</th>
                  <th className="text-left py-3 px-4 font-semibold text-slate-700">Parameter</th>
                  <th className="text-right py-3 px-4 font-semibold text-slate-700">{selectedColumn}</th>
                </tr>
              </thead>
              <tbody>
                {filteredAndSortedData.slice(0, 10).map((row, idx) => (
                  <tr key={idx} className="border-b border-slate-100 hover:bg-slate-50">
                    <td className="py-3 px-4 text-slate-600">{idx + 1}</td>
                    <td className="py-3 px-4 font-medium text-slate-800">{row.Parameter}</td>
                    <td className="py-3 px-4 text-right">
                      <span className="inline-block px-3 py-1 rounded-full text-white font-semibold"
                            style={{ backgroundColor: getColor(row[selectedColumn], stats.max) }}>
                        {row[selectedColumn]}
                      </span>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  );