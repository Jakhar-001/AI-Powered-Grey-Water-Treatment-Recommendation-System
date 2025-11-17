import { useState, useEffect } from 'react';
import { Droplet, Plus, Trash2, Sparkles, AlertCircle, ChevronDown, ChevronUp, Loader, FileText, Search } from 'lucide-react';
import * as XLSX from 'xlsx';
import React from 'react';

// ========================================
// CONFIGURATION - UPDATE THESE PATHS
// ========================================
const CONFIG_FILE_PATH = '/Data/config.txt';
const DATASET_FILE_PATH = '/Data/dataset.xlsx';
const PAPERS_FOLDER_PATH = '/Data/Papers';
// ========================================

export default function GreywaterDashboard() {
  const [parameters, setParameters] = useState([]);
  const [currentParam, setCurrentParam] = useState({
    name: '',
    before: '',
    after: '',
    units: ''
  });
  const [recommendations, setRecommendations] = useState(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [pdfAnalysisLoading, setPdfAnalysisLoading] = useState(false);
  const [pdfAnalysisProgress, setPdfAnalysisProgress] = useState('');
  
  const [datasetData, setDatasetData] = useState([]);
  const [availableParameters, setAvailableParameters] = useState([]);
  const [availableUnits, setAvailableUnits] = useState([]);
  const [llmConfig, setLlmConfig] = useState({ model: '', apiKey: '' });
  const [filesLoading, setFilesLoading] = useState(true);
  const [filesLoaded, setFilesLoaded] = useState(false);
  
  const [showParamSuggestions, setShowParamSuggestions] = useState(false);
  const [showUnitSuggestions, setShowUnitSuggestions] = useState(false);
  const [expandedScores, setExpandedScores] = useState({});
  const [selectedParamIndex, setSelectedParamIndex] = useState(-1);
  const [selectedUnitIndex, setSelectedUnitIndex] = useState(-1);

  const paramInputRef = React.useRef(null);
  const beforeInputRef = React.useRef(null);
  const afterInputRef = React.useRef(null);
  const unitsInputRef = React.useRef(null);
  const addButtonRef = React.useRef(null);

  useEffect(() => {
    loadFiles();
  }, []);

  const loadFiles = async () => {
    setFilesLoading(true);
    try {
      await loadConfigFile();
      await loadDatasetFile();
      setFilesLoaded(true);
    } catch (err) {
      setError(`Failed to load files: ${err.message}`);
      console.error('File loading error:', err);
    } finally {
      setFilesLoading(false);
    }
  };

  const loadConfigFile = async () => {
    try {
      const response = await fetch(CONFIG_FILE_PATH);
      if (!response.ok) throw new Error('Config file not found.');
      
      const text = await response.text();
      const lines = text.split('\n');
      const config = {};
      
      lines.forEach(line => {
        const [key, value] = line.split('=');
        if (key && value) {
          config[key.trim()] = value.trim();
        }
      });
      
      setLlmConfig({
        model: config.MODEL_NAME || '',
        apiKey: config.API_KEY || ''
      });
    } catch (err) {
      throw new Error(`Config file error: ${err.message}`);
    }
  };

  const loadDatasetFile = async () => {
    try {
      const response = await fetch(DATASET_FILE_PATH);
      if (!response.ok) throw new Error(`Dataset file not found`);
      
      const arrayBuffer = await response.arrayBuffer();
      if (arrayBuffer.byteLength === 0) throw new Error('Dataset file is empty');
      
      const data = new Uint8Array(arrayBuffer);
      const workbook = XLSX.read(data, { type: 'array', cellDates: true });
      
      if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
        throw new Error('No sheets found in Excel file');
      }
      
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: '' });
      
      if (jsonData.length < 4) throw new Error('Dataset has insufficient data');
      
      const parsedData = parseDataset(jsonData);
      setDatasetData(parsedData);
      
      const params = new Set();
      const units = new Set();
      
      parsedData.forEach(entry => {
        entry.parameters.forEach(param => {
          if (param.name) params.add(param.name);
          if (param.units) units.add(param.units);
        });
      });
      
      setAvailableParameters(Array.from(params).sort());
      setAvailableUnits(Array.from(units).sort());
    } catch (err) {
      throw new Error(`Dataset error: ${err.message}`);
    }
  };

  const parseDataset = (jsonData) => {
    if (jsonData.length < 4) return [];
    
    const headerRow1 = jsonData[0];
    const headerRow2 = jsonData[1];
    const dataRows = jsonData.slice(3);
    const parsed = [];
    
    dataRows.forEach(row => {
      if (!row[0]) return;
      
      const entry = {
        serialNo: row[0],
        paperName: row[1],
        region: row[2],
        treatmentMethod: row[3],
        parameters: []
      };
      
      let currentParam = null;
      
      for (let i = 4; i < headerRow1.length; i++) {
        if (headerRow1[i] && headerRow1[i].toString().trim() !== '') {
          if (currentParam && currentParam.name) {
            entry.parameters.push(currentParam);
          }
          currentParam = {
            name: headerRow1[i].toString().trim(),
            before: '',
            after: '',
            units: '',
            removalPercent: ''
          };
        }
        
        if (currentParam) {
          const subHeader = headerRow2[i]?.toString().toLowerCase() || '';
          const value = row[i]?.toString().trim() || '';
          
          if (subHeader.includes('before')) {
            currentParam.before = value;
          } else if (subHeader.includes('after')) {
            currentParam.after = value;
          } else if (subHeader.includes('unit')) {
            currentParam.units = value;
          } else if (subHeader.includes('removal') || subHeader.includes('%')) {
            currentParam.removalPercent = value;
          }
        }
      }
      
      if (currentParam && currentParam.name) {
        entry.parameters.push(currentParam);
      }
      
      if (entry.parameters.length > 0) {
        parsed.push(entry);
      }
    });
    
    return parsed;
  };

  const addParameter = () => {
    if (!currentParam.name || !currentParam.before || !currentParam.after || !currentParam.units) {
      setError('Please fill in all fields');
      return;
    }
    setParameters([...parameters, { ...currentParam, id: Date.now() }]);
    setCurrentParam({ name: '', before: '', after: '', units: '' });
    setError('');
    setRecommendations(null);
    setShowParamSuggestions(false);
    setShowUnitSuggestions(false);
  };

  const deleteParameter = (id) => {
    setParameters(parameters.filter(p => p.id !== id));
    setRecommendations(null);
  };

  const calculateSimilarityScore = (userParams, datasetEntry) => {
    let totalScore = 0;
    let matchedParams = 0;

    userParams.forEach(userParam => {
      const matchingDatasetParam = datasetEntry.parameters.find(dp => {
        const dpName = dp.name.toLowerCase();
        const upName = userParam.name.toLowerCase();
        return dpName.includes(upName) || upName.includes(dpName);
      });

      if (matchingDatasetParam) {
        matchedParams++;
        let paramScore = 0;

        const userBefore = parseFloat(userParam.before);
        const userAfter = parseFloat(userParam.after);
        const datasetBefore = parseFloat(matchingDatasetParam.before);
        const datasetAfter = parseFloat(matchingDatasetParam.after);

        if (!isNaN(userBefore) && !isNaN(datasetBefore)) {
          const beforeDiff = Math.abs(userBefore - datasetBefore) / Math.max(userBefore, datasetBefore);
          paramScore += (1 - beforeDiff) * 50;
        }

        if (!isNaN(userAfter) && !isNaN(datasetAfter)) {
          const afterDiff = Math.abs(userAfter - datasetAfter) / Math.max(userAfter, datasetAfter);
          paramScore += (1 - afterDiff) * 50;
        }

        if (!isNaN(userBefore) && !isNaN(userAfter) && !isNaN(datasetBefore) && !isNaN(datasetAfter)) {
          const userRemoval = ((userBefore - userAfter) / userBefore) * 100;
          const datasetRemoval = ((datasetBefore - datasetAfter) / datasetBefore) * 100;
          const removalDiff = Math.abs(userRemoval - datasetRemoval) / 100;
          paramScore += (1 - removalDiff) * 30;
        } else if (matchingDatasetParam.removalPercent) {
          const userRemoval = ((userBefore - userAfter) / userBefore) * 100;
          const datasetRemoval = parseFloat(matchingDatasetParam.removalPercent);
          if (!isNaN(datasetRemoval)) {
            const removalDiff = Math.abs(userRemoval - datasetRemoval) / 100;
            paramScore += (1 - removalDiff) * 30;
          }
        }

        totalScore += Math.max(0, paramScore);
      }
    });

    const matchBonus = (matchedParams / userParams.length) * 20;
    return totalScore + matchBonus;
  };

  const findPDFByPaperName = async (paperName) => {
    try {
      const cleanName = paperName.replace(/[^a-zA-Z0-9\s-]/g, '').replace(/\s+/g, '_').toLowerCase();
      
      const possibleNames = [
        `${cleanName}.pdf`,
        `${paperName}.pdf`,
        `${paperName.substring(0, 50)}.pdf`
      ];
      
      for (const fileName of possibleNames) {
        try {
          const response = await fetch(`${PAPERS_FOLDER_PATH}/${fileName}`);
          if (response.ok) {
            return await response.arrayBuffer();
          }
        } catch (e) {
          continue;
        }
      }
      
      return null;
    } catch (err) {
      console.error('Error finding PDF:', err);
      return null;
    }
  };

  const extractTextFromPDF = async (pdfBuffer) => {
    try {
      return "PDF text extraction placeholder. Install pdfjs-dist to enable full functionality.";
    } catch (err) {
      console.error('Error extracting PDF text:', err);
      return null;
    }
  };

  const analyzePDFWithLLM = async (paperName, treatmentMethod, userParams, pdfText) => {
    try {
      if (!llmConfig.model || !llmConfig.apiKey) throw new Error('LLM configuration missing');
      const prompt = `You are analyzing a research paper about greywater treatment.

PAPER: ${paperName}
TREATMENT METHOD: ${treatmentMethod}

USER PARAMETERS:
${userParams.map(p => `- ${p.name}: ${p.before} → ${p.after} ${p.units}`).join('\n')}

PAPER CONTENT: ${pdfText.substring(0, 8000)}

Return JSON only:
{
  "methodName": "Treatment method name",
  "matchScore": "X/100",
  "description": "5-6 lines describing the method",
  "keyFindings": "Brief summary",
  "recommendation": "Why suitable"
}`;

      const response = await fetchWithRetries(
        `https://generativelanguage.googleapis.com/v1beta/models/${llmConfig.model}:generateContent?key=${llmConfig.apiKey}`,
        {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            contents: [{ parts: [{ text: prompt }] }]
          })
        },
        2,
        800
      );

      if (!response.ok) {
        const text = await response.text().catch(() => 'Unable to read error body');
        throw new Error(`PDF analysis failed: ${response.status} ${text}`);
      }

      const data = await response.json();
      const responseText = data.candidates[0].content.parts[0].text;
      const jsonMatch = responseText.match(/\{[\s\S]*\}/);
      
      if (jsonMatch) {
        return JSON.parse(jsonMatch[0]);
      }
      
      return null;
    } catch (err) {
      console.error('LLM analysis error:', err);
      return null;
    }
  };

  // Simple fetch helper with retries for 5xx transient errors (exponential backoff)
  const fetchWithRetries = async (url, options = {}, retries = 3, backoff = 1000) => {
    for (let attempt = 0; attempt <= retries; attempt++) {
      try {
        const res = await fetch(url, options);
        if (res.ok) return res;

        // Retry on server errors (5xx)
        if (res.status >= 500 && attempt < retries) {
          const wait = backoff * Math.pow(2, attempt);
          await new Promise(r => setTimeout(r, wait));
          continue;
        }

        // For client errors or last attempt, return the response so caller can read body
        return res;
      } catch (err) {
        // Network-level error, retry if attempts remain
        if (attempt < retries) {
          const wait = backoff * Math.pow(2, attempt);
          await new Promise(r => setTimeout(r, wait));
          continue;
        }
        throw err;
      }
    }
  };

  const buildLocalFallbackRecommendations = (topCandidates) => {
    return topCandidates.slice(0, 3).map((entry, idx) => ({
      rank: idx + 1,
      paperName: entry.paperName || entry.paper || 'Unknown',
      treatmentMethod: entry.treatmentMethod || entry.method || 'Unknown',
      region: entry.region || 'Unknown',
      matchingScore: {
        overallScore: entry.similarityScore ? entry.similarityScore.toFixed(1) : '0.0',
        reasoning: 'Fallback: LLM unavailable, using dataset similarity scores for ranking.'
      },
      hasPdfAnalysis: false
    }));
  };

  const getRecommendations = async () => {
    if (parameters.length === 0) {
      setError('Please add at least one parameter');
      return;
    }

    if (!filesLoaded) {
      setError('Dataset not loaded yet');
      return;
    }

    setLoading(true);
    setError('');

    try {
      if (!llmConfig.model || !llmConfig.apiKey) {
        setError('LLM configuration missing. Please ensure MODEL_NAME and API_KEY are set in /Data/config.txt');
        setLoading(false);
        return;
      }
      const scoredEntries = datasetData.map(entry => ({
        ...entry,
        similarityScore: calculateSimilarityScore(parameters, entry)
      })).filter(entry => entry.similarityScore > 0);

      const topCandidates = scoredEntries
        .sort((a, b) => b.similarityScore - a.similarityScore)
        .slice(0, 10);

      if (topCandidates.length === 0) {
        setError('No matching treatment methods found');
        setLoading(false);
        return;
      }

      const minimalData = topCandidates.map(entry => ({
        paper: entry.paperName,
        method: entry.treatmentMethod,
        region: entry.region,
        localScore: entry.similarityScore.toFixed(1),
        params: entry.parameters
          .filter(p => parameters.some(up => 
            p.name.toLowerCase().includes(up.name.toLowerCase()) || 
            up.name.toLowerCase().includes(p.name.toLowerCase())
          ))
          .map(p => ({
            n: p.name,
            b: p.before || 'N/A',
            a: p.after || 'N/A',
            u: p.units || 'N/A'
          }))
      }));

      const prompt = `Analyze greywater methods and rank TOP 3.

USER: ${parameters.map(p => `${p.name}: ${p.before}→${p.after} ${p.units}`).join(', ')}

CANDIDATES: ${JSON.stringify(minimalData)}

JSON only:
{"recommendations":[{"rank":1,"paperName":"","treatmentMethod":"","region":"","matchingScore":{"overallScore":"X/100","reasoning":""}}]}`;

      const response = await fetchWithRetries(
        `https://generativelanguage.googleapis.com/v1beta/models/${llmConfig.model}:generateContent?key=${llmConfig.apiKey}`,
        {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            contents: [{ parts: [{ text: prompt }] }]
          })
        },
        3,
        1000
      );

      if (!response.ok) {
        const text = await response.text().catch(() => 'Unable to read error body');
        throw new Error(`Failed to get recommendations: ${response.status} ${text}`);
      }

      const data = await response.json();
      const responseText = data.candidates[0].content.parts[0].text;
      const jsonMatch = responseText.match(/\{[\s\S]*\}/);
      
      if (!jsonMatch) throw new Error('Invalid response format');
      
      const result = JSON.parse(jsonMatch[0]);
      const initialRecommendations = result.recommendations;

      setRecommendations(initialRecommendations);
      setLoading(false);

      analyzePDFsForRecommendations(initialRecommendations);

    } catch (err) {
      console.error('Error:', err);
      // If the error is a 5xx service-unavailable type, fallback to local ranking
      if (err.message && err.message.includes('503')) {
        const fallback = buildLocalFallbackRecommendations(topCandidates);
        setRecommendations(fallback);
        setError('LLM unavailable (503). Showing local fallback recommendations based on dataset similarity.');
        setLoading(false);
        return;
      }

      // If fetchWithRetries returned a non-ok response with status info in message, treat as fallback too
      if (err.message && /Failed to get recommendations:\s*\d{3}/.test(err.message)) {
        const fallback = buildLocalFallbackRecommendations(topCandidates);
        setRecommendations(fallback);
        setError('LLM request failed. Showing local fallback recommendations based on dataset similarity.');
        setLoading(false);
        return;
      }

      setError(`Error: ${err.message}`);
      setLoading(false);
    }
  };

  const analyzePDFsForRecommendations = async (recs) => {
    setPdfAnalysisLoading(true);
    
    const enhancedRecs = [];
    
    for (let i = 0; i < recs.length; i++) {
      const rec = recs[i];
      setPdfAnalysisProgress(`Analyzing paper ${i + 1} of ${recs.length}...`);
      
      try {
        const pdfBuffer = await findPDFByPaperName(rec.paperName);
        
        if (pdfBuffer) {
          const pdfText = await extractTextFromPDF(pdfBuffer);
          
          if (pdfText) {
            const analysis = await analyzePDFWithLLM(rec.paperName, rec.treatmentMethod, parameters, pdfText);
            
            if (analysis) {
              enhancedRecs.push({
                ...rec,
                pdfAnalysis: analysis,
                hasPdfAnalysis: true
              });
            } else {
              enhancedRecs.push({ ...rec, hasPdfAnalysis: false });
            }
          } else {
            enhancedRecs.push({ ...rec, hasPdfAnalysis: false });
          }
        } else {
          enhancedRecs.push({ ...rec, hasPdfAnalysis: false });
        }
      } catch (err) {
        console.error(`Error analyzing PDF:`, err);
        enhancedRecs.push({ ...rec, hasPdfAnalysis: false });
      }
      
      await new Promise(resolve => setTimeout(resolve, 1000));
    }
    
    setRecommendations(enhancedRecs);
    setPdfAnalysisLoading(false);
    setPdfAnalysisProgress('');
  };

  const toggleScoreExpansion = (rank) => {
    setExpandedScores(prev => ({
      ...prev,
      [rank]: !prev[rank]
    }));
  };

  const filteredParams = availableParameters.filter(p => 
    p.toLowerCase().includes(currentParam.name.toLowerCase())
  );

  const filteredUnits = availableUnits.filter(u => 
    u.toLowerCase().includes(currentParam.units.toLowerCase())
  );

  const handleParamKeyDown = (e) => {
    if (!showParamSuggestions || filteredParams.length === 0) {
      if (e.key === 'Enter') {
        e.preventDefault();
        beforeInputRef.current?.focus();
      }
      return;
    }

    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setSelectedParamIndex(prev => prev < filteredParams.length - 1 ? prev + 1 : 0);
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setSelectedParamIndex(prev => prev > 0 ? prev - 1 : filteredParams.length - 1);
    } else if (e.key === 'Enter') {
      e.preventDefault();
      if (selectedParamIndex >= 0) {
        setCurrentParam({...currentParam, name: filteredParams[selectedParamIndex]});
        setShowParamSuggestions(false);
        setSelectedParamIndex(-1);
      }
      beforeInputRef.current?.focus();
    } else if (e.key === 'Escape') {
      setShowParamSuggestions(false);
      setSelectedParamIndex(-1);
    }
  };

  const handleUnitsKeyDown = (e) => {
    if (!showUnitSuggestions || filteredUnits.length === 0) {
      if (e.key === 'Enter') {
        e.preventDefault();
        addButtonRef.current?.click();
      }
      return;
    }

    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setSelectedUnitIndex(prev => prev < filteredUnits.length - 1 ? prev + 1 : 0);
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setSelectedUnitIndex(prev => prev > 0 ? prev - 1 : filteredUnits.length - 1);
    } else if (e.key === 'Enter') {
      e.preventDefault();
      if (selectedUnitIndex >= 0) {
        setCurrentParam({...currentParam, units: filteredUnits[selectedUnitIndex]});
        setShowUnitSuggestions(false);
        setSelectedUnitIndex(-1);
      }
      addButtonRef.current?.click();
    } else if (e.key === 'Escape') {
      setShowUnitSuggestions(false);
      setSelectedUnitIndex(-1);
    }
  };

  const handleBeforeKeyDown = (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      afterInputRef.current?.focus();
    }
  };

  const handleAfterKeyDown = (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      unitsInputRef.current?.focus();
    }
  };

  if (filesLoading) {
    return (
      <div className="min-h-screen bg-gradient-to-br from-blue-50 to-cyan-50 flex items-center justify-center p-4">
        <div className="bg-white rounded-lg shadow-lg p-8 text-center max-w-2xl w-full">
          <Loader className="w-12 h-12 text-cyan-600 animate-spin mx-auto mb-4" />
          <h2 className="text-xl font-semibold text-gray-800 mb-2">Loading Dashboard...</h2>
          <p className="text-gray-600">Loading dataset and configuration</p>
        </div>
      </div>
    );
  }

  if (!filesLoaded && error) {
    return (
      <div className="min-h-screen bg-gradient-to-br from-blue-50 to-cyan-50 flex items-center justify-center p-4">
        <div className="bg-white rounded-lg shadow-lg p-8 max-w-2xl w-full">
          <AlertCircle className="w-12 h-12 text-red-600 mx-auto mb-4" />
          <h2 className="text-xl font-semibold text-gray-800 mb-4 text-center">Configuration Error</h2>
          <p className="text-gray-600 mb-4">{error}</p>
          <button 
            onClick={() => window.location.reload()} 
            className="mt-4 w-full bg-cyan-600 text-white py-2 rounded-lg hover:bg-cyan-700"
          >
            Retry
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 to-cyan-50 p-4">
      <div className="w-full">
        <div className="bg-white rounded-lg shadow-lg p-6 mb-6">
          <div className="flex items-center justify-between">
            <div>
              <div className="flex items-center gap-3 mb-2">
                <Droplet className="w-8 h-8 text-cyan-600" />
                <h1 className="text-3xl font-bold text-gray-800">Greywater Treatment Dashboard</h1>
              </div>
              <p className="text-gray-600">AI-powered recommendations with PDF analysis</p>
            </div>
            <div className="text-right text-sm text-gray-500">
              <p>Dataset: {datasetData.length} entries</p>
              <p>Parameters: {availableParameters.length}</p>
            </div>
          </div>
        </div>

        <div className="bg-white rounded-lg shadow-lg p-6 mb-6">
          <h2 className="text-xl font-semibold text-gray-800 mb-4">Add Parameter</h2>
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-5 gap-4">
            <div className="relative">
              <input
                ref={paramInputRef}
                type="text"
                placeholder="Parameter Name"
                value={currentParam.name}
                onChange={(e) => {
                  setCurrentParam({...currentParam, name: e.target.value});
                  setShowParamSuggestions(true);
                  setSelectedParamIndex(-1);
                }}
                onKeyDown={handleParamKeyDown}
                onFocus={() => setShowParamSuggestions(true)}
                onBlur={() => setTimeout(() => setShowParamSuggestions(false), 200)}
                className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-cyan-500"
              />
              {showParamSuggestions && currentParam.name && filteredParams.length > 0 && (
                <div className="absolute z-10 w-full mt-1 bg-white border border-gray-300 rounded-lg shadow-lg max-h-48 overflow-y-auto">
                  {filteredParams.slice(0, 10).map((param, idx) => (
                    <div
                      key={idx}
                      onClick={() => {
                        setCurrentParam({...currentParam, name: param});
                        setShowParamSuggestions(false);
                      }}
                      className={`px-4 py-2 cursor-pointer text-sm text-gray-800 ${
                        idx === selectedParamIndex ? 'bg-cyan-100' : 'hover:bg-cyan-50'
                      }`}
                    >
                      {param}
                    </div>
                  ))}
                </div>
              )}
            </div>

            <input
              ref={beforeInputRef}
              type="number"
              placeholder="Before Treatment"
              value={currentParam.before}
              onChange={(e) => setCurrentParam({...currentParam, before: e.target.value})}
              onKeyDown={handleBeforeKeyDown}
              className="px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-cyan-500"
            />
            
            <input
              ref={afterInputRef}
              type="number"
              placeholder="After Treatment"
              value={currentParam.after}
              onChange={(e) => setCurrentParam({...currentParam, after: e.target.value})}
              onKeyDown={handleAfterKeyDown}
              className="px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-cyan-500"
            />
            
            <div className="relative">
              <input
                ref={unitsInputRef}
                type="text"
                placeholder="Units"
                value={currentParam.units}
                onChange={(e) => {
                  setCurrentParam({...currentParam, units: e.target.value});
                  setShowUnitSuggestions(true);
                  setSelectedUnitIndex(-1);
                }}
                onKeyDown={handleUnitsKeyDown}
                onFocus={() => setShowUnitSuggestions(true)}
                onBlur={() => setTimeout(() => setShowUnitSuggestions(false), 200)}
                className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-cyan-500"
              />
              {showUnitSuggestions && currentParam.units && filteredUnits.length > 0 && (
                <div className="absolute z-10 w-full mt-1 bg-white border border-gray-300 rounded-lg shadow-lg max-h-48 overflow-y-auto">
                  {filteredUnits.slice(0, 10).map((unit, idx) => (
                    <div
                      key={idx}
                      onClick={() => {
                        setCurrentParam({...currentParam, units: unit});
                        setShowUnitSuggestions(false);
                      }}
                      className={`px-4 py-2 cursor-pointer text-sm text-gray-800 ${
                        idx === selectedUnitIndex ? 'bg-cyan-100' : 'hover:bg-cyan-50'
                      }`}
                    >
                      {unit}
                    </div>
                  ))}
                </div>
              )}
            </div>

            <button
              ref={addButtonRef}
              onClick={addParameter}
              className="bg-cyan-600 hover:bg-cyan-700 text-white px-6 py-2 rounded-lg flex items-center justify-center gap-2"
            >
              <Plus className="w-4 h-4" />
              Add
            </button>
          </div>
          {error && (
            <div className="mt-4 flex items-center gap-2 text-red-600 bg-red-50 p-3 rounded-lg">
              <AlertCircle className="w-4 h-4" />
              <span>{error}</span>
            </div>
          )}
        </div>

        {parameters.length > 0 && (
          <div className="bg-white rounded-lg shadow-lg p-6 mb-6">
            <h2 className="text-xl font-semibold text-gray-800 mb-4">Your Parameters</h2>
            <div className="overflow-x-auto">
              <table className="w-full">
                <thead>
                  <tr className="bg-gray-50 border-b">
                    <th className="px-4 py-3 text-left text-sm font-semibold">Parameter</th>
                    <th className="px-4 py-3 text-left text-sm font-semibold">Before</th>
                    <th className="px-4 py-3 text-left text-sm font-semibold">After</th>
                    <th className="px-4 py-3 text-left text-sm font-semibold">Units</th>
                    <th className="px-4 py-3 text-left text-sm font-semibold">Removal %</th>
                    <th className="px-4 py-3 text-center text-sm font-semibold">Action</th>
                  </tr>
                </thead>
                <tbody>
                  {parameters.map((param) => {
                    const removal = ((param.before - param.after) / param.before * 100).toFixed(1);
                    return (
                      <tr key={param.id} className="border-b hover:bg-gray-50">
                        <td className="px-4 py-3 text-sm font-medium">{param.name}</td>
                        <td className="px-4 py-3 text-sm">{param.before}</td>
                        <td className="px-4 py-3 text-sm">{param.after}</td>
                        <td className="px-4 py-3 text-sm">{param.units}</td>
                        <td className="px-4 py-3 text-sm">
                          <span className={`px-2 py-1 rounded-full text-xs font-semibold ${
                            removal > 80 ? 'bg-green-100 text-green-700' : 
                            removal > 60 ? 'bg-yellow-100 text-yellow-700' : 
                            'bg-red-100 text-red-700'
                          }`}>
                            {removal}%
                          </span>
                        </td>
                        <td className="px-4 py-3 text-center">
                          <button
                            onClick={() => deleteParameter(param.id)}
                            className="text-red-600 hover:text-red-800"
                          >
                            <Trash2 className="w-4 h-4" />
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
            
            <div className="mt-6 flex justify-center">
              <button
                onClick={getRecommendations}
                disabled={loading}
                className="bg-gradient-to-r from-cyan-600 to-blue-600 hover:from-cyan-700 hover:to-blue-700 text-white px-8 py-3 rounded-lg flex items-center gap-2 disabled:opacity-50 font-semibold shadow-md"
              >
                <Sparkles className="w-5 h-5" />
                {loading ? 'Analyzing...' : 'Get AI Recommendations'}
              </button>
            </div>
          </div>
        )}

        {pdfAnalysisLoading && (
          <div className="bg-blue-50 border border-blue-200 rounded-lg p-4 mb-6">
            <div className="flex items-center gap-3">
              <Search className="w-5 h-5 text-blue-600 animate-pulse" />
              <div>
                <p className="text-sm font-semibold text-blue-900">Analyzing Research Papers...</p>
                <p className="text-xs text-blue-700 mt-1">{pdfAnalysisProgress}</p>
              </div>
            </div>
          </div>
        )}

        {recommendations && (
          <div className="bg-white rounded-lg shadow-lg p-6">
            <h2 className="text-xl font-semibold text-gray-800 mb-4">Top 3 Recommended Treatment Methods</h2>
            <div className="space-y-4">
              {recommendations.map((rec) => (
                <div key={rec.rank} className="border border-gray-200 rounded-lg p-6 hover:shadow-md transition-shadow">
                  <div className="flex items-start gap-4">
                    <div className="flex-shrink-0">
                      <div className={`w-12 h-12 rounded-full flex items-center justify-center text-xl font-bold ${
                        rec.rank === 1 ? 'bg-yellow-100 text-yellow-700' :
                        rec.rank === 2 ? 'bg-gray-100 text-gray-700' :
                        'bg-orange-100 text-orange-700'
                      }`}>
                        #{rec.rank}
                      </div>
                    </div>
                    <div className="flex-1">
                      <h3 className="text-lg font-semibold text-gray-800 mb-1">{rec.treatmentMethod}</h3>
                      <p className="text-sm text-gray-600 mb-1">
                        <span className="font-medium">Paper:</span> {rec.paperName}
                      </p>
                      <p className="text-sm text-gray-600 mb-3">
                        <span className="font-medium">Region:</span> {rec.region}
                      </p>

                      {rec.hasPdfAnalysis && rec.pdfAnalysis && (
                        <div className="mt-4 bg-gradient-to-r from-green-50 to-emerald-50 border border-green-200 rounded-lg p-4">
                          <div className="flex items-center gap-2 mb-3">
                            <FileText className="w-5 h-5 text-green-600" />
                            <h4 className="font-semibold text-green-900">Detailed Analysis from Research Paper</h4>
                          </div>
                          
                          <div className="space-y-3">
                            <div>
                              <p className="text-sm font-semibold text-gray-700">Treatment Method:</p>
                              <p className="text-sm text-gray-800 font-medium">{rec.pdfAnalysis.methodName}</p>
                            </div>
                            
                            <div>
                              <p className="text-sm font-semibold text-gray-700">Match Score:</p>
                              <div className="flex items-center gap-2 mt-1">
                                <div className="flex-1 bg-gray-200 rounded-full h-2">
                                  <div 
                                    className="bg-green-600 h-2 rounded-full" 
                                    style={{ width: `${parseInt(rec.pdfAnalysis.matchScore)}%` }}
                                  />
                                </div>
                                <span className="text-sm font-bold text-green-700">{rec.pdfAnalysis.matchScore}</span>
                              </div>
                            </div>
                            
                            <div>
                              <p className="text-sm font-semibold text-gray-700 mb-1">Method Description:</p>
                              <p className="text-sm text-gray-700 leading-relaxed">{rec.pdfAnalysis.description}</p>
                            </div>
                            
                            <div>
                              <p className="text-sm font-semibold text-gray-700 mb-1">Key Findings:</p>
                              <p className="text-sm text-gray-700">{rec.pdfAnalysis.keyFindings}</p>
                            </div>
                            
                            <div>
                              <p className="text-sm font-semibold text-gray-700 mb-1">Why This Method:</p>
                              <p className="text-sm text-gray-700">{rec.pdfAnalysis.recommendation}</p>
                            </div>
                          </div>
                        </div>
                      )}

                      <button
                        onClick={() => toggleScoreExpansion(rec.rank)}
                        className="flex items-center gap-2 text-sm text-cyan-600 hover:text-cyan-700 font-medium mt-3"
                      >
                        {expandedScores[rec.rank] ? <ChevronUp className="w-4 h-4" /> : <ChevronDown className="w-4 h-4" />}
                        {expandedScores[rec.rank] ? 'Hide' : 'Show'} Dataset Matching Details
                      </button>
                      
                      {expandedScores[rec.rank] && rec.matchingScore && (
                        <div className="mt-3 p-3 bg-gray-50 rounded-lg">
                          <p className="text-sm font-semibold text-gray-700 mb-2">
                            Overall Score: {rec.matchingScore.overallScore}
                          </p>
                          <p className="text-sm text-gray-600">{rec.matchingScore.reasoning}</p>
                        </div>
                      )}

                      {rec.hasPdfAnalysis === false && (
                        <div className="mt-3 flex items-center gap-2 text-sm text-orange-600 bg-orange-50 p-2 rounded">
                          <AlertCircle className="w-4 h-4" />
                          <span>Research paper PDF not found for detailed analysis</span>
                        </div>
                      )}
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}