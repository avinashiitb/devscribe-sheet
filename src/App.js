import React, { useState, useEffect, useRef, useMemo, useCallback } from 'react';
import './App.css';

// Import Handsontable & HyperFormula
import Handsontable from 'handsontable';
import { HyperFormula } from 'hyperformula';
import { Chart, registerables } from 'chart.js';
import * as XLSX from 'xlsx';

// Register Chart.js elements
Chart.register(...registerables);

// Default mock data that showcases sorting, filtering, formulas, and formatting
const DEFAULT_ROWS = 100;
const DEFAULT_COLS = 26;
const mockInitialData = [
  ['Product', 'Category', 'Price', 'Quantity', 'Sales Revenue', 'Status'],
  ['Smartphones', 'Electronics', 599, 12, '=C2*D2', '=IF(E2>5000, "High", "Low")'],
  ['Laptops', 'Electronics', 1099, 8, '=C3*D3', '=IF(E3>5000, "High", "Low")'],
  ['Headphones', 'Electronics', 149, 25, '=C4*D4', '=IF(E4>5000, "High", "Low")'],
  ['Coffee Maker', 'Appliances', 89, 15, '=C5*D5', '=IF(E5>5000, "High", "Low")'],
  ['Air Fryer', 'Appliances', 129, 30, '=C6*D6', '=IF(E6>5000, "High", "Low")'],
  ['Desk Chair', 'Office', 199, 20, '=C7*D7', '=IF(E7>5000, "High", "Low")'],
  ['Notebook', 'Office', 5, 100, '=C8*D8', '=IF(E8>5000, "High", "Low")'],
  ['Total Sales', '', '', '', '=SUM(E2:E8)', ''],
  ['Average Sales', '', '', '', '=AVERAGE(E2:E8)', '']
];

// Generate an empty 100x26 grid populated with mock initial data
const getInitialGridData = () => {
  const grid = [...mockInitialData];
  while (grid.length < DEFAULT_ROWS) {
    grid.push(Array(DEFAULT_COLS).fill(''));
  }
  for (let r = 0; r < grid.length; r++) {
    while (grid[r].length < DEFAULT_COLS) {
      grid[r].push('');
    }
  }
  return grid;
};

// Default sheet configurations
const defaultSheetsState = {
  "Sheet 1": {
    data: getInitialGridData(),
    styles: {
      "0_0": { bold: true, align: 'center', background: '#e2f0d9', color: '#107c41' },
      "0_1": { bold: true, align: 'center', background: '#e2f0d9', color: '#107c41' },
      "0_2": { bold: true, align: 'center', background: '#e2f0d9', color: '#107c41' },
      "0_3": { bold: true, align: 'center', background: '#e2f0d9', color: '#107c41' },
      "0_4": { bold: true, align: 'center', background: '#e2f0d9', color: '#107c41' },
      "0_5": { bold: true, align: 'center', background: '#e2f0d9', color: '#107c41' },
      "8_0": { bold: true, background: '#f1f3f4' },
      "8_4": { bold: true, background: '#f1f3f4', color: '#107c41' },
      "9_0": { bold: true, background: '#f1f3f4' },
      "9_4": { bold: true, background: '#f1f3f4', color: '#107c41' }
    },
    colWidths: null,
    rowHeights: null
  },
  "Sheet 2": {
    data: Array.from({ length: DEFAULT_ROWS }, () => Array(DEFAULT_COLS).fill("")),
    styles: {},
    colWidths: null,
    rowHeights: null
  },
  "Sheet 3": {
    data: Array.from({ length: DEFAULT_ROWS }, () => Array(DEFAULT_COLS).fill("")),
    styles: {},
    colWidths: null,
    rowHeights: null
  }
};

function colIndexToLabel(col) {
  let label = '';
  let temp = col;
  while (temp >= 0) {
    label = String.fromCharCode((temp % 26) + 65) + label;
    temp = Math.floor(temp / 26) - 1;
  }
  return label;
}

function labelToColIndex(label) {
  let col = 0;
  const cleanLabel = label.trim().toUpperCase();
  for (let i = 0; i < cleanLabel.length; i++) {
    col = col * 26 + (cleanLabel.charCodeAt(i) - 64);
  }
  return col - 1;
}

const parseA1Cell = (cellStr) => {
  const match = cellStr.toUpperCase().match(/^([A-Z]+)([0-9]+)$/);
  if (!match) return null;
  return {
    row: parseInt(match[2], 10) - 1,
    col: labelToColIndex(match[1])
  };
};

const parseA1Range = (rangeStr) => {
  const parts = rangeStr.split(':');
  if (parts.length !== 2) return null;
  const start = parseA1Cell(parts[0]);
  const end = parseA1Cell(parts[1]);
  if (!start || !end) return null;
  return {
    rStart: Math.min(start.row, end.row),
    rEnd: Math.max(start.row, end.row),
    cStart: Math.min(start.col, end.col),
    cEnd: Math.max(start.col, end.col)
  };
}

function App() {
  // --- Refs ---
  const containerRef = useRef(null);
  const hotInstanceRef = useRef(null);
  const hfInstanceRef = useRef(null);
  const chartCanvasRef = useRef(null);
  const saveTimeoutRef = useRef(null);
  const fileInputRef = useRef(null);
  const isInitialLoadRef = useRef(true);

  // --- States ---
  const [sheetsData, setSheetsData] = useState(defaultSheetsState);
  const [activeSheet, setActiveSheet] = useState("Sheet 1");
  const [isReady, setIsReady] = useState(false);
  const [fileName, setFileName] = useState("Untitled Spreadsheet");
  const [breadcrumbs, setBreadcrumbs] = useState([]);
  const [saveStatus, setSaveStatus] = useState("Saved");
  const [contentDoc, setContentDoc] = useState(null);
  const [zoom, setZoom] = useState(1.0);

  // Toolbar Formatting States
  const [activeFormatting, setActiveFormatting] = useState({
    bold: false,
    italic: false,
    underline: false,
    strike: false,
    fontFamily: "Arial",
    fontSize: "12px",
    align: "left",
    textColor: "#000000",
    fillColor: "#ffffff"
  });

  // Footer Stats
  const [stats, setStats] = useState({
    count: 0, sum: "-", avg: "-", min: "-", max: "-"
  });

  // Sidebar Chart Editor
  const [isChartSidebarOpen, setIsChartSidebarOpen] = useState(false);
  const [chartConfig, setChartConfig] = useState({
    type: "bar",
    range: "A1:B8",
    title: "Sales Report"
  });
  const [chartInstance, setChartInstance] = useState(null);

  // Dialog Modals
  const [dialog, setDialog] = useState({
    isOpen: false,
    title: "",
    contentHTML: "",
    onConfirm: null,
    showCancel: true,
    inputValue: ""
  });

  const getThemeFromUrl = () => {
    try {
      const url = new URL(window.location.href);
      let t = url.searchParams.get("theme");
      if (!t && window.location.hash.includes("?")) {
        const hashParams = new URLSearchParams(window.location.hash.split("?")[1]);
        t = hashParams.get("theme");
      }
      return t;
    } catch (e) {
      return null;
    }
  };

  // --- Theme Syncing ---
  const [theme, setTheme] = useState(() => {
    const urlTheme = getThemeFromUrl();
    if (urlTheme === "dark" || urlTheme === "light") return urlTheme;
    const preloadTheme = window.pluginAPI?.context?.theme;
    if (preloadTheme === "dark" || preloadTheme === "light") return preloadTheme;
    return localStorage.getItem('devscribe-sheet-theme') || 'light';
  });

  // Theme effect
  useEffect(() => {
    localStorage.setItem('devscribe-sheet-theme', theme);
    document.documentElement.setAttribute('data-theme', theme);
    document.documentElement.classList.remove('light-theme', 'dark-theme');
    document.documentElement.classList.add(theme + '-theme');
  }, [theme]);

  // Sync theme when parent window changes it
  useEffect(() => {
    const handleHashChange = () => {
      try {
        const url = new URL(window.location.href);
        const urlTheme = url.searchParams.get("theme");
        if (urlTheme === "dark" || urlTheme === "light") {
          setTheme(urlTheme);
        }
      } catch (e) {}
    };
    const handleMessage = (e) => {
      if (e.data && e.data.type === "theme-changed") {
        const newTheme = e.data.theme;
        if (newTheme === "dark" || newTheme === "light") {
          setTheme(newTheme);
        }
      }
    };
    window.addEventListener("hashchange", handleHashChange);
    window.addEventListener("message", handleMessage);
    handleHashChange();

    return () => {
      window.removeEventListener("hashchange", handleHashChange);
      window.removeEventListener("message", handleMessage);
    };
  }, []);

  // --- DevScribe Context Properties ---
  const isPreview = useMemo(() => {
    try {
      const url = new URL(window.location.href);
      let p = url.searchParams.get("preview");
      if (!p && window.location.hash.includes("?")) {
        const hashParams = new URLSearchParams(window.location.hash.split("?")[1]);
        p = hashParams.get("preview");
      }
      return p === "true";
    } catch (e) {
      return false;
    }
  }, []);

  const getFileId = () => {
    let id = window.pluginAPI?.context?.fileId;
    if (id) return id;
    try {
      const url = new URL(window.location.href);
      id = url.searchParams.get("fileId");
      if (!id && window.location.hash.includes("?")) {
        const hashParams = new URLSearchParams(window.location.hash.split("?")[1]);
        id = hashParams.get("fileId");
      }
    } catch (e) {}
    return id;
  };
  const fileId = getFileId();

  // Helper Refs to keep Handsontable callbacks aligned with React states
  const activeSheetRef = useRef(activeSheet);
  activeSheetRef.current = activeSheet;
  const sheetsDataRef = useRef(sheetsData);
  sheetsDataRef.current = sheetsData;

  // --- Document Loading Lifecycle ---
  useEffect(() => {
    if (isPreview) {
      if (window.self !== window.top) {
        let intervalId;
        const handlePreviewMsg = (e) => {
          if (e.data && e.data.type === 'LOAD_PREVIEW') {
            if (intervalId) {
              clearInterval(intervalId);
              intervalId = null;
            }
            const savedData = e.data.data;
            if (savedData && savedData.sheets) {
              setSheetsData(savedData.sheets);
              
              let targetSheet = activeSheetRef.current;
              if (isInitialLoadRef.current) {
                isInitialLoadRef.current = false;
                if (savedData.activeSheetName) {
                  targetSheet = savedData.activeSheetName;
                  setActiveSheet(targetSheet);
                }
              }
              if (savedData.title) setFileName(savedData.title);
              
              // Dynamically update HyperFormula and Handsontable data
              const hf = hfInstanceRef.current;
              if (hf) {
                Object.keys(savedData.sheets).forEach(sName => {
                  const sheetId = hf.getSheetId(sName);
                  if (sheetId !== null && sheetId !== undefined) {
                    try {
                      hf.setSheetContent(sheetId, savedData.sheets[sName].data);
                    } catch (err) {
                      console.warn('Failed setting formula content on sheet:', sName, err);
                    }
                  }
                });
              }
              if (hotInstanceRef.current && !hotInstanceRef.current.isDestroyed) {
                if (!savedData.sheets[targetSheet]) {
                  targetSheet = Object.keys(savedData.sheets)[0] || 'Sheet 1';
                  setActiveSheet(targetSheet);
                }
                const targetConfig = savedData.sheets[targetSheet];
                hotInstanceRef.current.getPlugin('formulas').switchSheet(targetSheet);
                if (targetConfig) {
                  hotInstanceRef.current.updateSettings({
                    colWidths: targetConfig.colWidths || undefined,
                    rowHeights: targetConfig.rowHeights || undefined
                  });
                }
              }
            }
            setIsReady(true);
          }
        };
        window.addEventListener('message', handlePreviewMsg);
        
        const sendReady = () => {
          window.parent.postMessage({ type: 'PREVIEW_READY' }, '*');
        };
        sendReady();
        intervalId = setInterval(sendReady, 250);

        return () => {
          window.removeEventListener('message', handlePreviewMsg);
          if (intervalId) clearInterval(intervalId);
        };
      } else {
        // Standalone browser preview testing
        const loadStandalonePreview = async () => {
          try {
            const localData = localStorage.getItem(`devscribe-sheet-local-${fileId || 'temp'}`);
            if (localData) {
              const parsed = JSON.parse(localData);
              if (parsed && parsed.sheets) {
                setSheetsData(parsed.sheets);
                if (parsed.activeSheetName) setActiveSheet(parsed.activeSheetName);
                if (parsed.title) setFileName(parsed.title);
              }
            }
          } catch (e) {
            console.warn("Failed loading standalone local preview data:", e);
          } finally {
            setIsReady(true);
          }
        };
        loadStandalonePreview();
        return;
      }
    }

    const loadInitialData = async () => {
      if (window.pluginAPI && fileId) {
        try {
          const fileInfo = await window.pluginAPI.getFileDetailsById(fileId);
          if (fileInfo && fileInfo.title) {
            setFileName(fileInfo.title);
          }

          if (window.pluginAPI.getNestedPath) {
            window.pluginAPI.getNestedPath({ fileId }).then((result) => {
              if (result) {
                const segs = [
                  ...result.folders.map((f) => ({ label: f.name, isFile: false })),
                  ...(result.file ? [{ label: result.file.title, isFile: true }] : []),
                ];
                setBreadcrumbs(segs);
              }
            }).catch(() => {});
          }

          const data = await window.pluginAPI.getDocumentsByParentFile(fileId);
          if (data && data.length > 0) {
            const document = data[0];
            setContentDoc(document);

            let savedData = document?.blocks?.[0]?.data;
            if (typeof savedData === 'string') {
              try {
                savedData = JSON.parse(savedData);
              } catch (e) {}
            }

            if (savedData && typeof savedData === 'object' && savedData.sheets) {
              setSheetsData(savedData.sheets);
              if (savedData.activeSheetName) setActiveSheet(savedData.activeSheetName);
              if (savedData.title) setFileName(savedData.title);
              if (savedData.chartConfig) setChartConfig(savedData.chartConfig);
            }
          }
        } catch (err) {
          console.warn('Failed to load sheet data:', err);
        } finally {
          setIsReady(true);
        }
      } else {
        setIsReady(true);
      }
    };

    setTimeout(loadInitialData, 100);
  }, [fileId, isPreview]);

  // --- Filename polling: refresh title every 5s from DevScribe to pick up renames ---
  useEffect(() => {
    if (!fileId || isPreview) return;
    const pollTitle = async () => {
      try {
        if (window.pluginAPI?.getFileDetailsById) {
          const info = await window.pluginAPI.getFileDetailsById(fileId);
          if (info?.title && info.title !== fileName) {
            setFileName(info.title);
          }
        }
        if (window.pluginAPI?.getNestedPath) {
          window.pluginAPI.getNestedPath({ fileId }).then((result) => {
            if (result) {
              const segs = [
                ...result.folders.map((f) => ({ label: f.name, isFile: false })),
                ...(result.file ? [{ label: result.file.title, isFile: true }] : []),
              ];
              setBreadcrumbs(segs);
            }
          }).catch(() => {});
        }
      } catch (e) {}
    };
    const intervalId = setInterval(pollTitle, 5000);
    return () => clearInterval(intervalId);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [fileId, isPreview]);

  // --- Document Saving Lifecycle ---
  const handleSave = useCallback(async (showNotification = true) => {
    if (isPreview) return;

    setSaveStatus("Saving...");
    
    // Package current sheet widths/heights
    const currentWidths = hotInstanceRef.current ? hotInstanceRef.current.getColHeader().map((_, i) => hotInstanceRef.current.getColWidth(i)) : null;
    const currentHeights = hotInstanceRef.current ? hotInstanceRef.current.getRowHeader().map((_, i) => hotInstanceRef.current.getRowHeight(i)) : null;

    const workbookData = {};
    Object.keys(sheetsDataRef.current).forEach(sheetName => {
      let content = [];
      if (hfInstanceRef.current) {
        const id = hfInstanceRef.current.getSheetId(sheetName);
        content = hfInstanceRef.current.getSheetSerialized(id);
      } else {
        content = sheetsDataRef.current[sheetName].data;
      }

      workbookData[sheetName] = {
        data: content,
        styles: sheetsDataRef.current[sheetName].styles || {},
        colWidths: sheetName === activeSheetRef.current ? currentWidths : sheetsDataRef.current[sheetName].colWidths,
        rowHeights: sheetName === activeSheetRef.current ? currentHeights : sheetsDataRef.current[sheetName].rowHeights
      };
    });

    const payloadData = {
      title: fileName,
      activeSheetName: activeSheetRef.current,
      sheets: workbookData,
      chartConfig
    };

    if (window.pluginAPI && window.pluginAPI.updateDocument && fileId) {
      const updatedContents = {
        version: "1.0.0",
        time: Date.now(),
        blocks: [{ type: "devscribe-sheet", data: payloadData }],
        parent_file: fileId,
        _id: contentDoc?._id,
      };

      try {
        await window.pluginAPI.updateDocument(fileId, [updatedContents]);
        setSaveStatus("Saved");
        if (showNotification && window.pluginAPI.notify) {
          window.pluginAPI.notify('Spreadsheet saved successfully', 'success');
        }
      } catch (err) {
        console.error('Failed to save document:', err);
        setSaveStatus("Error");
        if (showNotification && window.pluginAPI.notify) {
          window.pluginAPI.notify('Failed to save spreadsheet', 'error');
        }
      }
    } else {
      // Local Mock Save
      localStorage.setItem(`devscribe-sheet-local-${fileId || 'temp'}`, JSON.stringify(payloadData));
      setSaveStatus("Saved locally");
    }
  }, [fileName, chartConfig, fileId, contentDoc, isPreview]);

  // Save Debouncer
  const triggerAutoSave = useCallback(() => {
    if (saveTimeoutRef.current) {
      clearTimeout(saveTimeoutRef.current);
    }
    saveTimeoutRef.current = setTimeout(() => {
      handleSave(false);
    }, 1500);
  }, [handleSave]);

  // --- Zoom Helpers ---
  const handleZoomIn = useCallback(() => {
    setZoom(prev => Math.min(2.0, Number((prev + 0.1).toFixed(1))));
  }, []);

  const handleZoomOut = useCallback(() => {
    setZoom(prev => Math.max(0.5, Number((prev - 0.1).toFixed(1))));
  }, []);

  const handleZoomReset = useCallback(() => {
    setZoom(1.0);
  }, []);

  // Effect to re-render Handsontable when zoom changes
  useEffect(() => {
    const timer = setTimeout(() => {
      if (hotInstanceRef.current && !hotInstanceRef.current.isDestroyed) {
        hotInstanceRef.current.render();
      }
    }, 50);
    return () => clearTimeout(timer);
  }, [zoom]);

  // manual Ctrl+S & Zoom keyboard listeners
  useEffect(() => {
    const handleKeyDown = (e) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        handleSave(true);
      }
      if ((e.ctrlKey || e.metaKey) && (e.key === '=' || e.key === '+')) {
        e.preventDefault();
        handleZoomIn();
      }
      if ((e.ctrlKey || e.metaKey) && e.key === '-') {
        e.preventDefault();
        handleZoomOut();
      }
      if ((e.ctrlKey || e.metaKey) && e.key === '0') {
        e.preventDefault();
        handleZoomReset();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [handleSave, handleZoomIn, handleZoomOut, handleZoomReset]);

  // --- Grid and Formatting Helpers ---
  

  // Switch Sheets Action
  const switchSheet = (newName) => {
    if (!hotInstanceRef.current) return;
    const hot = hotInstanceRef.current;

    // Save dimensions of outgoing sheet
    const currentWidths = hot.getColHeader().map((_, i) => hot.getColWidth(i));
    const currentHeights = hot.getRowHeader().map((_, i) => hot.getRowHeight(i));

    setSheetsData(prev => {
      const updated = { ...prev };
      updated[activeSheet] = {
        ...updated[activeSheet],
        colWidths: currentWidths,
        rowHeights: currentHeights
      };
      return updated;
    });

    // Switch inside formulas plugin
    hot.getPlugin('formulas').switchSheet(newName);

    // Apply dimensions of incoming sheet
    const targetConfig = sheetsData[newName];
    hot.updateSettings({
      colWidths: targetConfig.colWidths || undefined,
      rowHeights: targetConfig.rowHeights || undefined
    });

    setActiveSheet(newName);
    hot.render();
    
    // Return focus
    setTimeout(() => {
      if (hot && !hot.isDestroyed) {
        hot.selectCell(0, 0);
      }
    }, 50);
  };

  // Add Sheet
  const addSheet = (name) => {
    if (sheetsData[name]) return;

    if (hfInstanceRef.current) {
      hfInstanceRef.current.addSheet(name);
      const id = hfInstanceRef.current.getSheetId(name);
      const blank = Array.from({ length: DEFAULT_ROWS }, () => Array(DEFAULT_COLS).fill(""));
      hfInstanceRef.current.setSheetContent(id, blank);
    }

    setSheetsData(prev => {
      const updated = { ...prev };
      updated[name] = {
        data: Array.from({ length: DEFAULT_ROWS }, () => Array(DEFAULT_COLS).fill("")),
        styles: {},
        colWidths: null,
        rowHeights: null
      };
      return updated;
    });

    setActiveSheet(name);
    setTimeout(() => {
      if (hotInstanceRef.current && !hotInstanceRef.current.isDestroyed) {
        hotInstanceRef.current.getPlugin('formulas').switchSheet(name);
        hotInstanceRef.current.render();
        hotInstanceRef.current.selectCell(0, 0);
      }
    }, 100);

    triggerAutoSave();
  };

  // Rename Sheet
  const renameSheet = (oldName, newName) => {
    if (oldName === newName) return;
    if (!newName || sheetsData[newName]) {
      alert("Invalid sheet name or name already exists.");
      return;
    }

    try {
      if (hfInstanceRef.current) {
        const id = hfInstanceRef.current.getSheetId(oldName);
        hfInstanceRef.current.renameSheet(id, newName);
      }

      setSheetsData(prev => {
        const updated = { ...prev };
        updated[newName] = updated[oldName];
        delete updated[oldName];
        return updated;
      });

      if (activeSheet === oldName) {
        setActiveSheet(newName);
      }
      triggerAutoSave();
    } catch (e) {
      alert("Failed to rename sheet: " + e.message);
    }
  };

  // Delete Sheet
  const deleteSheet = (name) => {
    const sheetNames = Object.keys(sheetsData);
    if (sheetNames.length <= 1) {
      alert("Workbook must contain at least one sheet.");
      return;
    }

    if (!window.confirm(`Are you sure you want to delete "${name}"?`)) return;

    try {
      if (hfInstanceRef.current) {
        const id = hfInstanceRef.current.getSheetId(name);
        hfInstanceRef.current.removeSheet(id);
      }

      let nextActive = activeSheet;
      if (activeSheet === name) {
        nextActive = sheetNames.find(n => n !== name);
      }

      setSheetsData(prev => {
        const updated = { ...prev };
        delete updated[name];
        return updated;
      });

      setActiveSheet(nextActive);
      setTimeout(() => {
        if (hotInstanceRef.current && !hotInstanceRef.current.isDestroyed) {
          hotInstanceRef.current.getPlugin('formulas').switchSheet(nextActive);
          hotInstanceRef.current.render();
          hotInstanceRef.current.selectCell(0, 0);
        }
      }, 100);
      triggerAutoSave();
    } catch (e) {
      alert("Failed to delete sheet: " + e.message);
    }
  };

  // Apply cell style formatting
  const applyCellFormatting = (styleKey, styleValue) => {
    if (!hotInstanceRef.current) return;
    const selected = hotInstanceRef.current.getSelected();
    if (!selected) return;

    const firstRange = selected[0];
    const fRow = Math.min(firstRange[0], firstRange[2]);
    const fCol = Math.min(firstRange[1], firstRange[3]);
    
    const currentSheetStyles = sheetsData[activeSheetRef.current]?.styles || {};
    const currentVal = currentSheetStyles[`${fRow}_${fCol}`]?.[styleKey];
    
    // Toggle check
    const newVal = (styleValue === undefined) ? !currentVal : styleValue;

    setSheetsData(prev => {
      const updated = { ...prev };
      const styles = { ...updated[activeSheetRef.current].styles };

      for (const range of selected) {
        const rStart = Math.min(range[0], range[2]);
        const rEnd = Math.max(range[0], range[2]);
        const cStart = Math.min(range[1], range[3]);
        const cEnd = Math.max(range[1], range[3]);

        for (let r = rStart; r <= rEnd; r++) {
          for (let c = cStart; c <= cEnd; c++) {
            const key = `${r}_${c}`;
            styles[key] = {
              ...(styles[key] || {}),
              [styleKey]: newVal
            };
          }
        }
      }

      updated[activeSheetRef.current] = {
        ...updated[activeSheetRef.current],
        styles
      };
      return updated;
    });

    setTimeout(() => {
      hotInstanceRef.current.render();
      triggerAutoSave();
    }, 50);
  };

  // Clear styles
  const handleClearStyles = () => {
    if (!hotInstanceRef.current) return;
    const selected = hotInstanceRef.current.getSelected();
    if (!selected) return;

    setSheetsData(prev => {
      const updated = { ...prev };
      const styles = { ...updated[activeSheetRef.current].styles };

      for (const range of selected) {
        const rStart = Math.min(range[0], range[2]);
        const rEnd = Math.max(range[0], range[2]);
        const cStart = Math.min(range[1], range[3]);
        const cEnd = Math.max(range[1], range[3]);

        for (let r = rStart; r <= rEnd; r++) {
          for (let c = cStart; c <= cEnd; c++) {
            const key = `${r}_${c}`;
            delete styles[key];
          }
        }
      }

      updated[activeSheetRef.current] = {
        ...updated[activeSheetRef.current],
        styles
      };
      return updated;
    });

    setTimeout(() => {
      hotInstanceRef.current.render();
      triggerAutoSave();
    }, 50);
  };

  // --- stats calculation ---
  const calculateSelectionStats = useCallback(() => {
    if (!hotInstanceRef.current) return;
    const selected = hotInstanceRef.current.getSelected();
    if (!selected) {
      setStats({ count: 0, sum: "-", avg: "-", min: "-", max: "-" });
      return;
    }

    let count = 0;
    let sum = 0;
    let numericCount = 0;
    let min = Infinity;
    let max = -Infinity;
    const visited = new Set();

    for (const range of selected) {
      const rStart = Math.min(range[0], range[2]);
      const rEnd = Math.max(range[0], range[2]);
      const cStart = Math.min(range[1], range[3]);
      const cEnd = Math.max(range[1], range[3]);

      for (let r = rStart; r <= rEnd; r++) {
        for (let c = cStart; c <= cEnd; c++) {
          const key = `${r}_${c}`;
          if (visited.has(key)) continue;
          visited.add(key);

          const val = hotInstanceRef.current.getDataAtCell(r, c);
          if (val !== null && val !== undefined && val !== "") {
            count++;
            const num = parseFloat(val);
            if (!isNaN(num)) {
              sum += num;
              numericCount++;
              if (num < min) min = num;
              if (num > max) max = num;
            }
          }
        }
      }
    }

    if (numericCount > 0) {
      setStats({
        count,
        sum: parseFloat(sum.toFixed(2)),
        avg: parseFloat((sum / numericCount).toFixed(2)),
        min,
        max
      });
    } else {
      setStats({ count, sum: "-", avg: "-", min: "-", max: "-" });
    }
  }, []);

  // --- Dynamic Chart Rendering ---
  const drawChart = useCallback(() => {
    if (!chartCanvasRef.current || !hotInstanceRef.current) return;
    const coords = parseA1Range(chartConfig.range);
    if (!coords) return;

    const { rStart, rEnd, cStart, cEnd } = coords;
    const rCount = rEnd - rStart + 1;
    const cCount = cEnd - cStart + 1;

    if (rCount < 2) return; // At least header + 1 data row

    const headers = [];
    for (let c = cStart; c <= cEnd; c++) {
      headers.push(hotInstanceRef.current.getDataAtCell(rStart, c) || `Col ${colIndexToLabel(c)}`);
    }

    const labels = [];
    for (let r = rStart + 1; r <= rEnd; r++) {
      labels.push(hotInstanceRef.current.getDataAtCell(r, cStart) || `Row ${r + 1}`);
    }

    const datasets = [];
    if (cCount === 1) {
      const dataVals = [];
      for (let r = rStart + 1; r <= rEnd; r++) {
        const val = parseFloat(hotInstanceRef.current.getDataAtCell(r, cStart));
        dataVals.push(isNaN(val) ? 0 : val);
      }
      datasets.push({
        label: headers[0],
        data: dataVals,
        backgroundColor: 'rgba(16, 124, 65, 0.15)',
        borderColor: 'rgba(16, 124, 65, 1)',
        borderWidth: 2,
        fill: true
      });
    } else {
      for (let c = cStart + 1; c <= cEnd; c++) {
        const dataVals = [];
        for (let r = rStart + 1; r <= rEnd; r++) {
          const val = parseFloat(hotInstanceRef.current.getDataAtCell(r, c));
          dataVals.push(isNaN(val) ? 0 : val);
        }

        const colorPalettes = [
          { bg: 'rgba(26, 115, 232, 0.15)', border: 'rgba(26, 115, 232, 1)' }, // Blue
          { bg: 'rgba(16, 124, 65, 0.15)', border: 'rgba(16, 124, 65, 1)' },   // Green
          { bg: 'rgba(244, 180, 0, 0.15)', border: 'rgba(244, 180, 0, 1)' },   // Yellow
          { bg: 'rgba(219, 68, 85, 0.15)', border: 'rgba(219, 68, 85, 1)' }    // Red
        ];
        const colors = colorPalettes[(c - cStart - 1) % colorPalettes.length];

        datasets.push({
          label: headers[c - cStart],
          data: dataVals,
          backgroundColor: colors.bg,
          borderColor: colors.border,
          borderWidth: 2,
          fill: true
        });
      }
    }

    const ctx = chartCanvasRef.current.getContext('2d');
    if (chartInstance) {
      chartInstance.destroy();
    }

    const newChart = new Chart(ctx, {
      type: chartConfig.type,
      data: { labels, datasets },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          title: {
            display: true,
            text: chartConfig.title,
            font: { size: 14, weight: 'bold', family: "'Inter', sans-serif" }
          },
          legend: { position: 'bottom' }
        },
        scales: (chartConfig.type !== 'pie' && chartConfig.type !== 'doughnut' && chartConfig.type !== 'radar') ? {
          y: { beginAtZero: true },
          x: { grid: { display: false } }
        } : {}
      }
    });

    setChartInstance(newChart);
  }, [chartConfig, chartInstance]);

  // Render chart on config updates
  useEffect(() => {
    if (isChartSidebarOpen && isReady) {
      setTimeout(drawChart, 100);
    }
  }, [isChartSidebarOpen, chartConfig.type, chartConfig.range, chartConfig.title, isReady, drawChart]);

  const triggerAutoSaveRef = useRef(triggerAutoSave);
  triggerAutoSaveRef.current = triggerAutoSave;

  const drawChartRef = useRef(drawChart);
  drawChartRef.current = drawChart;

  const calculateSelectionStatsRef = useRef(calculateSelectionStats);
  calculateSelectionStatsRef.current = calculateSelectionStats;

  const isChartSidebarOpenRef = useRef(isChartSidebarOpen);
  isChartSidebarOpenRef.current = isChartSidebarOpen;

  // --- Mounting Handsontable Grid ---
  useEffect(() => {
    if (!isReady || !containerRef.current) return;

    // Build HyperFormula engine
    const hf = HyperFormula.buildEmpty({
      licenseKey: 'internal-use-in-handsontable',
    });
    hfInstanceRef.current = hf;

    // Load sheets content in HyperFormula
    Object.keys(sheetsDataRef.current).forEach(sheetName => {
      hf.addSheet(sheetName);
      const id = hf.getSheetId(sheetName);
      hf.setSheetContent(id, sheetsDataRef.current[sheetName].data);
    });

    // Initialize Handsontable
    const hot = new Handsontable(containerRef.current, {
      data: sheetsDataRef.current[activeSheetRef.current].data,
      colHeaders: true,
      rowHeaders: true,
      width: '100%',
      height: '100%',
      rowHeights: 24,
      colWidths: 110,
      
      // grid plugins
      manualColumnResize: true,
      manualRowResize: true,
      contextMenu: !isPreview,
      dropdownMenu: true,
      columnSorting: true,
      filters: true,
      readOnly: isPreview,
      outsideClickDeselects: false,
      
      formulas: {
        engine: hf,
        sheetName: activeSheetRef.current
      },
      
      cells(row, col, prop) {
        const cellProperties = {};
        cellProperties.renderer = (instance, TD, row, col, prop, value, cellProperties) => {
          Handsontable.renderers.getRenderer('text')(instance, TD, row, col, prop, value, cellProperties);
          
          // Reset styling properties
          TD.style.fontWeight = '';
          TD.style.fontStyle = '';
          TD.style.textDecoration = '';
          TD.style.textAlign = '';
          TD.style.color = '';
          TD.style.backgroundColor = '';
          TD.style.fontFamily = '';
          TD.style.fontSize = '';
          
          const currentSheetConfig = sheetsDataRef.current[activeSheetRef.current];
          if (currentSheetConfig && currentSheetConfig.styles) {
            const key = `${row}_${col}`;
            const style = currentSheetConfig.styles[key];
            if (style) {
              if (style.bold) TD.style.fontWeight = 'bold';
              if (style.italic) TD.style.fontStyle = 'italic';
              
              let decor = [];
              if (style.underline) decor.push('underline');
              if (style.strike) decor.push('line-through');
              if (decor.length > 0) TD.style.textDecoration = decor.join(' ');
              
              if (style.align) TD.style.textAlign = style.align;
              if (style.color) TD.style.color = style.color;
              if (style.background) TD.style.backgroundColor = style.background;
              if (style.fontFamily) TD.style.fontFamily = style.fontFamily;
              if (style.fontSize) TD.style.fontSize = style.fontSize;
            }
          }
        };
        return cellProperties;
      },
      licenseKey: 'non-commercial-and-evaluation'
    });

    hotInstanceRef.current = hot;

    // --- Hooks Registration ---

    hot.addHook('afterSelection', (r, c, r2, c2) => {
      // Address box
      const activeCellAddressEl = document.getElementById('active-cell-address');
      if (activeCellAddressEl) {
        activeCellAddressEl.textContent = `${colIndexToLabel(c)}${r + 1}`;
      }
      
      // Formula Bar value
      const formulaInputEl = document.getElementById('formula-input');
      if (formulaInputEl) {
        const rawValue = hot.getSourceDataAtCell(r, c);
        formulaInputEl.value = (rawValue === null || rawValue === undefined) ? '' : rawValue;
      }

      // Update Toolbar Selection Styles
      const currentSheetConfig = sheetsDataRef.current[activeSheetRef.current];
      const styles = currentSheetConfig && currentSheetConfig.styles ? (currentSheetConfig.styles[`${r}_${c}`] || {}) : {};
      setActiveFormatting({
        bold: !!styles.bold,
        italic: !!styles.italic,
        underline: !!styles.underline,
        strike: !!styles.strike,
        fontFamily: styles.fontFamily || "Arial",
        fontSize: styles.fontSize || "12px",
        align: styles.align || "left",
        textColor: styles.color || "#000000",
        fillColor: styles.background || "#ffffff"
      });

      calculateSelectionStatsRef.current();

      // Range pre-fill inside Sidebar config
      const rStart = Math.min(r, r2);
      const rEnd = Math.max(r, r2);
      const cStart = Math.min(c, c2);
      const cEnd = Math.max(c, c2);
      setChartConfig(prev => ({
        ...prev,
        range: `${colIndexToLabel(cStart)}${rStart + 1}:${colIndexToLabel(cEnd)}${rEnd + 1}`
      }));
    });

    hot.addHook('afterChange', (changes, source) => {
      if (source === 'loadData') return;
      
      calculateSelectionStatsRef.current();
      triggerAutoSaveRef.current();

      // Sync active chart if exists
      if (isChartSidebarOpenRef.current) {
        setTimeout(() => {
          if (drawChartRef.current) {
            drawChartRef.current();
          }
        }, 100);
      }
    });

    hot.addHook('afterColumnResize', (newSize, col) => {
      setSheetsData(prev => {
        const updated = { ...prev };
        if (!updated[activeSheetRef.current].colWidths) {
          updated[activeSheetRef.current].colWidths = hot.getColHeader().map((_, i) => hot.getColWidth(i));
        }
        updated[activeSheetRef.current].colWidths[col] = newSize;
        return updated;
      });
      triggerAutoSaveRef.current();
    });

    hot.addHook('afterRowResize', (newSize, row) => {
      setSheetsData(prev => {
        const updated = { ...prev };
        if (!updated[activeSheetRef.current].rowHeights) {
          updated[activeSheetRef.current].rowHeights = hot.getRowHeader().map((_, i) => hot.getRowHeight(i));
        }
        updated[activeSheetRef.current].rowHeights[row] = newSize;
        return updated;
      });
      triggerAutoSaveRef.current();
    });

    hot.addHook('afterRender', () => {
      if (isPreview) {
        const wtHider = containerRef.current?.querySelector('.wtHider');
        if (wtHider) {
          const contentHeight = wtHider.offsetHeight;
          const targetHeight = Math.min(800, Math.max(300, contentHeight + 15 + 38));
          window.parent.postMessage({ type: 'RESIZE_PREVIEW', height: targetHeight }, '*');
        }
      }
    });

    // Select initial cell
    setTimeout(() => {
      if (hotInstanceRef.current && !hotInstanceRef.current.isDestroyed) {
        hotInstanceRef.current.selectCell(0, 0);
      }
    }, 50);

    return () => {
      if (hotInstanceRef.current) {
        hotInstanceRef.current.isDestroyed = true;
        hotInstanceRef.current.destroy();
        hotInstanceRef.current = null;
      }
    };
  }, [isReady, isPreview]);

  // --- Event Listeners for UI Inputs ---
  
  const handleFormulaEnter = (e) => {
    if (e.key === 'Enter') {
      const selected = hotInstanceRef.current ? hotInstanceRef.current.getSelected() : null;
      if (selected) {
        const active = hotInstanceRef.current.getSelectedRangeLast();
        if (active) {
          hotInstanceRef.current.setDataAtCell(active.highlight.row, active.highlight.col, e.target.value);
          hotInstanceRef.current.render();
        }
      }
      e.target.blur();
      // Return spreadsheet focus
      setTimeout(() => {
        if (hotInstanceRef.current && !hotInstanceRef.current.isDestroyed) {
          const active = hotInstanceRef.current.getSelectedRangeLast();
          if (active) {
            hotInstanceRef.current.selectCell(active.highlight.row, active.highlight.col);
          }
        }
      }, 50);
    }
  };

  // Local Import / Export Binds
  const handleCSVExport = () => {
    if (!hotInstanceRef.current) return;
    const data = hotInstanceRef.current.getData();
    let csvContent = "data:text/csv;charset=utf-8,";
    data.forEach(row => {
      const rowStr = row.map(cell => {
        let str = (cell === null || cell === undefined) ? "" : String(cell);
        if (str.includes(",") || str.includes('"') || str.includes('\n')) {
          str = '"' + str.replace(/"/g, '""') + '"';
        }
        return str;
      }).join(",");
      csvContent += rowStr + "\r\n";
    });
    const encoded = encodeURI(csvContent);
    const link = document.createElement("a");
    link.setAttribute("href", encoded);
    link.setAttribute("download", `${fileName}.csv`);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const handleJSONExport = () => {
    const workbookData = {};
    Object.keys(sheetsData).forEach(sheetName => {
      let content = [];
      if (hfInstanceRef.current) {
        const id = hfInstanceRef.current.getSheetId(sheetName);
        content = hfInstanceRef.current.getSheetSerialized(id);
      } else {
        content = sheetsData[sheetName].data;
      }
      workbookData[sheetName] = {
        data: content,
        styles: sheetsData[sheetName].styles || {},
        colWidths: sheetsData[sheetName].colWidths,
        rowHeights: sheetsData[sheetName].rowHeights
      };
    });

    const payload = {
      title: fileName,
      activeSheetName: activeSheet,
      sheets: workbookData
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.setAttribute("href", url);
    link.setAttribute("download", `${fileName}.json`);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const handleCSVImport = (file) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const text = e.target.result;
      const lines = text.split(/\r\n|\n/);
      const parsed = [];
      for (const line of lines) {
        if (!line.trim()) continue;
        const row = [];
        let insideQuotes = false;
        let entry = "";
        for (let i = 0; i < line.length; i++) {
          const char = line[i];
          if (char === '"') {
            insideQuotes = !insideQuotes;
          } else if (char === ',' && !insideQuotes) {
            row.push(entry.trim());
            entry = "";
          } else {
            entry += char;
          }
        }
        row.push(entry.trim());
        parsed.push(row);
      }
      
      // Load into Handsontable
      if (hotInstanceRef.current) {
        hotInstanceRef.current.loadData(parsed);
        // Clear styles
        setSheetsData(prev => {
          const updated = { ...prev };
          updated[activeSheet].styles = {};
          return updated;
        });
        setTimeout(() => {
          hotInstanceRef.current.render();
        }, 50);
      }
    };
    reader.readAsText(file);
  };

  const handleXLSXImport = (file) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const parsed = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
        
        // Pad rows to match grid columns
        const maxCols = parsed.reduce((max, row) => Math.max(max, row.length), 0);
        const padded = parsed.map(row => {
          const r = [...row];
          while (r.length < maxCols) r.push('');
          return r;
        });

        if (hotInstanceRef.current) {
          hotInstanceRef.current.loadData(padded);
          setSheetsData(prev => {
            const updated = { ...prev };
            updated[activeSheet] = { ...updated[activeSheet], styles: {}, data: padded };
            return updated;
          });
          setTimeout(() => {
            if (hotInstanceRef.current && !hotInstanceRef.current.isDestroyed) {
              hotInstanceRef.current.render();
              hotInstanceRef.current.selectCell(0, 0);
            }
          }, 50);
        }
      } catch (err) {
        alert('Failed to import file: ' + err.message);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleJSONImport = (file) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const payload = JSON.parse(e.target.result);
        if (!payload.sheets || !payload.activeSheetName) {
          alert("Invalid spreadsheet JSON configuration");
          return;
        }

        setFileName(payload.title || "Untitled Spreadsheet");
        setSheetsData(payload.sheets);
        setActiveSheet(payload.activeSheetName);

        // Re-mount HyperFormula contents
        const hf = hfInstanceRef.current;
        if (hf) {
          // Re-create HF to prevent conflict
          const newHf = HyperFormula.buildEmpty({ licenseKey: 'internal-use-in-handsontable' });
          hfInstanceRef.current = newHf;
          Object.keys(payload.sheets).forEach(s => {
            newHf.addSheet(s);
            newHf.setSheetContent(newHf.getSheetId(s), payload.sheets[s].data);
          });
          
          if (hotInstanceRef.current) {
            hotInstanceRef.current.updateSettings({
              formulas: {
                engine: newHf,
                sheetName: payload.activeSheetName
              },
              colWidths: payload.sheets[payload.activeSheetName].colWidths || undefined,
              rowHeights: payload.sheets[payload.activeSheetName].rowHeights || undefined
            });
          }
        }
        
        setTimeout(() => {
          if (hotInstanceRef.current && !hotInstanceRef.current.isDestroyed) {
            hotInstanceRef.current.render();
            hotInstanceRef.current.selectCell(0, 0);
          }
        }, 100);
      } catch (err) {
        alert("Failed to parse JSON file: " + err.message);
      }
    };
    reader.readAsText(file);
  };

  const triggerImportClick = () => {
    if (fileInputRef.current) fileInputRef.current.click();
  };

  const handleFileChange = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    if (file.name.endsWith('.csv')) {
      handleCSVImport(file);
    } else if (file.name.endsWith('.json')) {
      handleJSONImport(file);
    } else if (file.name.endsWith('.xlsx') || file.name.endsWith('.xls')) {
      handleXLSXImport(file);
    }
    e.target.value = ''; // Reset
  };

  // --- Programmatic Modals ---
  const showModalDialog = (title, bodyHTML, onConfirm, showCancel = true) => {
    setDialog({
      isOpen: true,
      title,
      contentHTML: bodyHTML,
      onConfirm,
      showCancel,
      inputValue: ""
    });
  };

  const handleDialogConfirm = () => {
    if (dialog.onConfirm) {
      dialog.onConfirm(dialog.inputValue || true);
    }
    setDialog(prev => ({ ...prev, isOpen: false }));
  };

  return (
    <div className={`App ${theme}-theme ${isPreview ? 'preview-mode' : ''}`} data-theme={theme}>
      
      {/* Header (Hidden in preview) */}
      {!isPreview && (
        <header className="readdy-light-topbar sheet-topbar">
          {/* Left: breadcrumb path */}
          <div className="topbar-left">
            <nav
              style={{
                display: 'flex',
                alignItems: 'center',
                gap: 0,
                fontSize: 12,
                color: '#9ca3af',
                overflow: 'visible',
                flexWrap: 'nowrap',
              }}
              aria-label="file path"
            >
              <i className="ri-folder-open-line" style={{ marginRight: 6, fontSize: 11, opacity: 0.7, color: '#9ca3af' }}></i>
              {(breadcrumbs.length > 0
                ? breadcrumbs
                : [{ label: fileName, isFile: true }]
              ).map((seg, idx) => (
                <React.Fragment key={idx}>
                  {!seg.isFile && (
                    <>
                      <span
                        className="breadcrumb-folder"
                        style={{ whiteSpace: 'nowrap', display: 'inline-flex', alignItems: 'center', fontSize: 12, fontWeight: 500 }}
                        title={seg.label}
                      >
                        {seg.label}
                      </span>
                      <span className="breadcrumb-chevron" style={{ userSelect: 'none' }}>›</span>
                    </>
                  )}
                  {seg.isFile && (
                    <span
                      className="breadcrumb-file"
                      style={{ whiteSpace: 'nowrap', fontSize: 13 }}
                      title={seg.label}
                    >
                      {seg.label}
                    </span>
                  )}
                </React.Fragment>
              ))}
            </nav>
          </div>

          {/* Center: save status */}
          <div className="topbar-center">
            <div className="save-status-container">
              {saveStatus === 'Saved' && (
                <span className="save-status saved" title="All changes saved">
                  <i className="ri-checkbox-circle-fill"></i>
                  Saved
                </span>
              )}
              {saveStatus === 'Saving...' && (
                <span className="save-status saving" title="Saving changes...">
                  <i className="ri-loader-4-line ri-spin"></i>
                  Saving
                </span>
              )}
              {saveStatus === 'Error' && (
                <span className="save-status error" title="Save failed">
                  <i className="ri-error-warning-fill"></i>
                  Save Error
                </span>
              )}
            </div>
          </div>

          {/* Right: menus */}
          <div className="topbar-right sheet-menu-bar">
            <div className="sheet-menu-item">File
              <div className="sheet-menu-dropdown">
                <div className="dropdown-action" onClick={() => {
                  if (window.confirm("Start clean spreadsheet? Unsaved changes will be lost.")) {
                    setSheetsData(defaultSheetsState);
                    setActiveSheet("Sheet 1");
                    setFileName("Untitled Spreadsheet");
                    setTimeout(() => {
                      if (hotInstanceRef.current && !hotInstanceRef.current.isDestroyed) {
                        hotInstanceRef.current.loadData(getInitialGridData());
                        hotInstanceRef.current.render();
                      }
                    }, 100);
                    triggerAutoSave();
                  }
                }}>New spreadsheet</div>
                <div className="dropdown-action" onClick={triggerImportClick}>Import File...</div>
                <div className="dropdown-divider"></div>
                <div className="dropdown-action" onClick={handleCSVExport}>Download CSV</div>
                <div className="dropdown-action" onClick={handleJSONExport}>Download JSON</div>
              </div>
            </div>

            <div className="sheet-menu-item">Edit
              <div className="sheet-menu-dropdown">
                <div className="dropdown-action" onClick={() => hotInstanceRef.current && hotInstanceRef.current.undo()}>Undo <span className="shortcut">Ctrl+Z</span></div>
                <div className="dropdown-action" onClick={() => hotInstanceRef.current && hotInstanceRef.current.redo()}>Redo <span className="shortcut">Ctrl+Y</span></div>
                <div className="dropdown-divider"></div>
                <div className="dropdown-action" onClick={() => {
                  if (window.confirm("Clear all cells inside this sheet?")) {
                    if (hotInstanceRef.current) {
                      const empty = Array.from({ length: DEFAULT_ROWS }, () => Array(DEFAULT_COLS).fill(""));
                      hotInstanceRef.current.loadData(empty);
                      setSheetsData(prev => {
                        const updated = { ...prev };
                        updated[activeSheet].styles = {};
                        return updated;
                      });
                      hotInstanceRef.current.render();
                      triggerAutoSave();
                    }
                  }
                }}>Clear current sheet</div>
              </div>
            </div>

            <div className="sheet-menu-item">Insert
              <div className="sheet-menu-dropdown">
                <div className="dropdown-action" onClick={() => hotInstanceRef.current && hotInstanceRef.current.alter('insert_row_above', hotInstanceRef.current.getSelected() ? Math.min(hotInstanceRef.current.getSelected()[0][0], hotInstanceRef.current.getSelected()[0][2]) : 0, 1)}>Row above</div>
                <div className="dropdown-action" onClick={() => hotInstanceRef.current && hotInstanceRef.current.alter('insert_row_below', hotInstanceRef.current.getSelected() ? Math.max(hotInstanceRef.current.getSelected()[0][0], hotInstanceRef.current.getSelected()[0][2]) : hotInstanceRef.current.countRows()-1, 1)}>Row below</div>
                <div className="dropdown-action" onClick={() => hotInstanceRef.current && hotInstanceRef.current.alter('insert_col_start', hotInstanceRef.current.getSelected() ? Math.min(hotInstanceRef.current.getSelected()[0][1], hotInstanceRef.current.getSelected()[0][3]) : 0, 1)}>Column left</div>
                <div className="dropdown-action" onClick={() => hotInstanceRef.current && hotInstanceRef.current.alter('insert_col_start', hotInstanceRef.current.getSelected() ? Math.max(hotInstanceRef.current.getSelected()[0][1], hotInstanceRef.current.getSelected()[0][3])+1 : hotInstanceRef.current.countCols(), 1)}>Column right</div>
                <div className="dropdown-divider"></div>
                <div className="dropdown-action" onClick={() => setIsChartSidebarOpen(true)}>Chart...</div>
              </div>
            </div>

            <div className="sheet-menu-item">Help
              <div className="sheet-menu-dropdown">
                <div className="dropdown-action" onClick={() => showModalDialog("About DevScribe Sheets", null, null, false)}>About DevScribe Sheets</div>
                <div className="dropdown-action" onClick={() => showModalDialog("Supported Formulas", null, null, false)}>Supported Formulas</div>
              </div>
            </div>
          </div>
        </header>
      )}

      {/* Toolbar (Hidden in preview) */}
      {!isPreview && (
        <div className="toolbar">
          <button className="toolbar-btn" title="Undo (Ctrl+Z)" onClick={() => hotInstanceRef.current && hotInstanceRef.current.undo()}>
            <svg viewBox="0 0 24 24"><path d="M12.5 8c-2.65 0-5.05.99-6.9 2.6L2 7v9h9l-3.62-3.62c1.39-1.16 3.16-1.88 5.12-1.88 3.54 0 6.55 2.31 7.6 5.5l2.37-.78C21.08 11.03 17.15 8 12.5 8z"/></svg>
          </button>
          <button className="toolbar-btn" title="Redo (Ctrl+Y)" onClick={() => hotInstanceRef.current && hotInstanceRef.current.redo()}>
            <svg viewBox="0 0 24 24"><path d="M18.4 10.6C16.55 8.99 14.15 8 11.5 8c-4.65 0-8.58 3.03-9.96 7.22L3.9 16c1.05-3.19 4.05-5.5 7.6-5.5 1.96 0 3.73.72 5.12 1.88L13 16h9V7l-3.6 3.6z"/></svg>
          </button>

          <div className="toolbar-separator"></div>

          {/* Zoom controls */}
          <button className="toolbar-btn" title="Zoom Out (Ctrl+-)" onClick={handleZoomOut}>
            <svg viewBox="0 0 24 24"><path d="M19 13H5v-2h14v2z"/></svg>
          </button>
          <select 
            className="toolbar-select zoom-select" 
            value={`${Math.round(zoom * 100)}%`} 
            onChange={(e) => {
              const val = parseInt(e.target.value, 10);
              setZoom(val / 100);
            }}
            title="Zoom"
          >
            <option value="50%">50%</option>
            <option value="75%">75%</option>
            <option value="90%">90%</option>
            <option value="100%">100%</option>
            <option value="125%">125%</option>
            <option value="150%">150%</option>
            <option value="200%">200%</option>
          </select>
          <button className="toolbar-btn" title="Zoom In (Ctrl+=)" onClick={handleZoomIn}>
            <svg viewBox="0 0 24 24"><path d="M19 13h-6v6h-2v-6H5v-2h6V5h2v6h6v2z"/></svg>
          </button>

          <div className="toolbar-separator"></div>

          {/* Font selection */}
          <select 
            className="toolbar-select font-family-select" 
            value={activeFormatting.fontFamily} 
            onChange={(e) => applyCellFormatting('fontFamily', e.target.value)}
          >
            <option value="Arial">Arial</option>
            <option value="'Inter', sans-serif">Inter</option>
            <option value="Georgia">Georgia</option>
            <option value="'Courier New', Courier, monospace">Courier New</option>
            <option value="'Times New Roman', Times, serif">Times New Roman</option>
            <option value="Verdana">Verdana</option>
          </select>

          <select 
            className="toolbar-select font-size-select" 
            value={activeFormatting.fontSize} 
            onChange={(e) => applyCellFormatting('fontSize', e.target.value)}
          >
            <option value="9px">9</option>
            <option value="10px">10</option>
            <option value="11px">11</option>
            <option value="12px">12</option>
            <option value="14px">14</option>
            <option value="16px">16</option>
            <option value="18px">18</option>
            <option value="24px">24</option>
          </select>

          <div className="toolbar-separator"></div>

          {/* Bold Italic Underline Strike */}
          <button 
            className={`toolbar-btn ${activeFormatting.bold ? 'active' : ''}`} 
            title="Bold (Ctrl+B)"
            onClick={() => applyCellFormatting('bold')}
          >
            <svg viewBox="0 0 24 24"><path d="M15.6 10.79c.97-.67 1.65-1.77 1.65-2.79 0-2.26-1.75-4-4-4H7v14h7.04c2.09 0 3.71-1.7 3.71-3.79 0-1.52-.86-2.82-2.15-3.42zM10 6.5h3c.83 0 1.5.67 1.5 1.5s-.67 1.5-1.5 1.5h-3v-3zm3.5 9H10v-3h3.5c.83 0 1.5.67 1.5 1.5s-.67 1.5-1.5 1.5z"/></svg>
          </button>
          <button 
            className={`toolbar-btn ${activeFormatting.italic ? 'active' : ''}`} 
            title="Italic (Ctrl+I)"
            onClick={() => applyCellFormatting('italic')}
          >
            <svg viewBox="0 0 24 24"><path d="M10 4v3h2.21l-3.42 8H6v3h8v-3h-2.21l3.42-8H18V4z"/></svg>
          </button>
          <button 
            className={`toolbar-btn ${activeFormatting.underline ? 'active' : ''}`} 
            title="Underline (Ctrl+U)"
            onClick={() => applyCellFormatting('underline')}
          >
            <svg viewBox="0 0 24 24"><path d="M12 17c3.31 0 6-2.69 6-6V3h-2.5v8c0 1.93-1.57 3.5-3.5 3.5S8.5 12.93 8.5 11V3H6v8c0 3.31 2.69 6 6 6zm-7 2v2h14v-2H5z"/></svg>
          </button>
          <button 
            className={`toolbar-btn ${activeFormatting.strike ? 'active' : ''}`} 
            title="Strikethrough"
            onClick={() => applyCellFormatting('strike')}
          >
            <svg viewBox="0 0 24 24"><path d="M10 19h4v-3h-4v3zM5 4v3h5v3h4V7h5V4H5zm-1 8h16v-2H4v2z"/></svg>
          </button>

          <div className="toolbar-separator"></div>

          {/* Color pickers */}
          <div className="color-picker-wrapper" title="Text color">
            <button className="toolbar-btn">
              <svg viewBox="0 0 24 24">
                <path d="M11 3L5.5 17h2.25l1.12-3h6.25l1.12 3h2.25L13 3h-2zm-1.38 9L12 5.67 14.38 12H9.62z"/>
                <path d="M2 20h20v4H2v-4z" fill={activeFormatting.textColor}/>
              </svg>
              <input 
                type="color" 
                className="color-input" 
                value={activeFormatting.textColor} 
                onChange={(e) => applyCellFormatting('color', e.target.value)}
              />
            </button>
          </div>

          <div className="color-picker-wrapper" title="Fill color">
            <button className="toolbar-btn">
              <svg viewBox="0 0 24 24">
                <path d="M16.56 8.94L7.62 0 6.21 1.41l2.38 2.38-5.15 5.15c-.59.59-.59 1.54 0 2.12l5.5 5.5c.29.29.68.44 1.06.44s.77-.15 1.06-.44l5.5-5.5c.59-.58.59-1.53 0-2.12zM5.27 10.44L10 5.71l4.73 4.73H5.27zM9 16c0 .55.45 1 1 1s1-.45 1-1h-2zm10.12-3.12c0 2.2-1.78 3.98-3.98 3.98s-3.98-1.78-3.98-3.98 1.78-3.98 3.98-3.98 3.98 1.78 3.98 3.98z"/>
                <path d="M2 20h20v4H2v-4z" fill={activeFormatting.fillColor}/>
              </svg>
              <input 
                type="color" 
                className="color-input" 
                value={activeFormatting.fillColor} 
                onChange={(e) => applyCellFormatting('background', e.target.value)}
              />
            </button>
          </div>

          <div className="toolbar-separator"></div>

          {/* Alignments */}
          <button className={`toolbar-btn ${activeFormatting.align === 'left' ? 'active' : ''}`} title="Align left" onClick={() => applyCellFormatting('align', 'left')}>
            <svg viewBox="0 0 24 24"><path d="M15 15H3v2h12v-2zm0-8H3v2h12V7zM3 13h18v-2H3v2zm0 8h18v-2H3v2zM3 3v2h18V3H3z"/></svg>
          </button>
          <button className={`toolbar-btn ${activeFormatting.align === 'center' ? 'active' : ''}`} title="Align center" onClick={() => applyCellFormatting('align', 'center')}>
            <svg viewBox="0 0 24 24"><path d="M7 15v2h10v-2H7zm-4-4v2h18v-2H3zm4-4v2h10V7H7zm-4 12v2h18v-2H3zM3 3v2h18V3H3z"/></svg>
          </button>
          <button className={`toolbar-btn ${activeFormatting.align === 'right' ? 'active' : ''}`} title="Align right" onClick={() => applyCellFormatting('align', 'right')}>
            <svg viewBox="0 0 24 24"><path d="M9 15v2h12v-2H9zm-6-4v2h18v-2H3zm6-8v2h12V3H9zm-6 8v2h18v-2H3zm6 8v2h12v-2H9z"/></svg>
          </button>

          <div className="toolbar-separator"></div>

          {/* Row modify actions */}
          <button className="toolbar-btn" title="Add Row Below" onClick={() => hotInstanceRef.current && hotInstanceRef.current.alter('insert_row_below', hotInstanceRef.current.getSelected() ? Math.max(hotInstanceRef.current.getSelected()[0][0], hotInstanceRef.current.getSelected()[0][2]) : hotInstanceRef.current.countRows()-1, 1)}>
            <svg viewBox="0 0 24 24"><path d="M19 13h-6v6h-2v-6H5v-2h6V5h2v6h6v2z"/></svg>
          </button>
          <button className="toolbar-btn" title="Delete Row" onClick={() => hotInstanceRef.current && hotInstanceRef.current.getSelected() && hotInstanceRef.current.alter('remove_row', Math.min(hotInstanceRef.current.getSelected()[0][0], hotInstanceRef.current.getSelected()[0][2]), Math.abs(hotInstanceRef.current.getSelected()[0][0] - hotInstanceRef.current.getSelected()[0][2])+1)}>
            <svg viewBox="0 0 24 24"><path d="M6 19c0 1.1.9 2 2 2h8c1.1 0 2-.9 2-2V7H6v12zM19 4h-3.5l-1-1h-5l-1 1H5v2h14V4z"/></svg>
          </button>

          <div className="toolbar-separator"></div>

          {/* Formatting clear & Chart */}
          <button className="toolbar-btn" title="Clear formatting" onClick={handleClearStyles}>
            <svg viewBox="0 0 24 24"><path d="M19.44 9.03L15.35 4.94c-.78-.78-2.05-.78-2.83 0L3.97 13.48c-.78.78-.78 2.05 0 2.83L8.06 20.4c.78.78 2.05.78 2.83 0l8.55-8.55c.79-.78.79-2.04 0-2.82zM15.42 20H22v-2h-4.3l-2.28 2zM9.48 18.99L5.39 14.9l8.03-8.03 4.09 4.09-8.03 8.03z"/></svg>
          </button>
          <button className="toolbar-btn" title="Toggle Chart Editor" onClick={() => setIsChartSidebarOpen(prev => !prev)}>
            <svg viewBox="0 0 24 24"><path d="M19 3H5c-1.1 0-2 .9-2 2v14c0 1.1.9 2 2 2h14c1.1 0 2-.9 2-2V5c0-1.1-.9-2-2-2zM9 17H7v-7h2v7zm4 0h-2V7h2v10zm4 0h-2v-4h2v4z"/></svg>
          </button>

          <div className="toolbar-separator" style={{ marginLeft: 'auto' }}></div>
          <button className="toolbar-btn" title="Export CSV" onClick={handleCSVExport} style={{ color: 'var(--accent-color)' }}>
            <svg viewBox="0 0 24 24"><path d="M19.35 10.04C18.67 6.59 15.64 4 12 4 9.11 4 6.6 5.64 5.35 8.04 2.34 8.36 0 10.91 0 14c0 3.31 2.69 6 6 6h13c2.76 0 5-2.24 5-5 0-2.64-2.05-4.78-4.65-4.96zM17 13l-5 5-5-5h3V9h4v4h3z"/></svg>
          </button>
        </div>
      )}

      {/* Formula Bar (Hidden in preview) */}
      {!isPreview && (
        <div className="formula-bar">
          <div className="cell-address" id="active-cell-address">A1</div>
          <div className="formula-icon">fx</div>
          <div className="formula-input-container">
            <input 
              type="text" 
              className="formula-input" 
              id="formula-input" 
              placeholder="Enter text or formula (e.g. =SUM(A1:B2))" 
              spellCheck="false" 
              autoComplete="off" 
              onKeyDown={handleFormulaEnter}
            />
          </div>
        </div>
      )}

      {/* Main Workspace (Grid + Sidebar) */}
      <div className="main-container">
        {/* Grid wrapper */}
        <div className="grid-container">
          <div id="sheet-grid-container" ref={containerRef} style={{ zoom: zoom }}></div>
        </div>

        {/* Sidebar Chart Editor */}
        <div className={`sidebar ${(!isChartSidebarOpen || isPreview) ? 'collapsed' : ''}`}>
          <div className="sidebar-header">
            <h3>Chart Editor</h3>
            <button className="close-sidebar-btn" onClick={() => setIsChartSidebarOpen(false)}>
              <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg>
            </button>
          </div>
          <div className="sidebar-content">
            <div className="sidebar-section">
              <label className="sidebar-label">Chart Type</label>
              <select 
                className="sidebar-select" 
                value={chartConfig.type} 
                onChange={(e) => setChartConfig(prev => ({ ...prev, type: e.target.value }))}
              >
                <option value="bar">Bar Chart</option>
                <option value="line">Line Chart</option>
                <option value="pie">Pie Chart</option>
                <option value="doughnut">Doughnut Chart</option>
                <option value="radar">Radar Chart</option>
              </select>
            </div>

            <div className="sidebar-section">
              <label className="sidebar-label">Data Range (e.g. A1:B8)</label>
              <input 
                type="text" 
                className="sidebar-input" 
                value={chartConfig.range}
                onChange={(e) => setChartConfig(prev => ({ ...prev, range: e.target.value }))}
                placeholder="A1:B8" 
              />
              <span style={{ fontSize: '11px', color: 'var(--text-secondary)' }}>First column is treated as labels. First row is treated as header.</span>
            </div>

            <div className="sidebar-section">
              <label className="sidebar-label">Chart Title</label>
              <input 
                type="text" 
                className="sidebar-input" 
                value={chartConfig.title}
                onChange={(e) => setChartConfig(prev => ({ ...prev, title: e.target.value }))}
                placeholder="Sales Performance" 
              />
            </div>

            <button className="sidebar-btn" onClick={drawChart}>Regenerate Chart</button>

            <div className="sidebar-section">
              <label className="sidebar-label">Preview</label>
              <div className="chart-canvas-container">
                <canvas ref={chartCanvasRef}></canvas>
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Footer tab bar & stats */}
      <footer className="app-footer">
        <div className="tab-bar">
          {!isPreview && (
            <button 
              className="add-sheet-btn" 
              title="Add Sheet"
              onClick={() => {
                let idx = 1;
                while (sheetsData[`Sheet ${idx}`]) idx++;
                addSheet(`Sheet ${idx}`);
              }}
            >
              <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><line x1="12" y1="5" x2="12" y2="19"></line><line x1="5" y1="12" x2="19" y2="12"></line></svg>
            </button>
          )}
          <div className="sheet-tabs-container" id="sheet-tabs">
            {Object.keys(sheetsData).map(name => (
              <div 
                key={name}
                className={`sheet-tab ${name === activeSheet ? 'active' : ''}`}
                onClick={() => name !== activeSheet && switchSheet(name)}
                onDoubleClick={() => {
                  if (isPreview) return;
                  const newName = window.prompt("Rename sheet to:", name);
                  if (newName && newName.trim()) {
                    renameSheet(name, newName.trim());
                  }
                }}
              >
                <span>{name}</span>
                {(!isPreview && Object.keys(sheetsData).length > 1) && (
                  <div 
                    className="tab-close" 
                    title="Delete sheet"
                    onClick={(e) => {
                      e.stopPropagation();
                      deleteSheet(name);
                    }}
                  >
                    &times;
                  </div>
                )}
              </div>
            ))}
          </div>
        </div>

        {/* Selection Stats */}
        <div className="stats-bar">
          <div className="stat-item">Count: <span className="stat-val">{stats.count}</span></div>
          <div className="stat-item">Sum: <span className="stat-val">{stats.sum}</span></div>
          <div className="stat-item">Avg: <span className="stat-val">{stats.avg}</span></div>
          <div className="stat-item">Min: <span className="stat-val">{stats.min}</span></div>
          <div className="stat-item">Max: <span className="stat-val">{stats.max}</span></div>
          
          <div className="stats-separator"></div>
          
          <div className="footer-zoom-controls">
            <button className="footer-zoom-btn" title="Zoom Out" onClick={handleZoomOut}>-</button>
            <span className="footer-zoom-label" onClick={handleZoomReset} title="Reset zoom (Ctrl+0)">{Math.round(zoom * 100)}%</span>
            <button className="footer-zoom-btn" title="Zoom In" onClick={handleZoomIn}>+</button>
          </div>

          {isPreview && <span className="preview-badge">Preview</span>}
        </div>
      </footer>

      {/* Programmatic Dialogs */}
      {dialog.isOpen && (
        <div className="dialog-overlay active">
          <div className="dialog-box">
            <div className="dialog-header">{dialog.title}</div>
            <div className="dialog-body">
              {dialog.contentHTML ? (
                <div dangerouslySetInnerHTML={{ __html: dialog.contentHTML }}></div>
              ) : (
                dialog.title.includes("About") ? (
                  <div style={{ textAlign: 'center', display: 'flex', flexDirection: 'column', alignItems: 'center', gap: '12px' }}>
                    <svg width="64" height="64" viewBox="0 0 36 36" fill="none">
                      <path d="M32 0H4C1.8 0 0 1.8 0 4V32C0 34.2 1.8 36 4 36H32C34.2 36 36 34.2 36 32V4C36 1.8 34.2 0 32 0Z" fill="#107C41"/>
                      <path d="M14.5 9H27.5V13.5H14.5V9ZM14.5 15.5H27.5V20H14.5V15.5ZM14.5 22H27.5V26.5H14.5V22ZM8.5 9H12.5V13.5H8.5V9ZM8.5 15.5H12.5V20H8.5V15.5ZM8.5 22H12.5V26.5H8.5V22Z" fill="white"/>
                    </svg>
                    <h2 style={{ color: '#107C41', marginTop: '8px' }}>DevScribe Sheets</h2>
                    <p style={{ fontSize: '13px', color: 'var(--text-secondary)' }}>
                      A premium spreadsheet engine plugin featuring live formula calculation, formatting tools, multi-sheet structures, right-click actions, column resizing/sorting/filtering, and interactive real-time charting.
                    </p>
                  </div>
                ) : (
                  // Supported Formulas Table
                  <div style={{ maxHeight: '250px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '8px', fontSize: '13px' }}>
                    <p>DevScribe Sheets supports over 300 formulas via the HyperFormula engine. Here are the most common ones:</p>
                    <table style={{ width: '100%', borderCollapse: 'collapse', marginTop: '8px' }}>
                      <thead>
                        <tr style={{ borderBottom: '1px solid var(--border-color)', fontWeight: 'bold', background: 'var(--bg-tertiary)', textAlign: 'left' }}>
                          <th style={{ padding: '6px' }}>Formula</th>
                          <th style={{ padding: '6px' }}>Description</th>
                        </tr>
                      </thead>
                      <tbody>
                        <tr style={{ borderBottom: '1px solid var(--border-color)' }}>
                          <td style={{ padding: '6px', fontFamily: 'monospace' }}>=SUM(A1:A10)</td>
                          <td style={{ padding: '6px' }}>Calculates the sum of a range of cells.</td>
                        </tr>
                        <tr style={{ borderBottom: '1px solid var(--border-color)' }}>
                          <td style={{ padding: '6px', fontFamily: 'monospace' }}>=AVERAGE(A1:A10)</td>
                          <td style={{ padding: '6px' }}>Calculates the arithmetic mean.</td>
                        </tr>
                        <tr style={{ borderBottom: '1px solid var(--border-color)' }}>
                          <td style={{ padding: '6px', fontFamily: 'monospace' }}>=COUNT(A1:A10)</td>
                          <td style={{ padding: '6px' }}>Counts cells with numeric values.</td>
                        </tr>
                        <tr style={{ borderBottom: '1px solid var(--border-color)' }}>
                          <td style={{ padding: '6px', fontFamily: 'monospace' }}>=IF(A1>10, "Yes", "No")</td>
                          <td style={{ padding: '6px' }}>Returns values based on conditions.</td>
                        </tr>
                        <tr style={{ borderBottom: '1px solid var(--border-color)' }}>
                          <td style={{ padding: '6px', fontFamily: 'monospace' }}>=CONCATENATE(A1, B1)</td>
                          <td style={{ padding: '6px' }}>Joins string values together.</td>
                        </tr>
                      </tbody>
                    </table>
                  </div>
                )
              )}
            </div>
            <div className="dialog-footer">
              {dialog.showCancel && (
                <button className="btn-secondary" onClick={() => setDialog(prev => ({ ...prev, isOpen: false }))}>Cancel</button>
              )}
              <button className="btn-primary" onClick={handleDialogConfirm}>OK</button>
            </div>
          </div>
        </div>
      )}

      {/* Hidden inputs */}
      <input 
        type="file" 
        ref={fileInputRef} 
        onChange={handleFileChange}
        style={{ display: 'none' }} 
        accept=".csv,.json,.xlsx,.xls"
      />
    </div>
  );
}

export default App;
