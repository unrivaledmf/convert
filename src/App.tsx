/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useMemo, useRef, useEffect } from 'react';
import { SettingsPanel } from './components/SettingsPanel';
import { ExportSettings, DEFAULT_SETTINGS } from './types';
import { generateDocx } from './utils/docxGenerator';
import { FileDown, RefreshCcw, FileText, Search, X, Moon, Sun } from 'lucide-react';

export default function App() {
  const [text, setText] = useState<string>('');
  const [settings, setSettings] = useState<ExportSettings>(DEFAULT_SETTINGS);
  const [isConverting, setIsConverting] = useState(false);
  const [isDarkMode, setIsDarkMode] = useState(true);
  
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const [showFind, setShowFind] = useState(false);
  const [findText, setFindText] = useState("");
  const [replaceText, setReplaceText] = useState("");

  // Handle Ctrl+F for Find
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key === 'f') {
        e.preventDefault();
        setShowFind(true);
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, []);

  const handleFindNext = () => {
    if (!textareaRef.current || !findText) return;
    const txt = textareaRef.current;
    const content = txt.value;
    const startFrom = txt.selectionEnd || 0;
    
    let nextIndex = content.toLowerCase().indexOf(findText.toLowerCase(), startFrom);
    if (nextIndex === -1) {
       nextIndex = content.toLowerCase().indexOf(findText.toLowerCase(), 0);
    }
    
    if (nextIndex !== -1) {
        txt.focus();
        txt.setSelectionRange(nextIndex, nextIndex + findText.length);
    }
  };

  const handleReplace = () => {
    if (!textareaRef.current || !findText) return;
    const txt = textareaRef.current;
    const start = txt.selectionStart;
    const end = txt.selectionEnd;
    
    if (start !== end && txt.value.substring(start, end).toLowerCase() === findText.toLowerCase()) {
        const newText = text.substring(0, start) + replaceText + text.substring(end);
        setText(newText);
        setTimeout(() => {
            if (textareaRef.current) {
                textareaRef.current.selectionStart = start;
                textareaRef.current.selectionEnd = start + replaceText.length;
                handleFindNext();
            }
        }, 0);
    } else {
        handleFindNext();
    }
  };

  const handleReplaceAll = () => {
    if (!findText) return;
    const regex = new RegExp(findText.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
    setText(text.replace(regex, replaceText));
  };


  // Statistics for preview using optimal iteration to prevent thousands of lines crashing
  const stats = useMemo(() => {
    let h1 = 0, h2 = 0, eq = 0, tablesLines = 0;
    const lines = text.split('\n');
    for (let i = 0; i < lines.length; i++) {
        const line = lines[i].trimStart();
        if (line.startsWith('# ')) h1++;
        else if (line.startsWith('## ')) h2++;
        else if (line.toLowerCase().startsWith('persamaan')) eq++;
        else if (line.match(/^(.*?)\s*\.\.\.\s*\(([^)]+)\)$/)) eq++;
        else if (line.startsWith('$$') || line.startsWith('\\[') || line.startsWith('\\begin{equation}')) eq++;
        else if (line.startsWith('|') && line.endsWith('|')) tablesLines++;
    }
    return { h1, h2, eq, tables: Math.floor(tablesLines / 2) };
  }, [text]);

  const updateSetting = (category: keyof ExportSettings, field: string, value: any) => {
    setSettings(prev => ({
      ...prev,
      [category]: {
        ...(prev[category] as any),
        [field]: value
      }
    }));
  };

  const handleConvert = async () => {
    setIsConverting(true);
    // Yield execution frame so UI can show loading spinner for large docs
    await new Promise(resolve => setTimeout(resolve, 50)); 
    try {
      await generateDocx(text, settings);
    } catch (e) {
      console.error(e);
      alert('Gagal membuat dokumen. Cek console log.');
    } finally {
      setIsConverting(false);
    }
  };

  return (
    <div className={`h-screen flex flex-col bg-[#F8FAFC] dark:bg-slate-950 text-slate-800 dark:text-slate-200 font-sans overflow-hidden ${isDarkMode ? 'dark' : ''}`}>
      {/* Header */}
      <header className="h-16 bg-white dark:bg-slate-900 border-b border-blue-100 dark:border-slate-800 flex items-center justify-between px-6 shrink-0 shadow-sm z-10 transition-colors">
        <div className="flex items-center gap-3">
          <div className="w-10 h-10 bg-blue-600 dark:bg-blue-500 rounded-xl flex items-center justify-center shadow-sm text-white">
            <FileText size={20} className="text-white" />
          </div>
          <div className="flex flex-col">
            <h1 className="text-blue-900 dark:text-blue-100 font-display font-bold text-lg tracking-tight leading-tight">DocxGenerator</h1>
            <p className="text-[11px] text-blue-500 dark:text-blue-400 font-medium tracking-wide">ACADEMIC PLAIN TEXT CONVERTER</p>
          </div>
        </div>
        <div className="flex items-center gap-3">
          <button
            onClick={() => setIsDarkMode(!isDarkMode)}
            className="p-2.5 rounded-lg text-slate-400 hover:text-slate-600 dark:text-slate-500 dark:hover:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
            title="Toggle Dark Mode"
          >
            {isDarkMode ? <Sun size={18} /> : <Moon size={18} />}
          </button>
          <button
            onClick={handleConvert}
            disabled={isConverting}
            className="flex items-center px-5 py-2.5 bg-blue-600 hover:bg-blue-700 dark:bg-blue-600 dark:hover:bg-blue-500 text-white text-sm font-medium rounded-lg shadow-sm transition-all focus:ring-2 focus:ring-blue-600 focus:ring-offset-2 disabled:opacity-50"
          >
            {isConverting ? <RefreshCcw className="animate-spin mr-2" size={16} /> : <FileDown className="mr-2" size={16} />}
            {isConverting ? 'Processing...' : 'Export to .docx'}
          </button>
        </div>
      </header>

      {/* Main Content */}
      <main className="flex flex-1 overflow-hidden bg-blue-50/30 dark:bg-slate-950 transition-colors">
        
        {/* Left Column: Text Input & Preview */}
        <section className="w-full md:w-3/5 flex flex-col border-r border-blue-100 dark:border-slate-800 p-6 transition-colors">
          <div className="flex items-center justify-between mb-4">
            <label className="text-xs font-bold text-blue-900 dark:text-blue-100 uppercase tracking-widest flex items-center gap-2">
              Editor
            </label>
            <div className="flex items-center gap-4">
              <button 
                onClick={() => setShowFind(!showFind)} 
                className={`p-1.5 rounded-md transition-colors ${showFind ? 'bg-blue-100 text-blue-700 dark:bg-blue-500/20 dark:text-blue-300' : 'text-slate-400 hover:bg-slate-100 hover:text-slate-600 dark:hover:bg-slate-800 dark:hover:text-slate-300'}`}
                title="Find and Replace (Ctrl+F)"
              >
                <Search size={14} />
              </button>
              <div className="flex space-x-3 text-[11px] font-mono text-blue-600 dark:text-blue-400 hidden sm:flex">
                <span className="flex items-center gap-1.5"><span className="w-1.5 h-1.5 rounded-full bg-blue-500"></span>{stats.h1} Headers</span>
                <span className="flex items-center gap-1.5"><span className="w-1.5 h-1.5 rounded-full bg-indigo-500"></span>{stats.eq} Equations</span>
                <span className="flex items-center gap-1.5"><span className="w-1.5 h-1.5 rounded-full bg-emerald-500"></span>{stats.tables} Tables</span>
              </div>
            </div>
          </div>

          {showFind && (
            <div className="mb-3 bg-white dark:bg-slate-900 border border-blue-200 dark:border-slate-700 rounded-lg shadow-sm p-3 flex flex-col gap-2 animate-in fade-in slide-in-from-top-2">
              <div className="flex items-center gap-2">
                <input
                  type="text"
                  placeholder="Find..."
                  value={findText}
                  onChange={(e) => setFindText(e.target.value)}
                  onKeyDown={(e) => e.key === 'Enter' && handleFindNext()}
                  className="flex-1 text-[13px] px-3 py-1.5 bg-blue-50/50 dark:bg-slate-950 border border-blue-100 dark:border-slate-700 rounded focus:outline-none focus:ring-2 focus:ring-blue-500/30 text-slate-800 dark:text-slate-200"
                  autoFocus
                />
                <button
                  onClick={handleFindNext}
                  className="px-3 py-1.5 bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-300 text-xs font-semibold rounded transition-colors"
                >
                  Find Next
                </button>
                <button onClick={() => setShowFind(false)} className="text-slate-400 hover:text-slate-600 dark:hover:text-slate-200 p-1 transition-colors">
                  <X size={16} />
                </button>
              </div>
              <div className="flex items-center gap-2">
                <input
                  type="text"
                  placeholder="Replace with..."
                  value={replaceText}
                  onChange={(e) => setReplaceText(e.target.value)}
                  className="flex-1 text-[13px] px-3 py-1.5 bg-blue-50/50 dark:bg-slate-950 border border-blue-100 dark:border-slate-700 rounded focus:outline-none focus:ring-2 focus:ring-blue-500/30 text-slate-800 dark:text-slate-200"
                />
                <button
                  onClick={handleReplace}
                  className="px-3 py-1.5 bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-300 text-xs font-semibold rounded transition-colors"
                >
                  Replace
                </button>
                <button
                  onClick={handleReplaceAll}
                  className="px-3 py-1.5 bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-300 text-xs font-semibold rounded transition-colors"
                >
                  Replace All
                </button>
              </div>
            </div>
          )}

          <div className="flex-1 bg-white dark:bg-slate-900 border border-blue-200 dark:border-slate-800 rounded-xl shadow-sm overflow-hidden flex flex-col focus-within:ring-2 focus-within:ring-blue-500/20 focus-within:border-blue-400 dark:focus-within:border-slate-600 transition-all">
             <textarea
              ref={textareaRef}
              className="flex-1 w-full bg-transparent p-6 font-mono text-[13px] resize-none outline-none leading-relaxed text-blue-950 dark:text-slate-200 placeholder:text-slate-400 dark:placeholder:text-slate-600"
              value={text}
              onChange={(e) => setText(e.target.value)}
              placeholder="Paste draft laporan teks Anda di sini..."
              spellCheck={false}
            />
          </div>
        </section>

        {/* Right Column: Settings Panel */}
        <aside className="w-full md:w-2/5 bg-blue-50/50 dark:bg-slate-950 flex flex-col h-full shrink-0 transition-colors">
          <div className="p-6 pb-2 shrink-0">
            <h2 className="text-xs font-bold text-blue-900 dark:text-blue-100 uppercase tracking-widest">Document Settings</h2>
          </div>
          <div className="flex-1 overflow-hidden flex flex-col px-6 pb-6">
            <SettingsPanel settings={settings} updateSetting={updateSetting} />
          </div>
        </aside>
      </main>
    </div>
  );
}

