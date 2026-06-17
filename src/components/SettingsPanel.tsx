import React, { useState } from 'react';
import { ExportSettings, FONT_OPTIONS, lineSpacingOptions, indentOptions, paperSizeOptions } from '../types';
import { ChevronDown, ChevronUp } from 'lucide-react';
import { AlignmentType } from 'docx';

interface Props {
  settings: ExportSettings;
  updateSetting: (category: keyof ExportSettings, field: string, value: any) => void;
}

const Accordion = ({ title, children, defaultOpen = false, variant = 'default' }: { title: string, children: React.ReactNode, defaultOpen?: boolean, variant?: 'default' | 'blue' }) => {
  const [isOpen, setIsOpen] = useState(defaultOpen);
  
  const containerClass = "bg-white dark:bg-slate-900 rounded-xl border border-blue-100 dark:border-slate-800 shadow-sm mb-4 overflow-hidden transition-all";
  
  const headerClass = "w-full text-left px-5 py-4 flex justify-between items-center bg-white dark:bg-slate-900 hover:bg-blue-50/50 dark:hover:bg-slate-800 transition-colors";

  const titleClass = "text-[13px] font-semibold text-blue-900 dark:text-blue-100";

  return (
    <div className={containerClass}>
      <button
        onClick={() => setIsOpen(!isOpen)}
        className={headerClass}
      >
        <span className={titleClass}>{title}</span>
        {isOpen ? <ChevronUp size={16} className="text-blue-400 dark:text-slate-500" /> : <ChevronDown size={16} className="text-blue-400 dark:text-slate-500" />}
      </button>
      {isOpen && <div className="p-5 pt-1 border-t border-blue-50 dark:border-slate-800 bg-white dark:bg-slate-900">{children}</div>}
    </div>
  );
};

export const SettingsPanel: React.FC<Props> = ({ settings, updateSetting }) => {
  const inputClass = "w-full border-blue-100 dark:border-slate-700 bg-blue-50/30 dark:bg-slate-950 border rounded-lg text-[13px] px-3 py-2 text-blue-950 dark:text-slate-200 focus:ring-2 focus:ring-blue-500/20 focus:border-blue-400 dark:focus:border-slate-500 focus:bg-white dark:focus:bg-slate-900 outline-none transition-all";
  const labelClass = "block text-[11px] font-semibold text-blue-600 dark:text-slate-400 mb-1.5 uppercase tracking-wide";
  
  const checkboxLabelClass = "flex items-center text-[13px] text-blue-950 dark:text-slate-200 font-medium cursor-pointer";
  const checkboxInputClass = "mr-2 w-4 h-4 rounded border-blue-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-blue-600 focus:ring-blue-500 transition-colors";
  const radioInputClass = "mr-2 w-4 h-4 border-blue-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-blue-600 focus:ring-blue-500 transition-colors";

  const renderHeadingSettings = (key: 'h1' | 'h2' | 'h3' | 'h4', title: string) => (
    <Accordion title={title}>
      <div className="grid grid-cols-2 gap-x-4 gap-y-5 pt-2">
        <div>
          <label className={labelClass}>Font Family</label>
          <select value={settings[key].font} onChange={e => updateSetting(key, 'font', e.target.value)} className={inputClass}>
            {FONT_OPTIONS.map(f => <option key={f} value={f}>{f}</option>)}
          </select>
        </div>
        <div>
          <label className={labelClass}>Font Size (pt)</label>
          <input type="number" value={settings[key].size} onChange={e => updateSetting(key, 'size', Number(e.target.value))} className={inputClass} />
        </div>
        <div>
          <label className={labelClass}>Alignment</label>
          <select value={settings[key].align} onChange={e => updateSetting(key, 'align', e.target.value)} className={inputClass}>
            <option value={AlignmentType.LEFT}>Left</option>
            <option value={AlignmentType.CENTER}>Center</option>
            <option value={AlignmentType.RIGHT}>Right</option>
            <option value={AlignmentType.JUSTIFIED}>Justify</option>
          </select>
        </div>
        <div className="col-span-2 flex flex-wrap items-center gap-4 pt-1">
          <label className={checkboxLabelClass}>
            <input type="checkbox" checked={settings[key].bold} onChange={e => updateSetting(key, 'bold', e.target.checked)} className={checkboxInputClass} />
            Bold
          </label>
          {('italic' in settings[key]) && (
            <label className={checkboxLabelClass}>
              <input type="checkbox" checked={(settings[key] as any).italic} onChange={e => updateSetting(key, 'italic', e.target.checked)} className={checkboxInputClass} />
              Italic
            </label>
          )}
          {key === 'h1' && (
            <label className={checkboxLabelClass}>
              <input type="checkbox" checked={settings[key].pageBreak} onChange={e => updateSetting(key, 'pageBreak', e.target.checked)} className={checkboxInputClass} />
              Page Break Before
            </label>
          )}
        </div>
      </div>
    </Accordion>
  );

  return (
    <div className="h-full overflow-y-auto pr-2">
      <Accordion title="1. Heading Hierarchy" defaultOpen>
        {renderHeadingSettings('h1', 'H1 (Bab Baru)')}
        {renderHeadingSettings('h2', 'H2 (Sub Bab)')}
        {renderHeadingSettings('h3', 'H3 (Sub-sub Bab)')}
        {renderHeadingSettings('h4', 'H4 (Sub-sub-sub Bab)')}
      </Accordion>

      <Accordion title="Typography & Spacing">
        <div className="grid grid-cols-2 gap-x-4 gap-y-5 pt-2">
          <div>
            <label className={labelClass}>Font Family</label>
            <select value={settings.body.font} onChange={e => updateSetting('body', 'font', e.target.value)} className={inputClass}>
              {FONT_OPTIONS.map(f => <option key={f} value={f}>{f}</option>)}
            </select>
          </div>
          <div>
            <label className={labelClass}>Font Size (pt)</label>
            <input type="number" value={settings.body.size} onChange={e => updateSetting('body', 'size', Number(e.target.value))} className={inputClass} />
          </div>
          <div>
            <label className={labelClass}>Line Spacing</label>
            <select value={settings.body.lineSpacing} onChange={e => updateSetting('body', 'lineSpacing', Number(e.target.value))} className={inputClass}>
              {lineSpacingOptions.map(l => <option key={l.value} value={l.value}>{l.label}</option>)}
            </select>
          </div>
          <div>
            <label className={labelClass}>Alignment</label>
            <select value={settings.body.align} onChange={e => updateSetting('body', 'align', e.target.value)} className={inputClass}>
              <option value={AlignmentType.JUSTIFIED}>Justify</option>
              <option value={AlignmentType.LEFT}>Left</option>
            </select>
          </div>
          <div>
            <label className={labelClass}>Indent Pertama</label>
            <select value={settings.body.firstLineIndent} onChange={e => updateSetting('body', 'firstLineIndent', Number(e.target.value))} className={inputClass}>
              {indentOptions.map(l => <option key={l.value} value={l.value}>{l.label}</option>)}
            </select>
          </div>
          <div>
            <label className={labelClass}>Space After (pt)</label>
            <input type="number" value={settings.body.spaceAfter} onChange={e => updateSetting('body', 'spaceAfter', Number(e.target.value))} className={inputClass} />
          </div>
        </div>
      </Accordion>

      <Accordion title="Page Setup">
        <div className="grid grid-cols-2 gap-x-4 gap-y-5 pt-2">
          <div className="col-span-2">
            <label className={labelClass}>Ukuran Kertas</label>
            <select value={settings.page.size} onChange={e => updateSetting('page', 'size', e.target.value)} className={inputClass}>
              {paperSizeOptions.map(p => <option key={p.value} value={p.value}>{p.label}</option>)}
            </select>
          </div>
          <div>
            <label className={labelClass}>Atas (Top) - cm</label>
            <input type="number" step="0.5" value={settings.margin.top} onChange={e => updateSetting('margin', 'top', Number(e.target.value))} className={inputClass} />
          </div>
          <div>
            <label className={labelClass}>Bawah (Bottom) - cm</label>
            <input type="number" step="0.5" value={settings.margin.bottom} onChange={e => updateSetting('margin', 'bottom', Number(e.target.value))} className={inputClass} />
          </div>
          <div>
            <label className={labelClass}>Kiri (Left) - cm</label>
            <input type="number" step="0.5" value={settings.margin.left} onChange={e => updateSetting('margin', 'left', Number(e.target.value))} className={inputClass} />
          </div>
          <div>
            <label className={labelClass}>Kanan (Right) - cm</label>
            <input type="number" step="0.5" value={settings.margin.right} onChange={e => updateSetting('margin', 'right', Number(e.target.value))} className={inputClass} />
          </div>
        </div>
      </Accordion>

      <Accordion title="Equation & Math">
        <div className="grid grid-cols-1 gap-5 pt-2">
          <div>
            <label className={labelClass}>Penomoran Persamaan</label>
            <div className="flex gap-4 flex-col sm:flex-row mt-2">
              <label className={checkboxLabelClass}>
                <input type="radio" name="eqNum" value="global" checked={settings.equation.numberingStyle === 'global'} onChange={() => updateSetting('equation', 'numberingStyle', 'global')} className={radioInputClass} />
                Urut Global (1), (2)
              </label>
              <label className={checkboxLabelClass}>
                <input type="radio" name="eqNum" value="chapter" checked={settings.equation.numberingStyle === 'chapter'} onChange={() => updateSetting('equation', 'numberingStyle', 'chapter')} className={radioInputClass} />
                Per-Bab (2.1), (2.2)
              </label>
              <label className={checkboxLabelClass}>
                <input type="radio" name="eqNum" value="keep" checked={settings.equation.numberingStyle === 'keep'} onChange={() => updateSetting('equation', 'numberingStyle', 'keep')} className={radioInputClass} />
                Pertahankan
              </label>
            </div>
          </div>
          
          <div className="grid grid-cols-2 gap-x-4 gap-y-5">
             <div>
                <label className={labelClass}>Perataan Persamaan</label>
                <select value={settings.equation.alignEq} onChange={e => updateSetting('equation', 'alignEq', e.target.value as any)} className={inputClass}>
                  <option value={AlignmentType.CENTER}>Center / Tengah</option>
                  <option value={AlignmentType.LEFT}>Left / Kiri</option>
                  <option value={AlignmentType.RIGHT}>Right / Kanan</option>
                </select>
             </div>
             <div>
                <label className={labelClass}>Indentasi Kiri (cm)</label>
                <input type="number" step="0.25" disabled={settings.equation.alignEq !== AlignmentType.LEFT} value={settings.equation.indentLeft} onChange={e => updateSetting('equation', 'indentLeft', Number(e.target.value))} className={`${inputClass} disabled:opacity-50 disabled:bg-blue-50/50 dark:disabled:bg-slate-900 items-center`} />
             </div>
          </div>
        </div>
      </Accordion>

      <Accordion title="Tables">
        <div className="grid grid-cols-2 gap-x-4 gap-y-5 pt-2">
          <div>
            <label className={labelClass}>Style Border Tabel</label>
            <select value={settings.table.border} onChange={e => updateSetting('table', 'border', e.target.value)} className={inputClass}>
              <option value="all">All Borders</option>
              <option value="header">Header Only</option>
              <option value="none">No Border</option>
            </select>
          </div>
          <div>
            <label className={labelClass}>Ukuran Font Tabel (pt)</label>
            <input type="number" value={settings.table.size} onChange={e => updateSetting('table', 'size', Number(e.target.value))} className={inputClass} />
          </div>
        </div>
      </Accordion>

    </div>
  );
};
