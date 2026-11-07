import React, { useState, useEffect } from 'react';
import {
  Mail,
  X,
  FileSpreadsheet,
  CheckCircle2,
  Send,
  Save,
  Info,
  ExternalLink,
  Layers,
} from 'lucide-react';
import { WorkbookState } from '../lib/darazMacroEngine';
import {
  EcomEmailSettings,
  loadEcomEmailSettings,
  saveEcomEmailSettings,
  generateEcomEmailSubject,
  createEcomEmlDraftBlob,
  downloadEmlFile,
} from '../lib/ecomEmailDraftService';

interface EcomEmailModalProps {
  isOpen: boolean;
  onClose: () => void;
  workbook: WorkbookState;
  isDark: boolean;
  onNotify: (type: 'success' | 'error' | 'info', message: string) => void;
}

export const EcomEmailModal: React.FC<EcomEmailModalProps> = ({
  isOpen,
  onClose,
  workbook,
  isDark,
  onNotify,
}) => {
  const [settings, setSettings] = useState<EcomEmailSettings>(() => loadEcomEmailSettings());
  const [isGenerating, setIsGenerating] = useState(false);
  const [subjectPreview, setSubjectPreview] = useState('');

  useEffect(() => {
    if (isOpen) {
      const loaded = loadEcomEmailSettings();
      setSettings(loaded);
      setSubjectPreview(generateEcomEmailSubject(workbook, loaded.customSubjectPrefix));
    }
  }, [isOpen, workbook]);

  if (!isOpen) return null;

  const handleSave = () => {
    saveEcomEmailSettings(settings);
    onNotify('success', 'ECOM Email settings saved successfully!');
  };

  const handleGenerateAndOpen = async () => {
    saveEcomEmailSettings(settings);

    if (workbook.buttonSummaryGroups.length === 0 && workbook.outboundDetail.length === 0) {
      onNotify('error', 'Summary is empty! Please run "Generate Picks" first before creating email draft.');
      return;
    }

    setIsGenerating(true);
    try {
      const { blob, filename, attachedFiles } = await createEcomEmlDraftBlob(workbook, settings);
      downloadEmlFile(blob, filename);

      onNotify(
        'success',
        `Outlook Email Draft created with ${attachedFiles.length} attachments! Open "${filename}" to send via Microsoft Outlook.`
      );
      onClose();
    } catch (err: any) {
      console.error('Failed to create EML draft:', err);
      onNotify('error', `Failed to generate email draft: ${err?.message || err}`);
    } finally {
      setIsGenerating(false);
    }
  };

  const pkId =
    workbook.summary.length > 0 && String(workbook.summary[0].values[10] ?? '').trim() !== ''
      ? String(workbook.summary[0].values[10]).trim()
      : 'PK_ORDER';

  const orderCount = Array.from(
    new Set(
      (workbook.buttonSummaryGroups || [])
        .flatMap((g) => g.rows.map((r) => r.orderNo.trim()))
        .filter(Boolean)
    )
  ).length;

  const hasMrp = Array.isArray(workbook.mrp) && workbook.mrp.length > 1;

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/70 backdrop-blur-xs animate-in fade-in duration-200">
      <div
        className={`w-full max-w-2xl max-h-[92vh] flex flex-col rounded-3xl border-2 shadow-2xl overflow-hidden ${
          isDark
            ? 'bg-slate-900 border-slate-700/80 text-white'
            : 'bg-white border-slate-200 text-slate-900'
        }`}
      >
        {/* Header */}
        <div
          className={`px-6 py-4.5 border-b flex items-center justify-between ${
            isDark ? 'border-slate-800 bg-slate-900/90' : 'border-slate-100 bg-slate-50/80'
          }`}
        >
          <div className="flex items-center space-x-3">
            <div className="w-10 h-10 rounded-2xl bg-gradient-to-tr from-sky-600 to-indigo-600 flex items-center justify-center shadow-md shadow-sky-600/20 text-white">
              <Mail className="w-5 h-5" />
            </div>
            <div>
              <h2 className="text-base font-black tracking-tight flex items-center gap-2">
                <span>Outlook Email Draft (.eml)</span>
                <span className="px-2 py-0.5 rounded-full text-[10px] font-black bg-sky-500/10 text-sky-400 border border-sky-500/20">
                  RFC-822 Draft
                </span>
              </h2>
              <p className={`text-xs ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
                Auto-generates Outlook draft with pre-filled To/CC, Subject, Summary Table & Excel attachments
              </p>
            </div>
          </div>
          <button
            onClick={onClose}
            className={`p-2 rounded-xl transition cursor-pointer ${
              isDark ? 'hover:bg-slate-800 text-slate-400' : 'hover:bg-slate-100 text-slate-500'
            }`}
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Content Body */}
        <div className="flex-1 overflow-y-auto p-6 space-y-5">
          {/* Info Banner */}
          <div
            className={`p-3.5 rounded-2xl border flex items-start space-x-3 text-xs ${
              isDark
                ? 'bg-sky-950/30 border-sky-800/50 text-sky-300'
                : 'bg-sky-50 border-sky-200 text-sky-800'
            }`}
          >
            <Info className="w-4 h-4 shrink-0 mt-0.5 text-sky-500" />
            <div className="space-y-1">
              <p className="font-semibold">
                Designed for Microsoft Outlook (Classic & New):
              </p>
              <p className="opacity-90">
                Opening the downloaded <strong>.eml</strong> file automatically launches Outlook in <strong>Compose Draft</strong> mode with all attachments, To/CC, and formatted table body ready to send.
              </p>
            </div>
          </div>

          {/* Form Fields */}
          <div className="space-y-4">
            {/* TO Recipients */}
            <div>
              <label
                className={`block text-xs font-black uppercase tracking-wider mb-1.5 ${
                  isDark ? 'text-slate-300' : 'text-slate-700'
                }`}
              >
                To (Recipients):
              </label>
              <input
                type="text"
                value={settings.to}
                onChange={(e) => setSettings({ ...settings, to: e.target.value })}
                placeholder="e.g. ecom@amante.lk, operations@efl.world"
                className={`w-full px-3.5 py-2.5 rounded-xl border-2 text-xs font-semibold transition focus:outline-none focus:ring-2 focus:ring-sky-500 ${
                  isDark
                    ? 'bg-slate-950 border-slate-700 text-white placeholder-slate-500'
                    : 'bg-slate-50 border-slate-300 text-slate-900 placeholder-slate-400'
                }`}
              />
              <span className={`text-[10px] mt-1 block ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
                Separate multiple email addresses with commas (,) or semicolons (;)
              </span>
            </div>

            {/* CC Recipients */}
            <div>
              <label
                className={`block text-xs font-black uppercase tracking-wider mb-1.5 ${
                  isDark ? 'text-slate-300' : 'text-slate-700'
                }`}
              >
                Cc (Carbon Copy):
              </label>
              <input
                type="text"
                value={settings.cc}
                onChange={(e) => setSettings({ ...settings, cc: e.target.value })}
                placeholder="e.g. lead@efl.world, manager@amante.lk"
                className={`w-full px-3.5 py-2.5 rounded-xl border-2 text-xs font-semibold transition focus:outline-none focus:ring-2 focus:ring-sky-500 ${
                  isDark
                    ? 'bg-slate-950 border-slate-700 text-white placeholder-slate-500'
                    : 'bg-slate-50 border-slate-300 text-slate-900 placeholder-slate-400'
                }`}
              />
            </div>

            {/* Subject Preview (Auto-generated) */}
            <div>
              <div className="flex items-center justify-between mb-1.5">
                <label
                  className={`text-xs font-black uppercase tracking-wider ${
                    isDark ? 'text-slate-300' : 'text-slate-700'
                  }`}
                >
                  Subject Line:
                </label>
                <span className="text-[10px] font-bold text-sky-500">
                  Auto-formatted with PK & Order Numbers
                </span>
              </div>
              <div
                className={`p-3 rounded-xl border-2 text-xs font-mono font-bold select-all ${
                  isDark
                    ? 'bg-slate-950 border-slate-800 text-sky-400'
                    : 'bg-slate-100 border-slate-200 text-sky-700'
                }`}
              >
                {subjectPreview || 'ECOM Pick - PK1915 - Orders: SL...'}
              </div>
            </div>

            {/* Greeting & Note */}
            <div>
              <label
                className={`block text-xs font-black uppercase tracking-wider mb-1.5 ${
                  isDark ? 'text-slate-300' : 'text-slate-700'
                }`}
              >
                Greeting / Body Note:
              </label>
              <textarea
                rows={3}
                value={settings.greeting}
                onChange={(e) => setSettings({ ...settings, greeting: e.target.value })}
                placeholder="Dear All,&#10;&#10;Please find attached..."
                className={`w-full px-3.5 py-2.5 rounded-xl border-2 text-xs font-medium transition focus:outline-none focus:ring-2 focus:ring-sky-500 ${
                  isDark
                    ? 'bg-slate-950 border-slate-700 text-white placeholder-slate-500'
                    : 'bg-slate-50 border-slate-300 text-slate-900 placeholder-slate-400'
                }`}
              />
              <span className={`text-[10px] mt-1 block ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
                This greeting will appear at the top of the email body right above the Order Load Summary Table.
              </span>
            </div>
          </div>

          {/* Included Attachments & Body Summary */}
          <div
            className={`p-4 rounded-2xl border-2 space-y-3 ${
              isDark ? 'bg-slate-950/60 border-slate-800' : 'bg-slate-50 border-slate-200'
            }`}
          >
            <span
              className={`text-[11px] font-black uppercase tracking-wider block ${
                isDark ? 'text-slate-400' : 'text-slate-600'
              }`}
            >
              Automatic Package Attachments:
            </span>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2.5 text-xs">
              <div
                className={`p-2.5 rounded-xl border flex items-center space-x-2.5 ${
                  isDark ? 'bg-slate-900 border-slate-700/60' : 'bg-white border-slate-200 shadow-xs'
                }`}
              >
                <FileSpreadsheet className="w-4 h-4 text-emerald-500 shrink-0" />
                <div className="truncate">
                  <div className="font-bold truncate text-[11px]">{pkId} AMANTE ECOM PICK.xlsx</div>
                  <div className={`text-[10px] ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
                    OutBound MASTER & Detail
                  </div>
                </div>
              </div>

              <div
                className={`p-2.5 rounded-xl border flex items-center space-x-2.5 ${
                  isDark ? 'bg-slate-900 border-slate-700/60' : 'bg-white border-slate-200 shadow-xs'
                }`}
              >
                <FileSpreadsheet className="w-4 h-4 text-indigo-500 shrink-0" />
                <div className="truncate">
                  <div className="font-bold truncate text-[11px]">AMANTE QR PRINT {pkId}.xlsx</div>
                  <div className={`text-[10px] ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
                    Barcodes & Tracking Print
                  </div>
                </div>
              </div>

              <div
                className={`p-2.5 rounded-xl border flex items-center space-x-2.5 ${
                  isDark ? 'bg-slate-900 border-slate-700/60' : 'bg-white border-slate-200 shadow-xs'
                }`}
              >
                <FileSpreadsheet className="w-4 h-4 text-sky-500 shrink-0" />
                <div className="truncate">
                  <div className="font-bold truncate text-[11px]">{pkId} MRP.xlsx</div>
                  <div className={`text-[10px] ${hasMrp ? 'text-emerald-500 font-bold' : isDark ? 'text-slate-400' : 'text-slate-500'}`}>
                    {hasMrp ? '✓ Auto-Allocated from DB' : 'Optional (No DB rows)'}
                  </div>
                </div>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-3 text-[11px] font-medium pt-1">
              <span className="flex items-center gap-1 text-emerald-600 dark:text-emerald-400 font-bold">
                <CheckCircle2 className="w-3.5 h-3.5" /> Order Load Summary Table Included
              </span>
              <span className="flex items-center gap-1 text-sky-600 dark:text-sky-400 font-bold">
                <CheckCircle2 className="w-3.5 h-3.5" /> {orderCount} Orders Formatted
              </span>
              {hasMrp && (
                <span className="flex items-center gap-1 text-indigo-600 dark:text-indigo-400 font-bold">
                  <Layers className="w-3.5 h-3.5" /> Allocated MRP Attached
                </span>
              )}
            </div>
          </div>
        </div>

        {/* Footer Actions */}
        <div
          className={`px-6 py-4 border-t flex flex-col sm:flex-row items-center justify-between gap-3 ${
            isDark ? 'border-slate-800 bg-slate-900/90' : 'border-slate-100 bg-slate-50/80'
          }`}
        >
          <button
            onClick={handleSave}
            type="button"
            className={`w-full sm:w-auto px-4 py-2.5 rounded-xl border text-xs font-bold flex items-center justify-center space-x-1.5 transition cursor-pointer active:scale-95 ${
              isDark
                ? 'border-slate-700 bg-slate-800 text-slate-300 hover:bg-slate-700'
                : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-100 shadow-xs'
            }`}
          >
            <Save className="w-4 h-4" />
            <span>Save Settings</span>
          </button>

          <div className="flex items-center gap-2.5 w-full sm:w-auto">
            <button
              onClick={onClose}
              type="button"
              className={`w-full sm:w-auto px-4 py-2.5 rounded-xl border text-xs font-bold transition cursor-pointer ${
                isDark
                  ? 'border-slate-800 text-slate-400 hover:text-white'
                  : 'border-slate-200 text-slate-600 hover:text-slate-900'
              }`}
            >
              Cancel
            </button>

            <button
              onClick={handleGenerateAndOpen}
              disabled={isGenerating}
              type="button"
              className={`w-full sm:w-auto px-5 py-2.5 rounded-xl text-xs font-black text-white flex items-center justify-center space-x-2 transition shadow-lg cursor-pointer active:scale-95 ${
                isGenerating
                  ? 'bg-sky-700 opacity-60 pointer-events-none'
                  : 'bg-gradient-to-r from-sky-600 to-indigo-600 hover:from-sky-500 hover:to-indigo-500 shadow-sky-600/30'
              }`}
            >
              <Send className="w-4 h-4" />
              <span>{isGenerating ? 'Generating Draft...' : 'Open in Outlook (.eml)'}</span>
              <ExternalLink className="w-3.5 h-3.5 opacity-80" />
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
