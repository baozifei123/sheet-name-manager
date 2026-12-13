import React, { useState } from 'react';
import {
  Bookmark,
  Check,
  Copy,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  HelpCircle,
  Layers,
  Radio,
  RefreshCw,
  ShieldCheck,
  WifiOff,
  X,
} from 'lucide-react';
import { fmt, type Locale, type Translations } from '../i18n';
import { openExternalUrl } from '../platform/bridge';
import { buildDiagnosticsBundle } from '../platform/diagnostics';
import type { UpdateCheckResult } from '../platform/updateChecker';
import { ModalShell } from './shared/ModalShell';

interface HelpModalProps {
  t: Translations;
  locale: Locale;
  activeMode?: string;
  offlineOnly: boolean;
  onToggleOfflineOnly: (next: boolean) => void;
  updateInfo: UpdateCheckResult | null;
  checkingUpdate: boolean;
  onManualCheckUpdate: () => void;
  onToast: (message: string, tone?: 'success' | 'info' | 'error') => void;
  onClose: () => void;
}

type HelpTab = 'modes' | 'sheets' | 'docs' | 'safety';

export const HelpModal: React.FC<HelpModalProps> = ({
  t,
  locale,
  activeMode,
  offlineOnly,
  onToggleOfflineOnly,
  updateInfo,
  checkingUpdate,
  onManualCheckUpdate,
  onToast,
  onClose,
}) => {
  const [tab, setTab] = useState<HelpTab>('modes');
  const [diagCopied, setDiagCopied] = useState(false);
  const isZh = locale === 'zh';

  const handleCopyDiagnostics = async () => {
    const bundle = buildDiagnosticsBundle({ mode: activeMode, locale, offlineOnly });
    try {
      await navigator.clipboard.writeText(bundle);
      setDiagCopied(true);
      onToast(t.diagnosticsCopiedToast, 'success');
      setTimeout(() => setDiagCopied(false), 2000);
    } catch {
      onToast('Clipboard unavailable', 'error');
    }
  };

  return (
    <ModalShell onClose={onClose} ariaLabel={t.helpTitle} maxWidthClass="max-w-2xl">
      {/* Header */}
        <div className="flex items-center justify-between px-5 py-4 border-b border-slate-200 bg-slate-50">
          <div className="flex items-center gap-2.5">
            <div className="h-8 w-8 rounded-lg bg-emerald-100 text-emerald-700 flex items-center justify-center">
              <HelpCircle className="h-4 w-4" />
            </div>
            <div>
              <h3 className="text-sm font-semibold text-slate-900">{t.helpTitle}</h3>
              <p className="text-[11px] text-slate-500">{t.helpSubtitle}</p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md p-1 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Tabs */}
        <div className="shrink-0 flex border-b border-slate-200 bg-white px-5 gap-1">
          {(
            [
              ['modes', t.helpTabModes],
              ['sheets', t.helpTabSheets],
              ['docs', t.helpTabDocs],
              ['safety', t.helpTabSafety],
            ] as const
          ).map(([key, label]) => (
            <button
              key={key}
              type="button"
              onClick={() => setTab(key)}
              className={`px-3 py-2.5 text-xs font-medium border-b-2 transition ${
                tab === key
                  ? 'border-emerald-600 text-emerald-700'
                  : 'border-transparent text-slate-500 hover:text-slate-800'
              }`}
            >
              {label}
            </button>
          ))}
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-5 text-xs text-slate-700 space-y-3.5 leading-relaxed">
          {tab === 'modes' && (
            <>
              <div className="rounded-xl border border-emerald-200 bg-emerald-50/40 p-3.5 space-y-1.5">
                <div className="flex items-center gap-2 font-semibold text-emerald-900">
                  <Radio className="h-4 w-4 text-emerald-600" />
                  <span>
                    {isZh
                      ? '1. 实时联动（文件正在 Excel / Word / WPS 中打开时首选）'
                      : '1. Live Link (Best when files are open in Excel / Word / WPS)'}
                  </span>
                </div>
                <p>
                  {isZh
                    ? '无需关闭表格或文档，自动连接正在编辑的窗口。支持点击名称/书签一键跳转选中区域、点引用处直跳单元格或交叉引用、在当前选区新建名称/书签。搭配顶栏「窗口置顶」，浮在 WPS/Office 上方边看边改。'
                    : 'Attaches directly to open Excel, Word, or WPS windows without closing them. Jump straight to ranges, bookmarks, or references, and create new entries from your active selection. Combine with "Pin On Top" for a floating sidecar.'}
                </p>
              </div>

              <div className="rounded-xl border border-blue-200 bg-blue-50/40 p-3.5 space-y-1.5">
                <div className="flex items-center gap-2 font-semibold text-blue-900">
                  <FileSpreadsheet className="h-4 w-4 text-blue-600" />
                  <span>
                    {isZh
                      ? '2. 单文件管理（深度体检、根除外部链接弹窗、批量填值）'
                      : '2. Single File (Deep Audit, External Link Purge & Batch Fill)'}
                  </span>
                </div>
                <p>
                  {isZh
                    ? '直接拖入 .xlsx/.xlsm 表格或 .docx/.docm 文档。完整反查图表、透视表、迷你图、控件、页眉页脚与多段复杂域；修改后始终导出为 _cleaned 新文件，原字节保留样式与 VBA 宏，绝不覆盖原文件。'
                    : 'Drop any .xlsx/.xlsm workbook or .docx/.docm document. Audits charts, pivots, sparklines, controls, headers/footers, and complex fields. Always exports a clean copy without touching your original file or VBA macros.'}
                </p>
              </div>

              <div className="rounded-xl border border-slate-200 bg-slate-50 p-3.5 space-y-1.5">
                <div className="flex items-center gap-2 font-semibold text-slate-900">
                  <Layers className="h-4 w-4 text-slate-600" />
                  <span>
                    {isZh
                      ? '3. 多文件批处理（整文件夹大扫除）'
                      : '3. Batch Audit & Clean (Whole Folder Sweep)'}
                  </span>
                </div>
                <p>
                  {isZh
                    ? '一次拖入几十个表格与文档（或点「扫描文件夹」），统一展示健康分和问题统计，按规则一键批量清理并生成 Markdown / CSV 清理报告。'
                    : 'Drop dozens of spreadsheets and documents (or scan a folder) to audit health scores, clean by rule in one click, and generate a Markdown/CSV audit report.'}
                </p>
              </div>

              <div className="rounded-xl border border-indigo-200 bg-indigo-50/40 p-3.5 space-y-1.5">
                <div className="flex items-center gap-2 font-semibold text-indigo-900">
                  <Bookmark className="h-4 w-4 text-indigo-600" />
                  <span>
                    {isZh
                      ? '4. 底稿直填（Excel 定义名称 → Word 书签一键联动）'
                      : '4. Direct Fill (Excel Defined Names → Word Bookmarks)'}
                  </span>
                </div>
                <p>
                  {isZh
                    ? '支持「实时双窗口」与「离线双文件」双通道：按同名自动匹配或手工改绑，内置元/万元/亿元、千分位、括号负数、百分比与日期格式器，自动拦截 #REF!/空值并输出「旧值→新值」预览与勾稽审计单，映射支持保存为 .snm-map.json 跨年复用。'
                    : 'Supports both Live Windows and Offline Files: auto-matches by name or custom mapping, formats numbers (10k/100M/thousands/percent/dates), blocks Excel error & empty values, previews Old → New diffs, exports reconciliation trails, and saves reusable .snm-map.json recipes.'}
                </p>
              </div>
            </>
          )}

          {tab === 'sheets' && (
            <div className="space-y-3">
              <div className="rounded-xl border border-slate-200 p-3.5 space-y-1">
                <div className="font-semibold text-slate-900 flex items-center gap-1.5">
                  <FileSpreadsheet className="h-4 w-4 text-emerald-600" />
                  {isZh
                    ? '场景一：彻底消除每次打开弹窗“是否更新外部链接”'
                    : 'Scenario 1: Eliminate "Update External Links" Popups'}
                </div>
                <p>
                  {isZh
                    ? '拖入表格进入「单文件管理」→ 点「一键体检清理」清除报错断链与外部链接名称 → 点「导出新文件」并保持勾选「自动根除孤立外部链接注册」。工具会同步删除残留的 externalLink XML 并自动重排剩余 [2]→[1] 索引。'
                    : 'Open the workbook in Single File mode → click Smart Clean to remove broken/external names → Export Clean Copy with "Purge orphaned externalLink registrations" enabled. Remaining [n] indices are automatically remapped.'}
                </p>
              </div>

              <div className="rounded-xl border border-slate-200 p-3.5 space-y-1">
                <div className="font-semibold text-slate-900">
                  {isZh
                    ? '场景二：想删掉某个已被公式引用的名称，又不想满屏 #NAME?'
                    : 'Scenario 2: Delete a Referenced Name Without #NAME? Errors'}
                </div>
                <p>
                  {isZh
                    ? '删除仍有引用的名称时，点击弹窗里的绿色按钮「内联还原公式并删除」。系统会自动把 SUM(Revenue) 还原为 SUM(\'利润表\'!$B$2:$B$10)，复合表达式自动加括号保优先级，再安全删除名称。'
                    : 'When deleting an actively referenced name, choose the green "Inline into Formulas & Delete" button. Formulas expand cleanly (with automatic parentheses for compound expressions) before removing the name.'}
                </p>
              </div>

              <div className="rounded-xl border border-slate-200 p-3.5 space-y-1">
                <div className="font-semibold text-slate-900">
                  {isZh
                    ? '场景三：修改名称作用域（工作簿级 ↔ 工作表级）或批量改名'
                    : 'Scenario 3: Switch Scope (Workbook ↔ Worksheet) & Batch Rename'}
                </div>
                <p>
                  {isZh
                    ? '原生 Excel/WPS 无法修改已有名称的作用域。本工具支持自由切换作用域并自动为跨表公式补齐/剥离表名前缀；勾选多项后点「批量重命名」支持前缀、后缀与正则替换并同步改写全部公式。'
                    : 'Unlike native Excel/WPS, you can freely move names between Workbook and Worksheet scope with automatic cross-sheet prefix synchronization, or batch rename via prefix/suffix/regex.'}
                </p>
              </div>
            </div>
          )}

          {tab === 'docs' && (
            <div className="space-y-3">
              <div className="rounded-xl border border-slate-200 p-3.5 space-y-1">
                <div className="font-semibold text-slate-900 flex items-center gap-1.5">
                  <FileText className="h-4 w-4 text-blue-600" />
                  {isZh
                    ? '场景一：一键清理复制粘贴产生的垃圾书签（绝不破坏目录）'
                    : 'Scenario 1: Clean Copy-Paste Junk Bookmarks Without Breaking TOC'}
                </div>
                <p>
                  {isZh
                    ? '默认自动保护目录与题注内置书签（_Toc* / _Ref* / _Hlt*），精准识别并清除 _Hlk* 粘贴高亮、_GoBack、OLE_LINK* 僵尸链接。注意：删除书签只会移除隐形锚点，正文文字 100% 保留。'
                    : 'Protects TOC and cross-reference bookmarks (_Toc*, _Ref*, _Hlt*) while targeting leftover _Hlk*, _GoBack, and OLE_LINK* junk. Deleting a bookmark removes only its markers — body text is never deleted.'}
                </p>
              </div>

              <div className="rounded-xl border border-slate-200 p-3.5 space-y-1">
                <div className="font-semibold text-slate-900 flex items-center gap-1.5">
                  <Bookmark className="h-4 w-4 text-blue-600" />
                  {isZh
                    ? '场景二：用 CSV / Excel 批量给报告/合同模板填值'
                    : 'Scenario 2: Batch Fill Report / Contract Templates via CSV or JSON'}
                </div>
                <p>
                  {isZh
                    ? '1）打开模板 .docx 点「导出 CSV」获得含 Name 与 Text 列的表格；2）用 Excel/WPS 修改 Text 列填好新内容；3）点「批量填值」导入该 CSV 并「导出新文件」。新文字自动继承原字体/字号/加粗颜色，且保留书签包裹方便下次反复填值。'
                    : '1) Export CSV from your template .docx; 2) Edit the Text column in Excel/WPS; 3) Click Batch Fill to import and export a new .docx. Original font/bold/color styling and bookmark wrappers are preserved.'}
                </p>
              </div>

              <div className="rounded-xl border border-slate-200 p-3.5 space-y-1">
                <div className="font-semibold text-slate-900">
                  {isZh
                    ? '场景三：排查“错误!未找到引用源。”与实时跳转定位'
                    : 'Scenario 3: Spot Dangling Cross-References & Live Jump'}
                </div>
                <p>
                  {isZh
                    ? '右侧「悬空断链」标签页自动揪出指向不存在书签的交叉引用与超链接；在「实时联动」里点击任意书签或引用，Word/WPS 直接滚动并高亮选中对应位置。'
                    : 'The Dangling Refs tab flags fields/hyperlinks targeting missing bookmarks. In Live Link, click any bookmark or reference to scroll and select it straight inside Word or WPS.'}
                </p>
              </div>
            </div>
          )}

          {tab === 'safety' && (
            <div className="space-y-3">
              <div className="rounded-xl border border-emerald-200 bg-emerald-50/50 p-3.5 space-y-1.5">
                <div className="font-semibold text-emerald-900 flex items-center gap-1.5">
                  <ShieldCheck className="h-4 w-4 text-emerald-600" />
                  {isZh ? '四重安全底线' : 'Four Safety Guarantees'}
                </div>
                <ul className="list-disc pl-5 space-y-1 text-emerald-950">
                  <li>
                    {isZh
                      ? '100% 本地离线运行：所有数据仅在你的电脑内存处理，绝不上传任何服务器。'
                      : '100% local & offline: your files never leave your computer.'}
                  </li>
                  <li>
                    {isZh
                      ? '永不静默覆写原文件：离线导出默认生成 _cleaned 新文件；实时联动仅修改打开窗口的内存，后悔直接关闭文档选“不保存”即可 100% 撤回。'
                      : 'Never silently overwrites originals: offline exports a new copy; Live Link edits memory only until you explicitly save.'}
                  </li>
                  <li>
                    {isZh
                      ? '原字节保真：只精准改写受影响的 XML 片段，样式、图表、图片、透视表与 VBA 宏原字节保留。'
                      : 'Byte-exact preservation of styles, charts, drawings, pivots, and VBA macros.'}
                  </li>
                  <li>
                    {isZh
                      ? '内置名称与跨结构保护：默认保护 _xlnm.* / _xlfn.* / _Toc* / _Ref*，跨段落/跨表格书签离线锁定只读正文防损坏。'
                      : 'Protects built-in names/bookmarks and locks cross-structure bookmark text offline.'}
                  </li>
                </ul>
              </div>

              <div className="rounded-xl border border-slate-200 p-3.5 space-y-1.5">
                <div className="font-semibold text-slate-900">
                  {isZh ? '常用快捷键与小技巧' : 'Shortcuts & Tips'}
                </div>
                <div className="grid grid-cols-2 gap-2 text-[11px]">
                  <div className="rounded bg-slate-50 border border-slate-200 px-2.5 py-1.5 flex justify-between">
                    <span>{isZh ? '聚焦搜索框' : 'Focus Search'}</span>
                    <kbd className="font-mono font-semibold text-slate-800">Ctrl + F</kbd>
                  </div>
                  <div className="rounded bg-slate-50 border border-slate-200 px-2.5 py-1.5 flex justify-between">
                    <span>{isZh ? '导出新文件（单文件）' : 'Export (Single File)'}</span>
                    <kbd className="font-mono font-semibold text-slate-800">Ctrl + S</kbd>
                  </div>
                  <div className="rounded bg-slate-50 border border-slate-200 px-2.5 py-1.5 flex justify-between">
                    <span>{isZh ? '撤销 / 重做（单文件）' : 'Undo / Redo'}</span>
                    <kbd className="font-mono font-semibold text-slate-800">Ctrl + Z / Y</kbd>
                  </div>
                  <div className="rounded bg-slate-50 border border-slate-200 px-2.5 py-1.5 flex justify-between">
                    <span>{isZh ? '刷新实时连接' : 'Refresh Live Link'}</span>
                    <kbd className="font-mono font-semibold text-slate-800">F5</kbd>
                  </div>
                  <div className="rounded bg-slate-50 border border-slate-200 px-2.5 py-1.5 flex justify-between">
                    <span>{isZh ? '上下行导航 / 删除' : 'Navigate / Delete'}</span>
                    <kbd className="font-mono font-semibold text-slate-800">↑ ↓ / Del</kbd>
                  </div>
                  <div className="rounded bg-slate-50 border border-slate-200 px-2.5 py-1.5 flex justify-between">
                    <span>{isZh ? '关闭弹窗 / 正则搜索' : 'Close Modal / Regex'}</span>
                    <kbd className="font-mono font-semibold text-slate-800">Esc / .*</kbd>
                  </div>
                </div>
              </div>

              {/* Offline Mode, Update Check & Redacted Diagnostics */}
              <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-3">
                <label className="flex items-start gap-2.5 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={offlineOnly}
                    onChange={(e) => onToggleOfflineOnly(e.target.checked)}
                    className="h-4 w-4 mt-0.5 rounded border-slate-300 text-emerald-600"
                  />
                  <div className="space-y-0.5">
                    <div className="font-semibold text-slate-900 inline-flex items-center gap-1.5">
                      <WifiOff className="h-3.5 w-3.5 text-slate-600" />
                      <span>{t.offlineOnlyMode}</span>
                    </div>
                    <p className="text-[11px] text-slate-500">{t.updateOfflineDisabledHint}</p>
                  </div>
                </label>

                <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-200">
                  <div className="text-[11px] text-slate-600">
                    {offlineOnly ? (
                      <span>{t.updateOfflineDisabledHint}</span>
                    ) : updateInfo?.status === 'update-available' ? (
                      <span className="text-emerald-700 font-medium">
                        {fmt(t.updateAvailableDesc, {
                          ver: updateInfo.latestVersion,
                          cur: updateInfo.currentVersion,
                        })}
                      </span>
                    ) : updateInfo?.status === 'up-to-date' ? (
                      <span className="text-slate-600">
                        {t.updateUpToDate} (v{updateInfo.currentVersion})
                      </span>
                    ) : updateInfo?.status === 'error' ? (
                      <span className="text-slate-500">{t.updateCheckFailed}</span>
                    ) : (
                      <span>v{__APP_VERSION__}</span>
                    )}
                  </div>
                  <div className="flex items-center gap-2">
                    {updateInfo?.status === 'update-available' && (
                      <button
                        type="button"
                        onClick={() => void openExternalUrl(updateInfo.releaseUrl)}
                        className="inline-flex items-center gap-1 rounded-md bg-emerald-600 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-emerald-700"
                      >
                        <ExternalLink className="h-3 w-3" />
                        {t.updateOpenReleaseBtn}
                      </button>
                    )}
                    <button
                      type="button"
                      disabled={offlineOnly || checkingUpdate}
                      onClick={onManualCheckUpdate}
                      className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-100 disabled:opacity-40"
                    >
                      <RefreshCw className={`h-3 w-3 ${checkingUpdate ? 'animate-spin' : ''}`} />
                      {checkingUpdate ? t.updateChecking : t.updateCheckBtn}
                    </button>
                  </div>
                </div>

                <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-200">
                  <span className="text-[11px] text-slate-500 flex-1 min-w-[200px]">
                    {t.diagnosticsPrivacyNote}
                  </span>
                  <button
                    type="button"
                    onClick={() => void handleCopyDiagnostics()}
                    className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-100 shrink-0"
                  >
                    {diagCopied ? (
                      <Check className="h-3 w-3 text-emerald-600" />
                    ) : (
                      <Copy className="h-3 w-3" />
                    )}
                    {diagCopied ? t.diagnosticsCopiedToast : t.copyDiagnosticsBtn}
                  </button>
                </div>
              </div>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="flex items-center justify-between px-5 py-3 border-t border-slate-200 bg-slate-50 text-[11px] text-slate-500">
          <span>
            {t.appName} v{__APP_VERSION__}
          </span>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg bg-slate-900 px-4 py-1.5 text-xs font-medium text-white hover:bg-slate-800"
          >
            {t.close}
          </button>
        </div>
      </ModalShell>
  );
};
