export type Locale = 'zh' | 'en';

export interface Translations {
  appName: string;
  desktopBadge: string;
  webBadge: string;
  modeSingle: string;
  modeBatch: string;
  openFile: string;
  openFiles: string;
  openFolder: string;
  openWithSystem: string;
  dropTitle: string;
  dropSubtitle: string;
  dropOverlay: string;
  supportedFormats: string;
  privacyNote: string;
  healthScore: string;
  sheetsCount: string;
  macrosProtected: string;
  unsavedChanges: string;
  resetChanges: string;
  saveAsNew: string;
  smartClean: string;
  addName: string;
  importNames: string;
  exportCsv: string;
  exportJson: string;
  searchPlaceholder: string;
  filterAll: string;
  filterError: string;
  filterExternal: string;
  filterHidden: string;
  filterUnused: string;
  filterConflict: string;
  filterBuiltin: string;
  colName: string;
  colScope: string;
  colRefersTo: string;
  colRefs: string;
  colStatus: string;
  colActions: string;
  scopeWorkbook: string;
  hiddenLabel: string;
  visibleLabel: string;
  selectedCount: string;
  batchDelete: string;
  batchRename: string;
  batchShow: string;
  batchHide: string;
  clearSelection: string;
  inspectorTabDetails: string;
  inspectorTabExtLinks: string;
  inspectorEmpty: string;
  referencesTitle: string;
  noReferences: string;
  pivotReadonlyHint: string;
  sourceCell: string;
  sourceDefinedName: string;
  sourceDataValidation: string;
  sourceConditionalFormatting: string;
  sourceTable: string;
  sourceChart: string;
  sourcePivotTable: string;
  sourceSparkline: string;
  sourceControl: string;
  sourceQueryTable: string;
  nonRewritableHint: string;
  diagRootCauseTitle: string;
  diagErrorDetail: string;
  diagExternalDetail: string;
  diagConflictDetail: string;
  smartCleanModalTitle: string;
  smartCleanMatchesCount: string;
  smartCleanApply: string;
  inlineDeleteBtn: string;
  inlineDeleteHint: string;
  saveSummaryInlined: string;
  liveNewFromSelection: string;
  liveInlineDeleteSuccess: string;
  loadDemoDocx: string;
  errLegacyDoc: string;
  errMissingDocument: string;
  docxPartsCount: string;
  docxFilterJunk: string;
  docxFilterProtected: string;
  docxFilterEmpty: string;
  docxFilterCrossStructure: string;
  docxColBookmark: string;
  docxColLocation: string;
  docxColPreview: string;
  docxColPage: string;
  docxEmptyAnchor: string;
  docxCrossStructureReadonly: string;
  docxEditTitle: string;
  docxFieldBookmarkName: string;
  docxFieldBookmarkText: string;
  docxTextFillHint: string;
  docxRenameSyncNotice: string;
  docxValidationTooLong40: string;
  docxValidationInvalidChars: string;
  docxDanglingTab: string;
  docxDanglingEmpty: string;
  docxDanglingWarn: string;
  docxRefHyperlink: string;
  docxRefField: string;
  docxRefPageref: string;
  docxRefNoteref: string;
  docxRefHyperlinkField: string;
  docxDangerDeleteProtected: string;
  docxDangerDeleteReferenced: string;
  docxSaveSummaryFilled: string;
  docxSaveSummaryUpdateFields: string;
  docxSaveSuccessToast: string;
  docxBatchFillTitle: string;
  docxBatchFillBtn: string;
  docxBatchFillHint: string;
  docxBatchFillMatched: string;
  docxBatchFillApply: string;
  docxRuleJunk: string;
  docxRuleEmpty: string;
  docxRuleHidden: string;
  docxRuleUnused: string;
  docxRuleProtectSystem: string;
  docxSmartCleanTitle: string;
  liveHostSpreadsheets: string;
  liveHostDocuments: string;
  liveWordEmptyTitle: string;
  liveWordEmptyDesc: string;
  liveWordSafetyHint: string;
  liveWordNewFromSelection: string;
  liveWordAddTitle: string;
  liveWordSelectionPreview: string;
  liveWordGotoSuccess: string;
  liveWordGotoRefSuccess: string;
  liveWordGotoRefTip: string;
  liveWordEditSuccess: string;
  liveWordDeleteSuccess: string;
  liveWordAddSuccess: string;
  liveWordSavedToast: string;
  liveWordSaveInApp: string;
  liveWordDocSelect: string;
  batchKindSheet: string;
  batchKindDoc: string;
  helpBtn: string;
  helpTitle: string;
  helpSubtitle: string;
  helpTabModes: string;
  helpTabSheets: string;
  helpTabDocs: string;
  helpTabSafety: string;
  extLinksEmpty: string;
  extLinkOrphan: string;
  extLinkActive: string;
  extLinkCleanupNote: string;
  editNameTitle: string;
  addNameTitle: string;
  fieldName: string;
  fieldScope: string;
  fieldRefersTo: string;
  fieldComment: string;
  fieldHidden: string;
  renameSyncNotice: string;
  cancel: string;
  confirm: string;
  save: string;
  close: string;
  validationEmpty: string;
  validationTooLong: string;
  validationInvalidStart: string;
  validationInvalidChars: string;
  validationReservedWord: string;
  validationCellAddress: string;
  validationDuplicate: string;
  dangerDeleteTitle: string;
  dangerDeleteBuiltIn: string;
  dangerDeleteReferenced: string;
  dangerDeleteConfirm: string;
  saveSummaryTitle: string;
  saveSummarySubtitle: string;
  saveSummaryAdded: string;
  saveSummaryRemoved: string;
  saveSummaryModified: string;
  saveSummaryRenamed: string;
  saveSummaryOrphanExt: string;
  saveSummaryFullCalc: string;
  saveSummaryNoChanges: string;
  saveSuccessToast: string;
  batchRenameTitle: string;
  batchRenameModePrefix: string;
  batchRenameModeSuffix: string;
  batchRenameModeReplace: string;
  batchRenameFind: string;
  batchRenameReplaceWith: string;
  batchRenameUseRegex: string;
  batchRenamePreview: string;
  batchRenameInvalid: string;
  importTitle: string;
  importStrategySkip: string;
  importStrategyOverwrite: string;
  importPickFile: string;
  importApply: string;
  importPreviewCount: string;
  batchAddFiles: string;
  batchAddFolder: string;
  batchClearList: string;
  batchRuleTitle: string;
  ruleErrors: string;
  ruleExternal: string;
  ruleHidden: string;
  ruleUnused: string;
  ruleProtectBuiltin: string;
  ruleProtectReferenced: string;
  ruleRemoveOrphanExt: string;
  batchRunClean: string;
  batchExportMd: string;
  batchExportCsv: string;
  batchInspectSingle: string;
  batchColFile: string;
  batchColHealth: string;
  batchColNames: string;
  batchColIssues: string;
  batchColToClean: string;
  batchColStatus: string;
  batchEmptyTitle: string;
  batchEmptySubtitle: string;
  batchDoneToast: string;
  statusPending: string;
  statusCleaned: string;
  statusSkipped: string;
  statusError: string;
  errLegacyXls: string;
  errBinaryXlsb: string;
  errInvalidZip: string;
  errMissingWorkbook: string;
  noMatchingNames: string;
  smartCleanEmpty: string;
  loadDemoFile: string;
  modeLive: string;
  pinWindow: string;
  unpinWindow: string;
  openInAppWarning: string;
  switchToLiveBtn: string;
  liveDesktopOnlyTitle: string;
  liveDesktopOnlyDesc: string;
  liveEmptyTitle: string;
  liveEmptyDesc: string;
  liveRefresh: string;
  liveWorkbookSelect: string;
  liveActiveBadge: string;
  liveUnsavedBadge: string;
  liveSafetyHint: string;
  liveSaveInApp: string;
  liveSavedToast: string;
  liveOpenOfflineAudit: string;
  liveGotoBtn: string;
  liveGotoSuccess: string;
  liveEditSuccess: string;
  liveEditRenamedSuccess: string;
  liveDeleteSuccess: string;
  liveAddSuccess: string;
  liveNoDiskFileHint: string;
  undo: string;
  redo: string;
  unhideAll: string;
  upstreamDepsTitle: string;
  liveScanRefs: string;
  liveScanningRefs: string;
  liveScanRefsDone: string;
  liveScanRefsPrompt: string;
  liveGotoCellTip: string;
  liveGotoCellSuccess: string;
  liveSkippedArrayNotice: string;
  // v2.2 Batch 3 additions & domain-accurate copy
  copyText: string;
  copiedToast: string;
  invalidRegexHint: string;
  saveCreateBackupLabel: string;
  savePivotWarningsTitle: string;
  unsavedCloseConfirm: string;
  exportSavedToast: string;
  recentFilesTitle: string;
  clearRecent: string;
  liveRefsStaleBanner: string;
  liveRefsUnscannedDeleteTitle: string;
  liveRefsUnscannedDeleteBody: string;
  liveScanAndContinue: string;
  liveSkipScanForceDelete: string;
  liveAutoScanningNotice: string;
  docxSearchPlaceholder: string;
  docxInspectorEmpty: string;
  docxReferencesTitle: string;
  docxNoReferences: string;
  docxOpenInAppWarning: string;
  docxSmartCleanMatchesCount: string;
  docxNoMatchingBookmarks: string;
  offlineOnlyMode: string;
  // v2.2 Batch 4 diagnostics & update check
  crashTitle: string;
  crashDesc: string;
  crashReloadBtn: string;
  copyDiagnosticsBtn: string;
  diagnosticsCopiedToast: string;
  diagnosticsPrivacyNote: string;
  updateCheckBtn: string;
  updateChecking: string;
  updateUpToDate: string;
  updateAvailableBadge: string;
  updateAvailableDesc: string;
  updateOpenReleaseBtn: string;
  updateOfflineDisabledHint: string;
  updateCheckFailed: string;
  // v2.3 Batch 1 financial safety base
  filterDynamicRef: string;
  sourceIndirect: string;
  indirectRefHint: string;
  ruleProtectDynamicRefs: string;
  sharedCellsBadge: string;
  dangerDeleteSharedCells: string;
  dangerDeleteDynamicRef: string;
  // v2.3 Batch 3 Cross-Fill Workspace
  modeCrossFill: string;
  crossFillChannelLive: string;
  crossFillChannelOffline: string;
  crossFillSourceExcel: string;
  crossFillTargetWord: string;
  crossFillPickExcel: string;
  crossFillPickWord: string;
  crossFillNoLiveExcel: string;
  crossFillNoLiveWord: string;
  crossFillAutoMatch: string;
  crossFillBlockErrors: string;
  crossFillBlockEmpty: string;
  crossFillLoadRecipe: string;
  crossFillSaveRecipe: string;
  crossFillRecipeLoaded: string;
  crossFillColBookmark: string;
  crossFillColSource: string;
  crossFillColRaw: string;
  crossFillColFormatter: string;
  crossFillColDiff: string;
  crossFillColStatus: string;
  crossFillUnmapped: string;
  crossFillStatusReady: string;
  crossFillStatusUnchanged: string;
  crossFillStatusUnmatched: string;
  crossFillStatusBlockedError: string;
  crossFillStatusBlockedEmpty: string;
  crossFillStatusBlockedUnavailable: string;
  crossFillStatusBlockedReadonly: string;
  crossFillRunLiveBtn: string;
  crossFillRunOfflineBtn: string;
  crossFillLiveDoneToast: string;
  crossFillOfflineDoneToast: string;
  crossFillAuditBanner: string;
  crossFillExportAuditMd: string;
  crossFillExportAuditCsv: string;
  crossFillEmptyGuide: string;
  crossFillFilterReady: string;
  crossFillFilterBlocked: string;
  crossFillFilterUnmatched: string;
  // UI shell refinements
  exportMenuBtn: string;
  toggleInspectorShow: string;
  toggleInspectorHide: string;
  themeLight: string;
  themeDark: string;
  unsavedCloseTitle: string;
  unsavedCloseDiscardBtn: string;
  liveHostShortSheets: string;
  liveHostShortDocs: string;
  liveReadOnlyBadge: string;
  liveInlineRetainedNotice: string;
  liveProtectedSkippedNotice: string;
  ruleSectionTargets: string;
  ruleSectionSafety: string;
  batchSummaryStats: string;
  crossFillStatusSummary: string;
  batchRenameChangedCount: string;
  batchRenameInvalidCount: string;
}

const zh: Translations = {
  appName: 'Office·WPS 名称书签助手',
  desktopBadge: '桌面版 · 本地运行',
  webBadge: '纯本地 · 零上传',
  modeSingle: '单文件管理',
  modeBatch: '多文件批处理',
  openFile: '打开表格 / 文档',
  openFiles: '选择多个文件',
  openFolder: '扫描文件夹',
  openWithSystem: '用 Office / WPS 打开',
  dropTitle: '拖入 .xlsx/.xlsm 表格或 .docx/.docm 文档，或点击下方打开',
  dropSubtitle: '100% 本地无损外科手术写回，完整保留样式、排版、公式、图表、透视表与 VBA 宏',
  dropOverlay: '松开鼠标导入 Office 文件',
  supportedFormats: '支持 .xlsx · .xlsm · .docx · .docm',
  privacyNote: '全程离线本地处理，数据绝不离开你的电脑',
  healthScore: '健康分',
  sheetsCount: '工作表',
  macrosProtected: '含 VBA 宏（原字节保护）',
  unsavedChanges: '有未保存修改',
  resetChanges: '还原',
  saveAsNew: '导出新文件',
  smartClean: '一键体检清理',
  addName: '新建名称',
  importNames: '导入清单',
  exportCsv: '导出 CSV',
  exportJson: '导出 JSON',
  searchPlaceholder: '搜索名称、引用位置或备注...',
  filterAll: '全部',
  filterError: '报错断链',
  filterExternal: '外部链接',
  filterHidden: '隐藏名称',
  filterUnused: '未被引用',
  filterConflict: '同名冲突',
  filterBuiltin: '内置保留',
  colName: '名称',
  colScope: '作用域',
  colRefersTo: '引用位置 / 公式',
  colRefs: '被引用',
  colStatus: '诊断标签',
  colActions: '操作',
  scopeWorkbook: '工作簿',
  hiddenLabel: '已隐藏',
  visibleLabel: '可见',
  selectedCount: '已选 {n} 项',
  batchDelete: '删除所选',
  batchRename: '批量重命名',
  batchShow: '设为可见',
  batchHide: '设为隐藏',
  clearSelection: '取消选择',
  inspectorTabDetails: '详情与引用反查',
  inspectorTabExtLinks: '外部链接 ({n})',
  inspectorEmpty: '点击左侧任意名称，查看详细信息与全工作簿引用位置',
  referencesTitle: '引用反查（L1 公式 + L2 图表/透视表）',
  noReferences: '未在公式、数据验证、条件格式、图表或透视表中发现引用',
  pivotReadonlyHint: '透视表数据源引用：重命名时将高亮提示，不直接改写透视缓存',
  sourceCell: '单元格公式',
  sourceDefinedName: '其他名称公式',
  sourceDataValidation: '数据验证',
  sourceConditionalFormatting: '条件格式',
  sourceTable: '超级表公式',
  sourceChart: '图表系列公式',
  sourcePivotTable: '透视表数据源',
  sourceSparkline: '迷你图数据源',
  sourceControl: '表单控件 / 形状',
  sourceQueryTable: '查询表 / PowerQuery',
  nonRewritableHint: '该来源（透视表 / 控件 / 查询表）仅反查保护，重命名时请按需在表格内复核',
  diagRootCauseTitle: '诊断说明',
  diagErrorDetail: '公式含无效错误值：{tokens}',
  diagExternalDetail: '指向外部工作簿：{targets}',
  diagConflictDetail: '与以下作用域存在同名冲突：{scopes}',
  smartCleanModalTitle: '智能清理配置与预览',
  smartCleanMatchesCount: '命中 {n} 个待清理名称',
  smartCleanApply: '移除命中项',
  inlineDeleteBtn: '内联还原公式并删除（推荐）',
  inlineDeleteHint: '将把公式中的名称自动替换回其指向的单元格区域或表达式（复合表达式自动加括号），再安全删除名称，避免产生 #NAME? 错误。',
  saveSummaryInlined: '内联还原并删除',
  liveNewFromSelection: '从当前选区新建',
  liveInlineDeleteSuccess: '已内联还原 {formulas} 处公式并安全删除 {n} 个名称',
  loadDemoDocx: '加载示例 Word 文档',
  errLegacyDoc: '暂不支持老旧 .doc 二进制格式或加密文档，请先用 Word/WPS 另存为未加密的 .docx/.docm。',
  errMissingDocument: '压缩包缺少 word/document.xml，请确认这是有效的 Word/WPS 文档。',
  docxPartsCount: '部件',
  docxFilterJunk: '垃圾残留',
  docxFilterProtected: '内置保护',
  docxFilterEmpty: '空书签',
  docxFilterCrossStructure: '跨结构',
  docxColBookmark: '书签名',
  docxColLocation: '位置',
  docxColPreview: '正文预览',
  docxColPage: '页码',
  docxEmptyAnchor: '（空锚点）',
  docxCrossStructureReadonly: '跨段落/表格/嵌套结构：为保护排版完整，离线模式仅支持预览、改名与删除；如需替换正文请用「实时联动」模式。',
  docxEditTitle: '编辑书签与正文填值',
  docxFieldBookmarkName: '书签名（1–40 字符，字母/汉字/下划线开头，不含空格）',
  docxFieldBookmarkText: '书签正文内容（自动继承原字体/字号/加粗颜色并保留书签包裹）',
  docxTextFillHint: '保存时自动继承原书签样式（<w:rPr>），并保留起止书签标记方便下次再次填值。',
  docxRenameSyncNotice: '重命名书签将同步改写正文、页眉页脚与脚注中的超链接及 REF/PAGEREF 交叉引用域，并写入打开自动更新域标记。',
  docxValidationTooLong40: 'Word / WPS 书签名长度不能超过 40 个字符',
  docxValidationInvalidChars: '书签名只能包含字母、数字、汉字和下划线（不能含空格、点号或横杠）',
  docxDanglingTab: '悬空断链 ({n})',
  docxDanglingEmpty: '未发现指向不存在书签的悬空交叉引用或内部超链接',
  docxDanglingWarn: '以下交叉引用或超链接指向的书签不存在，更新域时将显示「错误!未找到引用源。」',
  docxRefHyperlink: '内部超链接',
  docxRefField: 'REF 交叉引用',
  docxRefPageref: 'PAGEREF 页码引用',
  docxRefNoteref: 'NOTEREF 注释引用',
  docxRefHyperlinkField: 'HYPERLINK 域',
  docxDangerDeleteProtected: '包含 {n} 个内置保护书签（_Toc* / _Ref* / _Hlt*），删除将导致自动目录或交叉引用失效。',
  docxDangerDeleteReferenced: '包含 {n} 个当前仍被超链接或交叉引用域指向的书签，删除后文档更新域会显示「错误!未找到引用源。」（注意：删除书签不会删除正文文字）。',
  docxSaveSummaryFilled: '正文填值更新',
  docxSaveSummaryUpdateFields: '写入 updateFields="true"（打开 Word/WPS 时自动刷新交叉引用显示）',
  docxSaveSuccessToast: '导出成功：{file}（填值 {filled} 处，同步改写 {refs} 处引用）',
  docxBatchFillTitle: 'CSV / JSON 批量填值与改名',
  docxBatchFillBtn: '批量填值',
  docxBatchFillHint: '选择包含 Name 与 Text（及可选 NewName）列的 CSV 或 JSON 文件，一键把新值填入对应书签。建议先点「导出 CSV」作为填值模板。',
  docxBatchFillMatched: '匹配到 {matched} 个可填值书签（共 {total} 行，跳过跨结构或未找到项）',
  docxBatchFillApply: '应用批量填值',
  docxRuleJunk: '垃圾 / 残留书签（_Hlk* 粘贴高亮、_GoBack、OLE_LINK*）',
  docxRuleEmpty: '空书签（长度为 0 的纯锚点）',
  docxRuleHidden: '全部隐藏书签（以下划线 _ 开头）',
  docxRuleUnused: '全文档未被交叉引用/超链接使用的书签',
  docxRuleProtectSystem: '保护目录与交叉引用内置书签（_Toc* / _Ref* / _Hlt*）',
  docxSmartCleanTitle: '文档书签智能清理与预览',
  liveHostSpreadsheets: '表格（Excel / WPS 表格）',
  liveHostDocuments: '文档（Word / WPS 文字）',
  liveWordEmptyTitle: '未检测到正在打开的 Word 或 WPS 文字文档',
  liveWordEmptyDesc: '请先在 Microsoft Word 或 WPS 文字中打开任意文档，然后点击「刷新检测」（不会自动启动空白程序）。',
  liveWordSafetyHint: '实时改动立即同步到 Word / WPS 内存，不自动覆盖硬盘文件——满意后请点保存，后悔可直接关闭文档选“不保存”撤回。',
  liveWordNewFromSelection: '在当前选区打书签',
  liveWordAddTitle: '在当前选中位置新建书签',
  liveWordSelectionPreview: '当前文档选区',
  liveWordGotoSuccess: '已滚动并选中书签 {name}',
  liveWordGotoRefSuccess: '已跳转到引用位置',
  liveWordGotoRefTip: '点击在文档中跳转到该交叉引用/超链接',
  liveWordEditSuccess: '已实时更新书签 {name}（同步更新 {refs} 处引用）',
  liveWordDeleteSuccess: '已实时移除 {n} 个书签锚点（正文保留）',
  liveWordAddSuccess: '已在选区创建书签 {name}',
  liveWordSavedToast: '已通知 Word / WPS 保存当前文档',
  liveWordSaveInApp: '在文档中保存',
  liveWordDocSelect: '当前已打开的文档',
  batchKindSheet: '表格',
  batchKindDoc: '文档',
  helpBtn: '使用说明',
  helpTitle: '快速上手指南',
  helpSubtitle: '3 分钟掌握 Excel / Word / WPS 名称与书签管理',
  helpTabModes: '三大模式怎么选',
  helpTabSheets: '表格高频用法',
  helpTabDocs: '文档高频用法',
  helpTabSafety: '安全与快捷键',
  extLinksEmpty: '当前工作簿未注册任何外部工作簿链接（externalLinks）',
  extLinkOrphan: '已孤立（保存时可根除）',
  extLinkActive: '仍有 {n} 处引用',
  extLinkCleanupNote: '开启「根除孤立外链」后，保存时会自动移除无引用的 externalLink 注册并重排剩余序号，彻底消除打开弹窗。',
  editNameTitle: '编辑定义名称',
  addNameTitle: '新建定义名称',
  fieldName: '名称',
  fieldScope: '作用域',
  fieldRefersTo: '引用位置 / 公式（可省略等号）',
  fieldComment: '备注说明',
  fieldHidden: '隐藏此名称（原生名称管理器中不可见）',
  renameSyncNotice: '重命名后，导出时将通过 Excel 公式词法分析器自动同步改写全工作簿公式与图表引用，并写入重新计算标记。',
  cancel: '取消',
  confirm: '确认',
  save: '确定',
  close: '关闭',
  validationEmpty: '名称不能为空',
  validationTooLong: '名称长度不能超过 255 个字符',
  validationInvalidStart: '首字符必须是字母、汉字、下划线 (_) 或反斜杠 (\\)',
  validationInvalidChars: '不能包含空格或特殊符号（仅允许字母、数字、汉字、_ . ? \\）',
  validationReservedWord: '不能使用保留字（C、R、TRUE、FALSE）',
  validationCellAddress: '不能与单元格地址（如 A1、R1C1）冲突',
  validationDuplicate: '同一作用域下已存在相同名称（不区分大小写）',
  dangerDeleteTitle: '高危删除确认',
  dangerDeleteBuiltIn: '包含 {n} 个内置保留名称（如打印区域/筛选区域），删除可能导致打印或筛选设置失效。',
  dangerDeleteReferenced: '包含 {n} 个当前仍被引用的名称，删除后相关单元格/图表公式可能出现 #NAME? 错误。',
  dangerDeleteConfirm: '确认删除所选名称',
  saveSummaryTitle: '导出前变更核对',
  saveSummarySubtitle: '为确保原文件安全，工具始终导出为新文件，绝不静默覆盖原文件。',
  saveSummaryAdded: '新增名称',
  saveSummaryRemoved: '移除名称',
  saveSummaryModified: '修改名称',
  saveSummaryRenamed: '安全重命名',
  saveSummaryOrphanExt: '保存时自动根除孤立外部链接注册（消除打开弹窗）',
  saveSummaryFullCalc: '写入 fullCalcOnLoad="1"（打开自动刷新公式结果）',
  saveSummaryNoChanges: '当前没有尚未保存的修改，仍可导出清理孤立外链后的副本。',
  saveSuccessToast: '导出成功：{file}（改写 {rewritten} 处公式，移除 {ext} 个孤立外链）',
  batchRenameTitle: '批量重命名（已选 {n} 项）',
  batchRenameModePrefix: '添加前缀',
  batchRenameModeSuffix: '添加后缀',
  batchRenameModeReplace: '查找替换',
  batchRenameFind: '查找内容',
  batchRenameReplaceWith: '替换为 / 文本',
  batchRenameUseRegex: '使用正则表达式',
  batchRenamePreview: '改名预览',
  batchRenameInvalid: '非法或冲突',
  importTitle: '导入名称清单（CSV / JSON）',
  importStrategySkip: '跳过同名项',
  importStrategyOverwrite: '覆盖同名项',
  importPickFile: '选择 CSV 或 JSON 文件',
  importApply: '导入所选名称',
  importPreviewCount: '解析到 {n} 条记录（有效 {valid} 条）',
  batchAddFiles: '添加文件',
  batchAddFolder: '扫描文件夹',
  batchClearList: '清空列表',
  batchRuleTitle: '批量清理规则',
  ruleErrors: '报错 / 断链名称（#REF! / #NAME? 等）',
  ruleExternal: '外部工作簿链接名称（[xxx.xlsx]）',
  ruleHidden: '隐藏名称（hidden="1"）',
  ruleUnused: '全表未被引用名称',
  ruleProtectBuiltin: '保护内置保留名称（打印区域 / 筛选区域）',
  ruleProtectReferenced: '保护当前仍有引用的名称',
  ruleRemoveOrphanExt: '同步根除孤立 externalLinks 注册（去打开弹窗）',
  batchRunClean: '一键批量清理并导出',
  batchExportMd: '导出 Markdown 报告',
  batchExportCsv: '导出 CSV 报告',
  batchInspectSingle: '进入管理',
  batchColFile: '文件',
  batchColHealth: '健康分',
  batchColNames: '条目数',
  batchColIssues: '问题分布',
  batchColToClean: '拟清理',
  batchColStatus: '状态',
  batchEmptyTitle: '拖入多个表格 / 文档文件或扫描整个文件夹',
  batchEmptySubtitle: '一键体检所有 Excel 表格与 Word 文档的健康分、断链与垃圾书签，批量无损清理并生成审计报告',
  batchDoneToast: '批量处理完成：清理 {cleaned} 个文件，跳过 {skipped} 个，失败 {errors} 个',
  statusPending: '待处理',
  statusCleaned: '已清理',
  statusSkipped: '无需清理',
  statusError: '错误',
  errLegacyXls: '暂不支持老旧 .xls 二进制格式或加密工作簿，请先用 Excel/WPS 另存为未加密的 .xlsx/.xlsm。',
  errBinaryXlsb: '暂不支持 .xlsb 二进制工作簿，请先另存为 .xlsx 或 .xlsm。',
  errInvalidZip: '无法解析文件：不是有效的 OOXML 表格压缩包。',
  errMissingWorkbook: '压缩包缺少 xl/workbook.xml，请确认这是有效的 Excel/WPS 表格文件。',
  noMatchingNames: '没有匹配当前筛选条件的名称',
  smartCleanEmpty: '体检通过！未发现可一键清理的报错断链或未引用外部链接名称。',
  loadDemoFile: '加载内置示例表格体验',
  modeLive: '实时联动',
  pinWindow: '窗口置顶',
  unpinWindow: '取消置顶',
  openInAppWarning: '检测到该文件正在 Excel / WPS 中打开：当前读取的是上次按保存（Ctrl+S）时的磁盘版本；导出时将另存为新文件。如需实时同步并点选跳转，请切换到「实时联动」模式。',
  switchToLiveBtn: '切换到实时联动',
  liveDesktopOnlyTitle: '「实时联动」仅在 Windows 桌面版可用',
  liveDesktopOnlyDesc: '请运行编译好的 Windows 桌面端（.exe）以直接附着到正在运行的 Excel / WPS 窗口。',
  liveEmptyTitle: '未检测到正在打开的 Excel 或 WPS 表格',
  liveEmptyDesc: '请先在 Microsoft Excel 或 WPS 表格中打开任意工作簿，然后点击下方「刷新检测」按钮（本工具不会在后台偷偷启动空白软件）。',
  liveRefresh: '刷新检测',
  liveWorkbookSelect: '当前已打开的工作簿',
  liveActiveBadge: '当前窗口',
  liveUnsavedBadge: '有未保存改动',
  liveSafetyHint: '实时改动会立即同步到 Excel / WPS 内存，但绝不自动覆盖硬盘文件——满意后请按保存，后悔可直接关闭表格选“不保存”撤回。',
  liveSaveInApp: '在表格中保存',
  liveSavedToast: '已通知 Excel / WPS 保存当前工作簿',
  liveOpenOfflineAudit: '转入离线深度体检',
  liveGotoBtn: '定位跳转',
  liveGotoSuccess: '已在表格中定位到 {name}',
  liveEditSuccess: '已实时更新名称 {name}',
  liveEditRenamedSuccess: '已实时重命名为 {name}（同步改写 {count} 处公式）',
  liveDeleteSuccess: '已实时删除 {n} 个名称',
  liveAddSuccess: '已实时创建名称 {name}',
  liveNoDiskFileHint: '该工作簿尚未保存到硬盘，请先保存一次后再转入离线深度体检。',
  undo: '撤销',
  redo: '重做',
  unhideAll: '全部取消隐藏',
  upstreamDepsTitle: '上游依赖（本名称引用的其他名称）',
  liveScanRefs: '扫描实时引用',
  liveScanningRefs: '扫描中...',
  liveScanRefsDone: '引用扫描完成：共检查 {cells} 个公式单元格',
  liveScanRefsPrompt: '点击顶部「扫描实时引用」即可反查全工作簿公式与数据验证引用，并支持点击任意引用直跳单元格。',
  liveGotoCellTip: '点击在表格中选中此单元格',
  liveGotoCellSuccess: '已跳转到 {sheet}!{addr}',
  liveSkippedArrayNotice: '（为防损坏，跳过 {n} 个传统数组公式）',
  copyText: '复制',
  copiedToast: '已复制到剪贴板',
  invalidRegexHint: '正则表达式语法无效',
  saveCreateBackupLabel: '覆盖原文件时自动保留一份 .bak 备份（推荐）',
  savePivotWarningsTitle: '透视表数据源提醒（需在 Excel/WPS 中复核）',
  unsavedCloseConfirm: '当前单文件仍有未保存的离线修改，确定直接关闭窗口吗？',
  exportSavedToast: '已导出至 {file}',
  recentFilesTitle: '最近打开',
  clearRecent: '清空',
  liveRefsStaleBanner: '表格已发生编辑，当前引用反查结果可能已过时',
  liveRefsUnscannedDeleteTitle: '尚未完成全表引用反查',
  liveRefsUnscannedDeleteBody: '当前尚未扫描工作簿公式与数据验证引用（或缓存已过时）。直接删除可能误删活跃引用导致 #NAME? 错误，建议先自动反查再决定是否使用内联还原。',
  liveScanAndContinue: '立即反查并继续（推荐）',
  liveSkipScanForceDelete: '跳过反查直接删除',
  liveAutoScanningNotice: '正在执行安全前置引用反查...',
  docxSearchPlaceholder: '搜索书签名、正文预览或文档位置...',
  docxInspectorEmpty: '点击左侧任意书签，查看正文内容与交叉引用/超链接位置',
  docxReferencesTitle: '交叉引用与超链接反查（REF / PAGEREF / NOTEREF / HYPERLINK）',
  docxNoReferences: '未在正文、页眉页脚、脚注、尾注或批注中发现指向该书签的交叉引用或内部超链接',
  docxOpenInAppWarning: '检测到该文档正在 Word / WPS 中打开：当前读取的是上次保存（Ctrl+S）时的磁盘版本；导出时将另存为新文件。如需实时同步并滚动定位，请切换到「实时联动」模式。',
  docxSmartCleanMatchesCount: '命中 {n} 个待清理书签',
  docxNoMatchingBookmarks: '没有匹配当前筛选条件的书签',
  offlineOnlyMode: '纯离线模式（禁用联网更新检查）',
  crashTitle: '界面遇到意外错误',
  crashDesc: '当前视图发生未捕获异常，你的原始办公文档与表格文件均未受影响。可以重新加载界面，或复制脱敏诊断包用于反馈排查。',
  crashReloadBtn: '重新加载界面',
  copyDiagnosticsBtn: '复制脱敏诊断包',
  diagnosticsCopiedToast: '已复制脱敏诊断包',
  diagnosticsPrivacyNote: '诊断包仅含版本号、运行环境与脱敏错误堆栈，绝不含文件路径、公式或书签正文。',
  updateCheckBtn: '检查更新',
  updateChecking: '正在检查...',
  updateUpToDate: '已是最新版本',
  updateAvailableBadge: '发现新版 v{ver}',
  updateAvailableDesc: 'GitHub Releases 已发布新版 v{ver}（当前 v{cur}），点击前往下载页。',
  updateOpenReleaseBtn: '前往发布页',
  updateOfflineDisabledHint: '纯离线模式已开启：应用零网络外联请求。',
  updateCheckFailed: '无法连接 GitHub（不影响本地离线使用）',
  filterDynamicRef: '疑似动态引用',
  sourceIndirect: 'INDIRECT 动态引用',
  indirectRefHint: '检测到 INDIRECT 字符串命中或前缀拼接：删除/改名不会自动改写字符串内部文本，请谨慎核对',
  ruleProtectDynamicRefs: '保护疑似被 INDIRECT 动态引用的名称',
  sharedCellsBadge: '共享公式 · 覆盖 {n} 单元格',
  dangerDeleteSharedCells: '上述引用包含共享/数组公式，实际将波及 {cells} 个单元格。',
  dangerDeleteDynamicRef: '包含 {n} 个疑似被 INDIRECT 动态引用的名称，删除会导致动态公式报 #REF! 错误。',
  modeCrossFill: '底稿直填',
  crossFillChannelLive: '实时双窗口（Excel/WPS → Word/WPS）',
  crossFillChannelOffline: '离线双文件（.xlsx → .docx）',
  crossFillSourceExcel: '来源表格（Excel / WPS）',
  crossFillTargetWord: '目标文档（Word / WPS）',
  crossFillPickExcel: '选择 .xlsx / .xlsm 底稿',
  crossFillPickWord: '选择 .docx / .docm 报告',
  crossFillNoLiveExcel: '未检测到打开的 Excel / WPS 表格',
  crossFillNoLiveWord: '未检测到打开的 Word / WPS 文档',
  crossFillAutoMatch: '同名自动匹配',
  crossFillBlockErrors: '拦截错误值 (#REF! 等)',
  crossFillBlockEmpty: '拦截空值',
  crossFillLoadRecipe: '导入配方',
  crossFillSaveRecipe: '保存配方',
  crossFillRecipeLoaded: '已加载配方「{name}」（{n} 条映射）',
  crossFillColBookmark: 'Word 书签',
  crossFillColSource: '来源 Excel 名称',
  crossFillColRaw: '原始值',
  crossFillColFormatter: '财务格式器',
  crossFillColDiff: '旧值 → 新值预览',
  crossFillColStatus: '状态',
  crossFillUnmapped: '（未绑定）',
  crossFillStatusReady: '待写入',
  crossFillStatusUnchanged: '无变化',
  crossFillStatusUnmatched: '未匹配',
  crossFillStatusBlockedError: '拦截·报错值',
  crossFillStatusBlockedEmpty: '拦截·空值',
  crossFillStatusBlockedUnavailable: '需用实时模式',
  crossFillStatusBlockedReadonly: '跨结构锁定',
  crossFillRunLiveBtn: '一键实时直填到 Word',
  crossFillRunOfflineBtn: '生成填值后新 Word 文档',
  crossFillLiveDoneToast: '已实时写入 {filled} 个书签（失败 {failed} 个），交叉引用域已刷新',
  crossFillOfflineDoneToast: '已导出填值文档：{file}（写入 {filled} 处，同步刷新域）',
  crossFillAuditBanner: '本次已完成 {applied} 项填值（跳过 {skipped} 项），可导出勾稽审计单留存底稿：',
  crossFillExportAuditMd: '导出勾稽单 (MD)',
  crossFillExportAuditCsv: '导出勾稽单 (CSV)',
  crossFillEmptyGuide: '请选择来源 Excel 底稿与目标 Word 报告模板，系统将按同名自动匹配并生成「旧值 → 新值」差异预览。',
  crossFillFilterReady: '待写入',
  crossFillFilterBlocked: '已拦截',
  crossFillFilterUnmatched: '未匹配',
  exportMenuBtn: '导出',
  toggleInspectorShow: '展开详情',
  toggleInspectorHide: '收起详情',
  themeLight: '切换到浅色模式',
  themeDark: '切换到深色模式',
  unsavedCloseTitle: '存在未保存修改',
  unsavedCloseDiscardBtn: '放弃修改并关闭',
  liveHostShortSheets: '表格',
  liveHostShortDocs: '文档',
  liveReadOnlyBadge: '只读打开',
  liveInlineRetainedNotice: '；为防 #NAME?/#REF!，已安全保留 {n} 个未能完全内联的名称（{names}）',
  liveProtectedSkippedNotice: '（跳过 {n} 个受保护单元格）',
  ruleSectionTargets: '清理目标',
  ruleSectionSafety: '安全保护',
  batchSummaryStats: '共 {files} 个文件 · {cleanFiles} 个待清理 · 预计移除 {items} 项',
  crossFillStatusSummary: '共 {all} 项 · 待写入 {ready} · 已拦截 {blocked} · 已勾选 {selected}',
  batchRenameChangedCount: '{n} 项变更',
  batchRenameInvalidCount: '{n} 项冲突/非法',
};

const en: Translations = {
  appName: 'Office & WPS Name & Bookmark Assistant',
  desktopBadge: 'Desktop · Local',
  webBadge: 'Local Only · Zero Upload',
  modeSingle: 'Single File',
  modeBatch: 'Batch Audit & Clean',
  openFile: 'Open Sheet / Doc',
  openFiles: 'Select Files',
  openFolder: 'Scan Folder',
  openWithSystem: 'Open in Office / WPS',
  dropTitle: 'Drop .xlsx/.xlsm workbooks or .docx/.docm documents here',
  dropSubtitle: '100% local surgical OOXML editing — styles, layout, formulas, charts, pivots, and VBA macros preserved byte-for-byte',
  dropOverlay: 'Release to import Office files',
  supportedFormats: 'Supports .xlsx · .xlsm · .docx · .docm',
  privacyNote: 'Runs 100% locally — your files never leave your computer',
  healthScore: 'Health',
  sheetsCount: 'Sheets',
  macrosProtected: 'VBA Macros (Byte-Preserved)',
  unsavedChanges: 'Unsaved Changes',
  resetChanges: 'Reset',
  saveAsNew: 'Export Clean Copy',
  smartClean: 'Smart Clean',
  addName: 'New Name',
  importNames: 'Import',
  exportCsv: 'Export CSV',
  exportJson: 'Export JSON',
  searchPlaceholder: 'Search names, refers-to formulas, or comments...',
  filterAll: 'All',
  filterError: 'Errors',
  filterExternal: 'External',
  filterHidden: 'Hidden',
  filterUnused: 'Unused',
  filterConflict: 'Conflict',
  filterBuiltin: 'Built-in',
  colName: 'Name',
  colScope: 'Scope',
  colRefersTo: 'Refers To',
  colRefs: 'Refs',
  colStatus: 'Diagnostics',
  colActions: 'Actions',
  scopeWorkbook: 'Workbook',
  hiddenLabel: 'Hidden',
  visibleLabel: 'Visible',
  selectedCount: '{n} selected',
  batchDelete: 'Delete Selected',
  batchRename: 'Batch Rename',
  batchShow: 'Unhide',
  batchHide: 'Hide',
  clearSelection: 'Clear',
  inspectorTabDetails: 'Details & References',
  inspectorTabExtLinks: 'External Links ({n})',
  inspectorEmpty: 'Select any defined name on the left to inspect its formula and workbook-wide references.',
  referencesTitle: 'References (L1 Formulas + L2 Charts / Pivots)',
  noReferences: 'No references found in cells, defined names, validations, conditional formats, charts, or pivots.',
  pivotReadonlyHint: 'PivotTable source reference: highlighted during rename; pivot cache is not auto-mutated.',
  sourceCell: 'Cell Formula',
  sourceDefinedName: 'Defined Name',
  sourceDataValidation: 'Data Validation',
  sourceConditionalFormatting: 'Conditional Format',
  sourceTable: 'Excel Table Formula',
  sourceChart: 'Chart Formula',
  sourcePivotTable: 'PivotTable Source',
  sourceSparkline: 'Sparkline Data',
  sourceControl: 'Form Control / Shape',
  sourceQueryTable: 'QueryTable / PowerQuery',
  nonRewritableHint: 'Referenced by PivotTable / Control / QueryTable — highlighted for safety, not auto-mutated on rename.',
  diagRootCauseTitle: 'Diagnostic Details',
  diagErrorDetail: 'Contains error literal(s): {tokens}',
  diagExternalDetail: 'References external workbook(s): {targets}',
  diagConflictDetail: 'Duplicate name exists in other scope(s): {scopes}',
  smartCleanModalTitle: 'Smart Cleanup Rules & Preview',
  smartCleanMatchesCount: '{n} name(s) matched for removal',
  smartCleanApply: 'Remove Matched',
  inlineDeleteBtn: 'Inline into Formulas & Delete (Recommended)',
  inlineDeleteHint: 'Substitutes each name back into consuming formulas (auto-parenthesizing compound expressions) before deleting, preventing #NAME? errors.',
  saveSummaryInlined: 'Inlined & Removed',
  liveNewFromSelection: 'New from Selection',
  liveInlineDeleteSuccess: 'Inlined {formulas} formula(s) and safely deleted {n} name(s)',
  loadDemoDocx: 'Load Demo Word Doc',
  errLegacyDoc: 'Legacy .doc binary or encrypted documents are not supported. Save as unencrypted .docx/.docm first.',
  errMissingDocument: 'Missing word/document.xml — not a valid OOXML Word document.',
  docxPartsCount: 'parts',
  docxFilterJunk: 'Junk',
  docxFilterProtected: 'Protected',
  docxFilterEmpty: 'Empty',
  docxFilterCrossStructure: 'Cross-Struct',
  docxColBookmark: 'Bookmark',
  docxColLocation: 'Part',
  docxColPreview: 'Text Preview',
  docxColPage: 'Page',
  docxEmptyAnchor: '(empty anchor)',
  docxCrossStructureReadonly: 'Spans multiple paragraphs, table cells, or nested elements: offline text editing is locked to protect layout. Use Live Link for rich range replacement.',
  docxEditTitle: 'Edit Bookmark & Fill Value',
  docxFieldBookmarkName: 'Bookmark Name (1–40 chars, starts with letter/underscore, no spaces)',
  docxFieldBookmarkText: 'Bookmark Text (inherits original font/bold/color and preserves wrapper)',
  docxTextFillHint: 'Inherits original run styling (<w:rPr>) and keeps <w:bookmarkStart>/<w:bookmarkEnd> wrapped for future updates.',
  docxRenameSyncNotice: 'Renaming updates internal hyperlinks and REF/PAGEREF/NOTEREF fields across body, headers, footers, and footnotes, and sets updateFields="true".',
  docxValidationTooLong40: 'Word / WPS bookmark names cannot exceed 40 characters',
  docxValidationInvalidChars: 'Only letters, digits, and underscores are allowed (no spaces, dots, or hyphens)',
  docxDanglingTab: 'Dangling Refs ({n})',
  docxDanglingEmpty: 'No dangling cross-references or broken internal hyperlinks found.',
  docxDanglingWarn: 'These fields or hyperlinks target missing bookmarks and will show "Error! Reference source not found." on update.',
  docxRefHyperlink: 'Hyperlink',
  docxRefField: 'REF Field',
  docxRefPageref: 'PAGEREF Field',
  docxRefNoteref: 'NOTEREF Field',
  docxRefHyperlinkField: 'HYPERLINK Field',
  docxDangerDeleteProtected: 'Includes {n} system-protected bookmark(s) (_Toc* / _Ref* / _Hlt*). Deleting may break TOC or cross-references.',
  docxDangerDeleteReferenced: 'Includes {n} referenced bookmark(s). Deleting anchors (body text stays intact) may break cross-references on field update.',
  docxSaveSummaryFilled: 'Text Values Filled',
  docxSaveSummaryUpdateFields: 'Write updateFields="true" so Word/WPS refreshes cross-references on open',
  docxSaveSuccessToast: 'Exported {file} ({filled} filled, {refs} references rewritten)',
  docxBatchFillTitle: 'Batch Fill / Rename via CSV or JSON',
  docxBatchFillBtn: 'Batch Fill',
  docxBatchFillHint: 'Choose a CSV or JSON file with Name and Text (optional NewName) columns. Tip: click Export CSV first to get a ready-to-fill template.',
  docxBatchFillMatched: 'Matched {matched} editable bookmark(s) from {total} row(s)',
  docxBatchFillApply: 'Apply Batch Fill',
  docxRuleJunk: 'Junk / leftover bookmarks (_Hlk*, _GoBack, OLE_LINK*)',
  docxRuleEmpty: 'Empty zero-length bookmarks',
  docxRuleHidden: 'All hidden bookmarks (starting with _)',
  docxRuleUnused: 'Unreferenced bookmarks',
  docxRuleProtectSystem: 'Protect TOC & cross-reference bookmarks (_Toc* / _Ref* / _Hlt*)',
  docxSmartCleanTitle: 'Smart Bookmark Cleanup & Preview',
  liveHostSpreadsheets: 'Spreadsheets (Excel / WPS)',
  liveHostDocuments: 'Documents (Word / WPS Writer)',
  liveWordEmptyTitle: 'No open Word or WPS Writer documents detected',
  liveWordEmptyDesc: 'Open any document in Microsoft Word or WPS Writer first, then click Refresh (this tool never launches hidden instances).',
  liveWordSafetyHint: 'Edits apply live in Word / WPS memory without overwriting disk — save when ready, or close without saving to revert safely.',
  liveWordNewFromSelection: 'Add at Selection',
  liveWordAddTitle: 'Add Bookmark at Current Selection',
  liveWordSelectionPreview: 'Current Selection',
  liveWordGotoSuccess: 'Scrolled to bookmark {name}',
  liveWordGotoRefSuccess: 'Jumped to reference location',
  liveWordGotoRefTip: 'Click to jump to this cross-reference/hyperlink in Word/WPS',
  liveWordEditSuccess: 'Updated bookmark {name} live ({refs} ref(s) synced)',
  liveWordDeleteSuccess: 'Removed {n} bookmark anchor(s) live (text preserved)',
  liveWordAddSuccess: 'Created bookmark {name} at selection',
  liveWordSavedToast: 'Saved document in Word / WPS',
  liveWordSaveInApp: 'Save in App',
  liveWordDocSelect: 'Open Documents',
  batchKindSheet: 'Sheet',
  batchKindDoc: 'Doc',
  helpBtn: 'Guide',
  helpTitle: 'Quick Start Guide',
  helpSubtitle: 'Master Excel, Word & WPS Names and Bookmarks in 3 Minutes',
  helpTabModes: '3 Modes',
  helpTabSheets: 'Spreadsheets',
  helpTabDocs: 'Documents',
  helpTabSafety: 'Safety & Shortcuts',
  extLinksEmpty: 'No external workbook links registered in this file.',
  extLinkOrphan: 'Orphaned (auto-removable)',
  extLinkActive: '{n} active ref(s)',
  extLinkCleanupNote: 'When enabled, orphaned externalLink XML parts and relationships are purged on export and remaining [n] indices are remapped.',
  editNameTitle: 'Edit Defined Name',
  addNameTitle: 'New Defined Name',
  fieldName: 'Name',
  fieldScope: 'Scope',
  fieldRefersTo: 'Refers To (leading "=" optional)',
  fieldComment: 'Comment',
  fieldHidden: 'Hide this name from native Name Manager',
  renameSyncNotice: 'Renaming uses an Excel formula tokenizer to safely update matching L1 + chart formulas and marks fullCalcOnLoad="1".',
  cancel: 'Cancel',
  confirm: 'Confirm',
  save: 'Apply',
  close: 'Close',
  validationEmpty: 'Name cannot be empty',
  validationTooLong: 'Name cannot exceed 255 characters',
  validationInvalidStart: 'Must start with a letter, underscore (_), or backslash (\\)',
  validationInvalidChars: 'Invalid characters (no spaces; allowed: letters, digits, _ . ? \\)',
  validationReservedWord: 'Reserved name (C, R, TRUE, FALSE)',
  validationCellAddress: 'Cannot conflict with a cell reference (e.g. A1, R1C1)',
  validationDuplicate: 'Name already exists in the same scope (case-insensitive)',
  dangerDeleteTitle: 'Confirm High-Risk Deletion',
  dangerDeleteBuiltIn: 'Includes {n} built-in name(s) (e.g. Print_Area / FilterDatabase). Deleting may break print/filter settings.',
  dangerDeleteReferenced: 'Includes {n} actively referenced name(s). Deleting may cause #NAME? errors in formulas or charts.',
  dangerDeleteConfirm: 'Delete Anyway',
  saveSummaryTitle: 'Review Changes Before Export',
  saveSummarySubtitle: 'Original files are never overwritten silently; a clean copy will be exported.',
  saveSummaryAdded: 'Added',
  saveSummaryRemoved: 'Removed',
  saveSummaryModified: 'Modified',
  saveSummaryRenamed: 'Renamed',
  saveSummaryOrphanExt: 'Purge orphaned externalLink registrations on export',
  saveSummaryFullCalc: 'Set fullCalcOnLoad="1" so Excel/WPS refreshes formula caches on open',
  saveSummaryNoChanges: 'No name edits pending. You can still export a copy to purge orphaned external links.',
  saveSuccessToast: 'Exported {file} ({rewritten} formula rewrites, {ext} orphan links removed)',
  batchRenameTitle: 'Batch Rename ({n} selected)',
  batchRenameModePrefix: 'Add Prefix',
  batchRenameModeSuffix: 'Add Suffix',
  batchRenameModeReplace: 'Find & Replace',
  batchRenameFind: 'Find',
  batchRenameReplaceWith: 'Text / Replace With',
  batchRenameUseRegex: 'Use Regular Expression',
  batchRenamePreview: 'Preview',
  batchRenameInvalid: 'Invalid or duplicate',
  importTitle: 'Import Defined Names (CSV / JSON)',
  importStrategySkip: 'Skip duplicates',
  importStrategyOverwrite: 'Overwrite duplicates',
  importPickFile: 'Choose CSV or JSON file',
  importApply: 'Import Names',
  importPreviewCount: 'Parsed {n} rows ({valid} valid)',
  batchAddFiles: 'Add Files',
  batchAddFolder: 'Scan Folder',
  batchClearList: 'Clear List',
  batchRuleTitle: 'Batch Cleanup Rules',
  ruleErrors: 'Broken / Error names (#REF!, #NAME?, etc.)',
  ruleExternal: 'External workbook links ([xxx.xlsx])',
  ruleHidden: 'Hidden names (hidden="1")',
  ruleUnused: 'Unused orphan names',
  ruleProtectBuiltin: 'Protect built-in names (Print_Area / FilterDatabase)',
  ruleProtectReferenced: 'Protect names with active references',
  ruleRemoveOrphanExt: 'Purge orphaned externalLinks registrations',
  batchRunClean: 'Batch Clean & Export',
  batchExportMd: 'Export Markdown Report',
  batchExportCsv: 'Export CSV Report',
  batchInspectSingle: 'Inspect',
  batchColFile: 'File',
  batchColHealth: 'Health',
  batchColNames: 'Items',
  batchColIssues: 'Issues',
  batchColToClean: 'To Clean',
  batchColStatus: 'Status',
  batchEmptyTitle: 'Drop multiple spreadsheets / documents or scan a folder',
  batchEmptySubtitle: 'Audit health scores, broken links, and junk bookmarks across folders and export clean copies with a full report.',
  batchDoneToast: 'Batch complete: {cleaned} cleaned, {skipped} skipped, {errors} failed',
  statusPending: 'Pending',
  statusCleaned: 'Cleaned',
  statusSkipped: 'Clean',
  statusError: 'Error',
  errLegacyXls: 'Legacy .xls binary or encrypted workbooks are not supported. Save as unencrypted .xlsx/.xlsm first.',
  errBinaryXlsb: 'Binary .xlsb workbooks are not supported. Save as .xlsx or .xlsm first.',
  errInvalidZip: 'Invalid spreadsheet archive.',
  errMissingWorkbook: 'Missing xl/workbook.xml — not a valid OOXML spreadsheet.',
  noMatchingNames: 'No defined names match the current filter.',
  smartCleanEmpty: 'Looking good! No broken or unreferenced external names found for smart cleanup.',
  loadDemoFile: 'Load Built-in Demo Workbook',
  modeLive: 'Live Link',
  pinWindow: 'Pin On Top',
  unpinWindow: 'Unpin',
  openInAppWarning: 'This file appears to be open in Excel / WPS: showing the last saved disk snapshot. Export writes a clean copy. Switch to Live Link to edit the open window directly.',
  switchToLiveBtn: 'Switch to Live Link',
  liveDesktopOnlyTitle: 'Live Link is available in the Windows Desktop App',
  liveDesktopOnlyDesc: 'Run the compiled Windows desktop executable (.exe) to attach directly to running Excel / WPS workbooks.',
  liveEmptyTitle: 'No open Excel or WPS workbooks detected',
  liveEmptyDesc: 'Open any spreadsheet in Microsoft Excel or WPS Spreadsheets first, then click Refresh (this tool never launches hidden background instances).',
  liveRefresh: 'Refresh',
  liveWorkbookSelect: 'Open Workbooks',
  liveActiveBadge: 'Active',
  liveUnsavedBadge: 'Unsaved',
  liveSafetyHint: 'Edits apply live in Excel / WPS memory without auto-overwriting disk — save when satisfied, or close without saving to revert safely.',
  liveSaveInApp: 'Save in App',
  liveSavedToast: 'Saved workbook in Excel / WPS',
  liveOpenOfflineAudit: 'Deep Offline Audit',
  liveGotoBtn: 'Jump to Range',
  liveGotoSuccess: 'Selected {name} in spreadsheet',
  liveEditSuccess: 'Updated {name} live',
  liveEditRenamedSuccess: 'Renamed to {name} live ({count} formula rewrites)',
  liveDeleteSuccess: 'Deleted {n} name(s) live',
  liveAddSuccess: 'Created {name} live',
  liveNoDiskFileHint: 'Save this workbook to disk first before running Deep Offline Audit.',
  undo: 'Undo',
  redo: 'Redo',
  unhideAll: 'Unhide All',
  upstreamDepsTitle: 'Upstream Dependencies',
  liveScanRefs: 'Scan Live Refs',
  liveScanningRefs: 'Scanning...',
  liveScanRefsDone: 'Reference scan complete: checked {cells} formula cells',
  liveScanRefsPrompt: 'Click "Scan Live Refs" above to reverse-lookup formula & validation references, then click any hit to jump straight to that cell.',
  liveGotoCellTip: 'Click to select this cell in Excel / WPS',
  liveGotoCellSuccess: 'Jumped to {sheet}!{addr}',
  liveSkippedArrayNotice: ' ({n} legacy CSE array formula(s) skipped safely)',
  copyText: 'Copy',
  copiedToast: 'Copied to clipboard',
  invalidRegexHint: 'Invalid regular expression syntax',
  saveCreateBackupLabel: 'Keep a .bak backup when overwriting the original file (Recommended)',
  savePivotWarningsTitle: 'PivotTable source warnings (review in Excel / WPS)',
  unsavedCloseConfirm: 'You have unsaved offline changes. Close the window anyway?',
  exportSavedToast: 'Exported to {file}',
  recentFilesTitle: 'Recent Files',
  clearRecent: 'Clear',
  liveRefsStaleBanner: 'Workbook changed — cached live references may be stale',
  liveRefsUnscannedDeleteTitle: 'Live references have not been scanned yet',
  liveRefsUnscannedDeleteBody: 'Deleting without scanning formulas & validations may break active references (#NAME?). Run a live scan first so referenced names can be safely inlined.',
  liveScanAndContinue: 'Scan First & Continue (Recommended)',
  liveSkipScanForceDelete: 'Skip Scan & Force Delete',
  liveAutoScanningNotice: 'Scanning workbook references for safety...',
  docxSearchPlaceholder: 'Search bookmarks, text preview, or document part...',
  docxInspectorEmpty: 'Select any bookmark on the left to inspect its text and cross-references / hyperlinks.',
  docxReferencesTitle: 'Cross-References & Hyperlinks (REF / PAGEREF / NOTEREF / HYPERLINK)',
  docxNoReferences: 'No cross-references or internal hyperlinks found across body, headers, footers, footnotes, endnotes, or comments.',
  docxOpenInAppWarning: 'This document appears to be open in Word / WPS: showing the last saved disk snapshot. Export writes a clean copy. Switch to Live Link to edit and scroll the open window directly.',
  docxSmartCleanMatchesCount: '{n} bookmark(s) matched for removal',
  docxNoMatchingBookmarks: 'No bookmarks match the current filter.',
  offlineOnlyMode: 'Pure Offline Mode (disable update checks)',
  crashTitle: 'Something went wrong in the UI',
  crashDesc: 'An unexpected rendering error occurred. Your Office files on disk are untouched. Reload the app or copy a redacted diagnostics bundle for troubleshooting.',
  crashReloadBtn: 'Reload App',
  copyDiagnosticsBtn: 'Copy Redacted Diagnostics',
  diagnosticsCopiedToast: 'Redacted diagnostics copied',
  diagnosticsPrivacyNote: 'Includes version, runtime, and redacted error stacks only — zero file paths, formulas, or bookmark contents.',
  updateCheckBtn: 'Check Updates',
  updateChecking: 'Checking...',
  updateUpToDate: 'Up to date',
  updateAvailableBadge: 'v{ver} available',
  updateAvailableDesc: 'New release v{ver} is available on GitHub Releases (current: v{cur}).',
  updateOpenReleaseBtn: 'Open Releases',
  updateOfflineDisabledHint: 'Pure Offline Mode is enabled: zero outbound network requests.',
  updateCheckFailed: 'Could not reach GitHub (offline features unaffected)',
  filterDynamicRef: 'Dynamic Ref',
  sourceIndirect: 'INDIRECT Dynamic Ref',
  indirectRefHint: 'Matched inside INDIRECT(...) string/concat: renaming or deleting cannot auto-rewrite string literals; verify manually.',
  ruleProtectDynamicRefs: 'Protect names referenced dynamically via INDIRECT(...)',
  sharedCellsBadge: 'Shared · {n} cells',
  dangerDeleteSharedCells: 'Includes shared/array formulas spanning {cells} actual cells.',
  dangerDeleteDynamicRef: 'Includes {n} name(s) potentially referenced dynamically by INDIRECT(...); deleting may break formulas with #REF!.',
  modeCrossFill: 'Direct Fill',
  crossFillChannelLive: 'Live Windows (Excel/WPS → Word/WPS)',
  crossFillChannelOffline: 'Offline Files (.xlsx → .docx)',
  crossFillSourceExcel: 'Source Workbook',
  crossFillTargetWord: 'Target Document',
  crossFillPickExcel: 'Choose .xlsx / .xlsm',
  crossFillPickWord: 'Choose .docx / .docm',
  crossFillNoLiveExcel: 'No open Excel / WPS workbooks detected',
  crossFillNoLiveWord: 'No open Word / WPS documents detected',
  crossFillAutoMatch: 'Auto-match by name',
  crossFillBlockErrors: 'Block Excel errors (#REF!, etc.)',
  crossFillBlockEmpty: 'Block empty values',
  crossFillLoadRecipe: 'Load Recipe',
  crossFillSaveRecipe: 'Save Recipe',
  crossFillRecipeLoaded: 'Loaded recipe "{name}" ({n} mappings)',
  crossFillColBookmark: 'Word Bookmark',
  crossFillColSource: 'Source Excel Name',
  crossFillColRaw: 'Raw Value',
  crossFillColFormatter: 'Formatter',
  crossFillColDiff: 'Old → New Preview',
  crossFillColStatus: 'Status',
  crossFillUnmapped: '(Unmapped)',
  crossFillStatusReady: 'Ready',
  crossFillStatusUnchanged: 'Unchanged',
  crossFillStatusUnmatched: 'Unmatched',
  crossFillStatusBlockedError: 'Blocked · Error',
  crossFillStatusBlockedEmpty: 'Blocked · Empty',
  crossFillStatusBlockedUnavailable: 'Use Live Mode',
  crossFillStatusBlockedReadonly: 'Cross-Struct Locked',
  crossFillRunLiveBtn: 'Fill Live into Word',
  crossFillRunOfflineBtn: 'Export Filled Word Doc',
  crossFillLiveDoneToast: 'Filled {filled} bookmark(s) live ({failed} failed); cross-reference fields refreshed',
  crossFillOfflineDoneToast: 'Exported filled document: {file} ({filled} filled)',
  crossFillAuditBanner: 'Completed {applied} fill(s) ({skipped} skipped). Export reconciliation trail:',
  crossFillExportAuditMd: 'Export Trail (MD)',
  crossFillExportAuditCsv: 'Export Trail (CSV)',
  crossFillEmptyGuide: 'Select a source Excel workbook and target Word document to auto-match defined names to bookmarks with Old → New diff preview.',
  crossFillFilterReady: 'Ready',
  crossFillFilterBlocked: 'Blocked',
  crossFillFilterUnmatched: 'Unmatched',
  exportMenuBtn: 'Export',
  toggleInspectorShow: 'Show Inspector',
  toggleInspectorHide: 'Hide Inspector',
  themeLight: 'Switch to Light Mode',
  themeDark: 'Switch to Dark Mode',
  unsavedCloseTitle: 'Unsaved Changes',
  unsavedCloseDiscardBtn: 'Discard & Close',
  liveHostShortSheets: 'Sheets',
  liveHostShortDocs: 'Docs',
  liveReadOnlyBadge: 'Read-Only',
  liveInlineRetainedNotice: '; safely retained {n} name(s) with un-inlined/protected/INDIRECT consumers ({names})',
  liveProtectedSkippedNotice: ' ({n} protected cell(s) skipped)',
  ruleSectionTargets: 'Cleanup Targets',
  ruleSectionSafety: 'Safety Protections',
  batchSummaryStats: '{files} file(s) · {cleanFiles} to clean · -{items} item(s)',
  crossFillStatusSummary: '{all} total · {ready} ready · {blocked} blocked · {selected} selected',
  batchRenameChangedCount: '{n} changed',
  batchRenameInvalidCount: '{n} invalid',
};

export const dictionaries: Record<Locale, Translations> = { zh, en };

export function detectDefaultLocale(): Locale {
  if (typeof navigator !== 'undefined' && navigator.language.toLowerCase().startsWith('zh')) {
    return 'zh';
  }
  return 'en';
}

export function fmt(template: string, vars: Record<string, string | number>): string {
  return template.replace(/\{(\w+)\}/g, (_, k: string) =>
    vars[k] !== undefined ? String(vars[k]) : `{${k}}`,
  );
}
