/**
 * DSH 数据导出（dsh-data-export）— browser half.
 *
 * Entry: an export icon appended to the workspace section header of the left
 * sidebar (there is no slot for extra header actions, so the button is a DOM
 * node kept alive by a MutationObserver, and the dialog is a `shell.overlay`
 * entry gated by a module-level store).
 *
 * The dialog offers: workspace path + workspace selectors, a resizable
 * session grid with sticky header, frozen leading columns, footer totals,
 * per-turn expansion, multi-row selection and copy, column resize / reorder /
 * visibility, a right-click menu with cost charts), a calendar date range,
 * title or full-text search, and three export formats — an Excel workbook, a
 * Markdown transcript or an archivable session bundle (ZIP with the untouched
 * logs).
 *
 * Loaded through the Web client's lazy-CJS loader: React comes from the module
 * table and everything is written with createElement. Text goes through
 * `ctx.locale.bind(NS)`; `resolveText(NS, key)` would return the namespace.
 */

window.__ModuleLoader__.load({
  id: 'dsh-data-export',
  factory(require) {
    const React = require('react')
    const NS = 'dsh-data-export'

    // Portals let the popups escape the sidebar overlay's stacking context so
    // they cover the whole page (including the in-page title bar). react-dom is
    // part of the client module table; fall back to inline rendering otherwise.
    let createPortal = null
    try {
      const ReactDom = require('react-dom')
      if (ReactDom !== null && typeof ReactDom.createPortal === 'function') createPortal = ReactDom.createPortal
    } catch {
      /* react-dom is optional here; fall back to inline rendering */
    }

    const zh = {
      title: '数据导出',
      entry: '导出数据',
      close: '关闭',
      maximize: '最大化',
      restore: '还原',
      hint: '表格数据来自本机会话日志：勾选会话后可导出 Excel 报表或可归档的会话包。',
      path: '工作空间',
      workspace: '工作区',
      sessions: '会话列表',
      searchPlaceholder: '搜索标题或 ID…',
      searchContent: '内容搜索',
      searching: '搜索中…',
      searchPartial: '内容搜索超时，结果为部分匹配。',
      selectAll: '全选',
      selectNone: '全不选',
      refresh: '刷新',
      columns: '列设置',
      columnsTitle: '列设置',
      columnsHint: '勾选显示的列，拖动行调整顺序；列宽可拖动表头边界调整。',
      resetColumns: '恢复默认',
      freezeUntil: '冻结列',
      freezeNone: '取消冻结',
      sortBy: '排序',
      sortNone: '不排序',
      sortHint: '点击列头切换排序',
      fitHint: '拖动调整列宽，双击按内容自适应',
      chartLabelWidth: '拖动调整名称列宽',
      chartSessions: '会话数',
      chartTotalCost: '总费用',
      chartTotalTokens: '总 Token',
      chartTurns: '轮数',
      chartCalls: '调用次数',
      chartDuration: '总用时',
      chartAvgCost: '平均每轮费用',
      chartAvgTokens: '平均每轮 token',
      chartAvgCalls: '平均每轮调用',
      chartSort: '按数值排序',
      chartOrdinal: '序号跟随',
      chartAvgDuration: '平均每轮用时',
      cardTurns: '总轮数',
      cardCalls: '总调用次数',
      cardInput: '输入 token',
      cardOutput: '输出 token',
      cardCacheRead: '缓存命中',
      cardTotal: '合计 token',
      cardDuration: '总用时',
      cardCost: '总费用',
      refreshDone: '已刷新 {n} 个会话',
      menuRefresh: '刷新选中会话',
      menuRefreshAll: '刷新全部会话',
      syncScroll: '同步滚动',
      chartCostShare: '费用占比',
      chartOther: '其他会话',
      chartPerTurn: '每轮均值对比',
      shortcut: '快捷键 Ctrl+E',
      shortcutOn: '快捷键 {shortcut}',
      shortcutOff: '快捷键已禁用',
      shortcutSettings: '快捷键设置',
      shortcutHint: '点击下方输入框后按下新的组合键；默认 Ctrl+E，留空表示禁用快捷键。',
      shortcutEmpty: '未设置（已禁用）',
      shortcutClear: '清空并禁用',
      shortcutReset: '恢复默认',
      shortcutInvalid: '请使用 Ctrl / Alt / Shift / Meta 加一个按键，或直接按 F1–F12。',
      shortcutSave: '保存',
      shortcutCancel: '取消',
      sessionRange: '会话日期',
      contentRange: '对话日期',
      contentRangeHint: '筛选会话中具体到某次对话的日期范围',
      dateClear: '清除',
      datePrevYear: '上一年',
      dateNextYear: '下一年',
      noTurnsInRange: '该会话在对话日期内没有对话',
      dateToday: '今天',
      showEmpty: '显示空会话',
      hiddenEmpty: '已隐藏空会话',
      selectedCount: '已选',
      datePlaceholder: '选择日期',
      dateYear: '年份',
      dateMonth: '月份',
      keyword: '关键字',
      clear: '清空',
      readingNow: '正在重新读取中..',
      exportingNow: '正在后台导出',
      pickerHint: '没看到保存对话框？它可能被窗口挡住了',
      exportCancelled: '已取消保存，未导出',
      savedToDownloads: '无法写入所选位置，已改为下载到浏览器下载目录',
      filename: '文件名',
      format: '导出格式',
      formatXlsx: 'Excel 工作簿（.xlsx）',
      formatMd: 'Markdown 对话日志（.md）',
      formatJson: 'JSON 数据（.json）',
      formatBundle: '会话包（.zip）',
      collapse: '折叠',
      expand: '展开',
      foldForm: '折叠查询表单',
      unfoldForm: '展开查询表单',
      foldList: '折叠列表',
      foldListHint: '折叠所有已展开的明细',
      paletteTitle: '界面配色',
      paletteHint: '点一组配色可同时设置表头与选中行；暗色主题自动换成深色预设，也可两侧单独挑或自定义',
      palettePair: '配色组合（表头 + 选中行）',
      paletteCustom: '自定义',
      paletteHead: '列表头背景色',
      paletteSelect: '选中行背景色',
      paletteState: '状态列颜色',
      paletteActive: '活跃',
      paletteArchivedState: '归档',
      paletteBg: '背景色',
      paletteFg: '文字色',
      paletteDefault: '默认',
      paletteReset: '恢复默认配色',
      paletteClose: '关闭',
      fieldsTitle: '导出字段设置',
      sheet_summary: '会话汇总',
      sheet_turn: '每轮汇总',
      sheet_daily: '按日汇总',
      sheet_call: '调用明细',
      fieldsHint: '勾选要导出的字段（取消勾选只是不导出该列，不会打乱顺序），拖动行或 ↑ ↓ 调整位置，直接修改名称即可自定义表头；Excel 冻结列随锚点字段的位置自动调整。',
      fieldsDrag: '拖动排序',
      sheetExport: '导出此表',
      sheetExportHint: '取消勾选后该表不写入 Excel（至少保留一张表）',
      fieldsRename: '自定义表头名称',
      fieldsReset: '恢复默认',
      fieldsUp: '上移',
      fieldsDown: '下移',
      pickPath: '请选择工作区路径',
      pickWorkspace: '请选择工作区',
      loading: '加载中…',
      loadingIndex: '正在读取工作区…',
      loadingSessions: '正在统计会话（首次较慢，之后有缓存）…',
      loadingTurns: '正在读取该会话的每轮明细…',
      noWorkspace: '尚未发现任何会话记录。',
      noSession: '该工作区下没有会话。',
      outsideRange: '勾选的会话不在当前日期范围内，请调整日期。',
      exportName: '导出数据',
      noMatch: '没有匹配的会话。',
      noSelection: '请至少勾选一个会话。',
      turns: '轮数',
      calls: '调用次数',
      estimated: '费用合计',
      export: '导出',
      exporting: '正在导出…',
      importBundle: '导入会话包',
      importing: '正在导入…',
      importDone: '导入完成：恢复 {restored} 个会话，跳过 {skipped} 个已存在会话。',
      importHint: '选择此前导出的 .zip 会话包，日志会写回本机 ~/.dsh/sessions。',
      done: '已开始下载。',
      duplicate: '副本',
      emptyRange: '该日期范围内没有对话，请调整日期。',
      badRange: '开始日期不能晚于结束日期。',
      loadFailed: '读取失败',
      exportFailed: '导出失败',
      importFailed: '导入失败',
      retry: '重试',
      turnLabel: '第 {n} 轮',
      colExpand: '展开',
      colIndex: '序号',
      colState: '状态',
      activeTag: '活跃',
      archivedState: '归档',
      menuCopyTurns: '复制明细行',
      copiedTurns: '已复制 {n} 行明细。',
      noTurnRows: '没有可复制的明细行。',
      chartConfig: '配置',
      chartConfigTitle: '图表配置',
      dashboardCards: '仪表板卡片',
      chartVisible: '维度图表',
      chartColumns: '每行图表数',
      chartRows: '每图可视行数',
      chartRowsOption: '{n} 行',
      chartConfigHint: '勾选要显示的内容；仪表板会按可用宽度自动换行。',
      chartConfigReset: '恢复默认',
      turnSelectedCount: '已选明细',
      colStart: '开始时间',
      colEnd: '结束时间',
      colDuration: '用时',
      colTitle: '会话/详细',
      scopeLabel: '选择分类',
      scopeAll: '全部',
      scopeActive: '活跃',
      scopeArchived: '归档',
      scopeHint: '按会话状态过滤',
      archivedTag: '已归档',
      colWorkspace: '工作区',
      allPaths: '全部空间',
      allWorkspaces: '全部工作区',
      colTurns: '轮数',
      colCalls: '调用次数',
      colInput: '输入 token',
      colCacheRead: '缓存命中',
      colCacheHit: '缓存命中率',
      colCacheWrite: '缓存写入',
      colOutput: '输出 token',
      colTotal: '合计 token',
      colCostCny: '费用 (¥)',
      colCostUsd: '费用 ($)',
      colId: '会话 ID',
      totals: '合计',
      rowHint: '点击行选中，Ctrl/Shift 多选，右键查看更多操作。',
      menuAll: '全选',
      menuInvert: '反选',
      menuExpand: '展开',
      menuCollapse: '折叠',
      menuCollapseOthers: '折叠其他',
      menuClearAll: '取消全选(含明细)',
      menuCopy: '复制选中行',
      menuCopyText: '复制选中文本',
      copiedText: '已复制选中文本。',
      menuChart: '查看图表',
      menuChartRows: '查询选中行图表',
      menuChartDetails: '查询选中明细图表',
      menuExport: '导出选中会话',
      menuColumns: '列设置',
      copied: '已复制 {n} 行到剪贴板。',
      copyFailed: '复制失败，请在表格内手动选择文本。',
      chartMetrics: '各会话多维对比',
      chartMetricsSingle: '各轮明细对比',
      chartTitleSingle: '{title} · 逐轮明细',
      chartSubtitleSingle: '按开始时间筛选 {from} ~ {to}',
      chartAvgDuration: '平均每轮用时',
      cardTurns: '总轮数',
      cardCalls: '总调用次数',
      cardInput: '输入 token',
      cardOutput: '输出 token',
      cardCacheRead: '缓存命中',
      cardTotal: '合计 token',
      cardDuration: '总用时',
      cardCost: '总费用',
      syncScroll: '同步滚动',
      chartTokensShare: 'Token 构成（百分比）',
      chartInputOutput: '输入 vs 输出（不含缓存）',
      sortTurns: '明细同步排序',
      sortTurnsHint: '主表按某列排序时，展开的明细行也按同一列排序',
      chartTitle: '选中会话费用与 Token',
      chartTitleDetails: '选中明细费用与 Token',
      chartCostTitle: '费用（人民币）',
      chartTokensTitle: 'Token 构成',
      chartEmpty: '请先勾选会话。',
      chartEmptyDetails: '请先勾选明细。',
      matchBadge: '命中 {n}',
      sliceHint: '仅显示前 12 个会话',
      chartSubtitle: '费用与 Token 对比',
      chartSubtitleRange: '按开始时间筛选 {from} ~ {to}',
      chartLegendInput: '输入',
      chartLegendCache: '缓存命中',
      chartLegendOutput: '输出',
      chartCostAxis: '费用（CNY）',
      chartTokenAxis: 'Token（输入 + 缓存命中 + 输出）',
      weekdays: '一 二 三 四 五 六 日',
    }

    const en = {
      title: 'Data Export',
      entry: 'Export data',
      close: 'Close',
      maximize: 'Maximise',
      restore: 'Restore',
      hint: 'Numbers come from the local session logs. Tick sessions to export an Excel workbook or an archivable session bundle.',
      path: 'Workspace root',
      workspace: 'Workspace',
      sessions: 'Sessions',
      searchPlaceholder: 'Search title or id…',
      searchContent: 'Message content',
      searching: 'Searching…',
      searchPartial: 'Content search timed out — results are partial.',
      selectAll: 'Select all',
      selectNone: 'Clear',
      refresh: 'Refresh',
      columns: 'Columns',
      columnsTitle: 'Columns',
      columnsHint: 'Tick columns to show and drag rows to reorder; drag header edges to resize.',
      resetColumns: 'Reset',
      freezeUntil: 'Freeze columns',
      freezeNone: 'No frozen columns',
      sortBy: 'Sort by',
      sortNone: 'No sorting',
      sortHint: 'Click a header to sort',
      fitHint: 'Drag to resize the column, double-click to fit its content',
      chartLabelWidth: 'Drag to resize the label column',
      chartSessions: 'Sessions',
      chartTotalCost: 'Total cost',
      chartTotalTokens: 'Total tokens',
      chartTurns: 'Turns',
      chartCalls: 'Calls',
      chartDuration: 'Total time',
      chartAvgCost: 'Avg cost / turn',
      chartAvgTokens: 'Avg tokens / turn',
      chartAvgCalls: 'Avg calls / turn',
      chartSort: 'Sort by value',
      chartOrdinal: 'Number follows rows',
      chartAvgDuration: 'Avg time / turn',
      cardTurns: 'Total turns',
      cardCalls: 'Total calls',
      cardInput: 'Input tokens',
      cardOutput: 'Output tokens',
      cardCacheRead: 'Cache hits',
      cardTotal: 'Total tokens',
      cardDuration: 'Total time',
      cardCost: 'Total cost',
      chartCostShare: 'Cost share',
      chartOther: 'Other sessions',
      chartPerTurn: 'Per-turn averages',
      shortcut: 'Shortcut Ctrl+E',
      shortcutOn: 'Shortcut {shortcut}',
      shortcutOff: 'Shortcut disabled',
      shortcutSettings: 'Shortcut settings',
      shortcutHint: 'Focus the box below and press a new combination. Ctrl+E by default; clear it to disable the shortcut.',
      shortcutEmpty: 'Not set (disabled)',
      shortcutClear: 'Clear and disable',
      shortcutReset: 'Restore default',
      shortcutInvalid: 'Use Ctrl / Alt / Shift / Meta plus a key, or press F1–F12.',
      shortcutSave: 'Save',
      shortcutCancel: 'Cancel',
      sessionRange: 'Session date',
      contentRange: 'Conversation date',
      contentRangeHint: 'Filters the turns inside the sessions by their own dates',
      dateClear: 'Clear',
      datePrevYear: 'Previous year',
      dateNextYear: 'Next year',
      noTurnsInRange: 'No turns of this session fall inside the conversation dates',
      dateToday: 'Today',
      showEmpty: 'Show empty sessions',
      hiddenEmpty: 'empty sessions hidden',
      selectedCount: 'Selected',
      datePlaceholder: 'Pick a date',
      dateYear: 'Year',
      dateMonth: 'Month',
      keyword: 'Keyword',
      clear: 'Clear',
      readingNow: 'Re-reading...',
      exportingNow: 'Exporting in the background',
      pickerHint: 'No save dialog? It may be hidden behind the window',
      exportCancelled: 'Save cancelled, nothing was exported',
      savedToDownloads: 'Could not write to the chosen folder; the file went to the downloads folder instead',
      filename: 'File name',
      format: 'Format',
      formatXlsx: 'Excel workbook (.xlsx)',
      formatMd: 'Markdown transcript (.md)',
      formatJson: 'JSON data (.json)',
      formatBundle: 'Session bundle (.zip)',
      collapse: 'Collapse',
      expand: 'Expand',
      foldForm: 'Collapse the filters',
      unfoldForm: 'Expand the filters',
      foldList: 'Collapse the list',
      foldListHint: 'Collapse every expanded detail row',
      paletteTitle: 'Colours',
      paletteHint: 'One click sets both the header and the selected row; dark mode swaps to the darker presets. Pick either side alone, or go custom',
      palettePair: 'Matched pairs (header + selected row)',
      paletteCustom: 'Custom',
      paletteHead: 'Column header background',
      paletteSelect: 'Selected row background',
      paletteState: 'Status column colours',
      paletteActive: 'Active',
      paletteArchivedState: 'Archived',
      paletteBg: 'Background',
      paletteFg: 'Text',
      paletteDefault: 'Default',
      paletteReset: 'Reset colours',
      paletteClose: 'Close',
      fieldsTitle: 'Export fields',
      sheet_summary: 'Session summary',
      sheet_turn: 'Per-turn',
      sheet_daily: 'Per-day',
      sheet_call: 'Per-call',
      fieldsHint: 'Tick the fields to export (unticking only drops that column and never reshuffles the order), drag a row or use the arrows to move it, and edit the name to rename the Excel header.',
      fieldsDrag: 'Drag to reorder',
      sheetExport: 'Export this sheet',
      sheetExportHint: 'Uncheck to leave this worksheet out of the workbook (at least one sheet stays on).',
      fieldsRename: 'Custom header label',
      fieldsReset: 'Restore defaults',
      fieldsUp: 'Move up',
      fieldsDown: 'Move down',
      pickPath: 'Choose a workspace path',
      pickWorkspace: 'Choose a workspace',
      loading: 'Loading…',
      loadingIndex: 'Reading workspaces…',
      loadingSessions: 'Summarising sessions (slow once, then cached)…',
      loadingTurns: 'Reading this session’s turns…',
      noWorkspace: 'No session logs found yet.',
      noSession: 'This workspace has no sessions.',
      outsideRange: 'The ticked sessions fall outside the date windows; adjust the dates.',
      exportName: 'dsh-export',
      noMatch: 'No matching sessions.',
      noSelection: 'Tick at least one session.',
      turns: 'Turns',
      calls: 'Calls',
      estimated: 'Total cost',
      export: 'Export',
      exporting: 'Exporting…',
      importBundle: 'Import bundle',
      importing: 'Importing…',
      importDone: 'Imported {restored} session(s), skipped {skipped} existing.',
      importHint: 'Pick a .zip bundle exported earlier; logs are written back to ~/.dsh/sessions.',
      done: 'Download started.',
      duplicate: 'duplicate',
      emptyRange: 'No turns in this range — adjust the dates.',
      badRange: 'Start date cannot be after the end date.',
      loadFailed: 'Could not load',
      exportFailed: 'Export failed',
      importFailed: 'Import failed',
      retry: 'Retry',
      turnLabel: 'Turn {n}',
      colExpand: 'Expand',
      colIndex: '#',
      colState: 'State',
      activeTag: 'Active',
      archivedState: 'Archived',
      menuCopyTurns: 'Copy detail rows',
      copiedTurns: 'Copied {n} detail row(s).',
      noTurnRows: 'No detail rows to copy.',
      chartConfig: 'Configure',
      chartConfigTitle: 'Chart settings',
      dashboardCards: 'Dashboard cards',
      chartVisible: 'Dimension charts',
      chartColumns: 'Charts per row',
      chartRows: 'Visible rows per chart',
      chartRowsOption: '{n} rows',
      chartConfigHint: 'Tick what to show; cards wrap as space allows.',
      chartConfigReset: 'Reset',
      turnSelectedCount: 'Detail rows selected',
      colStart: 'Start',
      colEnd: 'End',
      colDuration: 'Duration',
      colTitle: 'Session / details',
      scopeLabel: 'Category',
      scopeAll: 'All',
      scopeActive: 'Active',
      scopeArchived: 'Archived',
      scopeHint: 'Filter by session state',
      archivedTag: 'Archived',
      colWorkspace: 'Workspace',
      allPaths: 'All roots',
      allWorkspaces: 'All workspaces',
      colTurns: 'Turns',
      colCalls: 'Calls',
      colInput: 'Input tokens',
      colCacheRead: 'Cache read',
      colCacheHit: 'Cache hit rate',
      colCacheWrite: 'Cache write',
      colOutput: 'Output tokens',
      colTotal: 'Total tokens',
      colCostCny: 'Cost (CNY)',
      colCostUsd: 'Cost (USD)',
      colId: 'Session ID',
      totals: 'Total',
      rowHint: 'Click a row to select, Ctrl/Shift for multi-select, right-click for more.',
      menuAll: 'Select all',
      menuInvert: 'Invert',
      menuExpand: 'Expand',
      menuCollapse: 'Collapse',
      menuCollapseOthers: 'Collapse others',
      menuClearAll: 'Clear selection (incl. details)',
      menuCopy: 'Copy selected rows',
      menuCopyText: 'Copy selection',
      copiedText: 'Copied the selected text.',
      menuChart: 'View chart',
      menuChartRows: 'Query selected rows chart',
      menuChartDetails: 'Query selected details chart',
      menuExport: 'Export selected',
      menuColumns: 'Columns',
      copied: 'Copied {n} row(s) to the clipboard.',
      copyFailed: 'Copy failed — select the text manually.',
      chartMetrics: 'Per-session metrics',
      chartMetricsSingle: 'Per-turn metrics',
      chartTitleSingle: '{title} · per-turn details',
      chartSubtitleSingle: 'Turns filtered by {from} ~ {to}',
      chartAvgDuration: 'Avg duration per turn',
      refreshDone: 'Refreshed {n} sessions',
      menuRefresh: 'Refresh selected',
      menuRefreshAll: 'Refresh all',
      syncScroll: 'Sync scroll',
      chartTokensShare: 'Token composition (share)',
      chartInputOutput: 'Input vs output (no cache)',
      sortTurns: 'Sort details with the table',
      sortTurnsHint: 'Sort expanded detail rows by the same column',
      chartTitle: 'Cost and tokens of the selected sessions',
      chartTitleDetails: 'Cost and tokens of the selected details',
      chartCostTitle: 'Cost (CNY)',
      chartTokensTitle: 'Token mix',
      chartEmpty: 'Tick some sessions first.',
      chartEmptyDetails: 'Tick some detail rows first.',
      matchBadge: '{n} hit(s)',
      sliceHint: 'Showing the first 12 sessions only',
      chartSubtitle: 'Cost and token comparison',
      chartSubtitleRange: 'Turns filtered by {from} ~ {to}',
      chartLegendInput: 'Input',
      chartLegendCache: 'Cache read',
      chartLegendOutput: 'Output',
      chartCostAxis: 'Cost (CNY)',
      chartTokenAxis: 'Tokens (input + cache read + output)',
      weekdays: 'M T W T F S S',
    }

    /** Fetch JSON and turn non-2xx or `{ok:false}` bodies into an Error. */
    async function requestJson(url, init) {
      const response = await fetch(url, init)
      let payload = null
      try {
        payload = await response.json()
      } catch {
        payload = null
      }
      if (!response.ok || payload === null || payload.ok !== true) {
        const message = payload?.error?.message ?? `HTTP ${response.status}`
        throw new Error(message)
      }
      return payload
    }

    const formatCount = value => (typeof value === 'number' ? value.toLocaleString('en-US') : '')
    // Token volumes get a compact unit (K / M) so big numbers stay readable.
    const clipText = (value, max) => {
  const text = String(value ?? '')
  return text.length > max ? `${text.slice(0, max - 1)}…` : text
}

// Fit a label to a pixel budget: CJK glyphs are about one em wide, latin about 0.55 em.
const glyphWidth = (char, fontSize = 12) => {
  if (/[\u2e80-\u9fff\u3000-\u303f\uff00-\uffef]/.test(char)) return fontSize
  if (/[A-Z0-9]/.test(char)) return fontSize * 0.62
  if (/[a-z]/.test(char)) return fontSize * 0.55
  return fontSize * 0.42
}
const textWidth = (value, fontSize = 12) => {
  let width = 0
  for (const char of String(value ?? '')) width += glyphWidth(char, fontSize)
  return width
}
const fitText = (value, maxPx, fontSize = 12) => {
  const text = String(value ?? '')
  const budget = Math.max(0, maxPx) - fontSize
  if (budget <= 0) return ''
  let used = 0
  let out = ''
  for (const char of text) {
    const width = glyphWidth(char, fontSize)
    if (used + width > budget) return `${out.replace(/\s+$/, '')}…`
    used += width
    out += char
  }
  return out
}

const compactTokens = value => {
      if (typeof value !== 'number' || !Number.isFinite(value)) return ''
      const trimZeros = text => (text.includes('.') ? text.replace(/0+$/, '').replace(/\.$/, '') : text)
      const abs = Math.abs(value)
      if (abs >= 1e6) return `${trimZeros((value / 1e6).toFixed(2))}M`
      if (abs >= 1e3) return `${trimZeros((value / 1e3).toFixed(1))}K`
      return formatCount(value)
    }
    const moneyCny = value => (typeof value === 'number' ? `¥${value.toFixed(4)}` : '')
    const moneyUsd = value => (typeof value === 'number' ? `$${value.toFixed(4)}` : '')
    const moneyCnyShort = value => (typeof value === 'number' ? `¥${value.toFixed(2)}` : '')
    const moneyUsdShort = value => (typeof value === 'number' ? `$${value.toFixed(2)}` : '')

    // Cache hit rate is the share of prompt tokens served from cache.
    const cacheHitRate = row => {
      const read = Number(row?.cacheRead ?? 0)
      const prompt = Number(row?.input ?? 0) + read
      return prompt > 0 ? (read / prompt) * 100 : null
    }
    const cacheHitText = row => {
      const rate = cacheHitRate(row)
      return rate === null ? '-' : `${rate.toFixed(1)}%`
    }

    const durationText = value => {
      if (typeof value !== 'number' || !Number.isFinite(value) || value <= 0) return ''
      const total = Math.round(value / 1000)
      const hours = Math.floor(total / 3600)
      const minutes = Math.floor((total % 3600) / 60)
      const seconds = total % 60
      const pad = part => String(part).padStart(2, '0')
      return `${hours}:${pad(minutes)}:${pad(seconds)}`
    }

    const VN_DATE = new Intl.DateTimeFormat('en-US', { timeZone: 'Asia/Shanghai', year: 'numeric', month: '2-digit', day: '2-digit' })
    const VN_TIME = new Intl.DateTimeFormat('en-US', { timeZone: 'Asia/Shanghai', hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false })

    // Built from parts so the output stays ISO on runtimes with small ICU.
    const partsOf = (formatter, ms) => {
      const map = {}
      for (const part of formatter.formatToParts(new Date(ms))) map[part.type] = part.value
      return map
    }

    const dateOfMs = ms => {
      if (typeof ms !== 'number' || ms <= 0) return ''
      const parts = partsOf(VN_DATE, ms)
      return `${parts.year}-${parts.month}-${parts.day}`
    }

    const timeOfMs = ms => {
      if (typeof ms !== 'number' || ms <= 0) return ''
      const parts = partsOf(VN_TIME, ms)
      const hour = parts.hour === '24' ? '00' : parts.hour
      return `${hour}:${parts.minute}:${parts.second}`
    }

    /** `YYYY-MM-DD` (Asia/Shanghai) -> first/last millisecond of that day. */
    const dayStartMs = iso => {
      const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso))
      if (match === null) return -Infinity
      return Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3])) - 8 * 3600000
    }
    const dayEndMs = iso => {
      const start = dayStartMs(iso)
      return Number.isFinite(start) ? start + 86400000 - 1 : Infinity
    }

    const dayText = () => dateOfMs(Date.now())
    const clockText = () => {
      const now = new Date()
      const pad = value => String(value).padStart(2, '0')
      return `${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`
    }
    const defaultName = (base, suffix) => `${base}_${dayText()}_${clockText()}.${suffix}`


    const suffixOfFormat = value => (value === 'md' ? 'md' : (value === 'json' ? 'json' : (value === 'bundle' ? 'zip' : 'xlsx')))

    // The title bar is a different component from the export form, so progress
    // text ("reading", elapsed time) is shared through a tiny store.
    const STATUS_EMPTY = { text: '', busySince: 0, tone: 'error', progress: null, action: null }
    const panelStatus = {
      value: STATUS_EMPTY,
      listeners: new Set(),
      emit() {
        for (const listener of Array.from(this.listeners)) {
          try { listener() } catch { /* a broken listener must not break the store */ }
        }
      },
      set(text, busySince = 0, tone = 'error', progress = null, action = null) {
        const next = { text, busySince, tone, progress, action }
        if (this.value.text === next.text && this.value.busySince === next.busySince
          && this.value.tone === next.tone && this.value.progress === next.progress
          && this.value.action === next.action) return
        this.value = next
        this.emit()
      },
      subscribe(listener) {
        panelStatus.listeners.add(listener)
        return () => { panelStatus.listeners.delete(listener) }
      },
      snapshot() { return panelStatus.value },
    }
    const usePanelStatus = () => {
      if (typeof React.useSyncExternalStore !== 'function') return STATUS_EMPTY
      return React.useSyncExternalStore(panelStatus.subscribe, panelStatus.snapshot, () => STATUS_EMPTY)
    }

    const PanelStatusNote = ({ t }) => {
      const status = usePanelStatus()
      const [now, setNow] = React.useState(Date.now())
      React.useEffect(() => {
        if (status.busySince === 0) return undefined
        setNow(Date.now())
        const timer = window.setInterval(() => setNow(Date.now()), 200)
        return () => window.clearInterval(timer)
      }, [status.busySince])
      if (status.text === '') return null
      // Exports report a percentage and keep the elapsed counter after it;
      // reads (which cannot know a total) show the counter alone.
      const seconds = status.busySince === 0
        ? ''
        : `(${(Math.max(0, now - status.busySince) / 1000).toFixed(1)}s)`
      const text = status.progress !== null
        ? `${status.text} ${status.progress}%${seconds === '' ? '' : ` ${seconds}`}`
        : `${status.text}${seconds}`
      const color = status.tone === 'success' ? token.success : token.error
      if (status.action === null) {
        return React.createElement('span', {
          role: 'status',
          style: { fontSize: 12, fontWeight: 500, marginLeft: 12, whiteSpace: 'nowrap', color },
        }, text)
      }
      return React.createElement('span', {
        role: 'status',
        style: { fontSize: 12, fontWeight: 500, marginLeft: 12, whiteSpace: 'nowrap', color, display: 'inline-flex', alignItems: 'center', gap: 8 },
      }, [
        React.createElement('span', { key: 'text' }, text),
        React.createElement('button', {
          key: 'action', type: 'button', onClick: status.action.onClick,
          style: {
            border: 'none', background: 'transparent', padding: 0, cursor: 'pointer',
            color, fontSize: 12, fontWeight: 500, textDecoration: 'underline', fontFamily: 'inherit',
          },
        }, status.action.label),
      ])
    }

    const safeName = value => String(value ?? '').replace(/[\\/:*?"<>|\u0000-\u001f]+/g, '-').replace(/\s+/g, ' ').trim()

    const loadStored = (key, fallback) => {
      try {
        const raw = window.localStorage.getItem(key)
        if (raw === null) return fallback
        const parsed = JSON.parse(raw)
        return parsed ?? fallback
      } catch {
        return fallback
      }
    }

    const saveStored = (key, value) => {
      try {
        window.localStorage.setItem(key, JSON.stringify(value))
      } catch {
        // Storage is a convenience; private-mode failures must not break the UI.
      }
    }

    const token = {
      label: 'var(--dsw-alias-label-primary)',
      secondary: 'var(--dsw-alias-label-secondary)',
      tertiary: 'var(--dsw-alias-label-tertiary)',
      border: 'var(--dsw-alias-border-l1)',
      borderStrong: 'var(--dsw-alias-border-l3)',
      fieldBg: 'var(--dsw-alias-bg-layer-2)',
      cardBg: 'var(--dsw-alias-bg-layer-1)',
      primary: 'var(--dsw-alias-state-business-primary)',
      primaryFg: 'var(--dsw-alias-label-primary-foreground)',
      error: 'var(--dsw-alias-state-error-primary)',
      success: 'var(--dsw-alias-state-success-primary)',
      hover: 'var(--dsw-alias-interactive-bg-hover)',
      scrim: 'rgba(8, 10, 16, 0.42)',
    }
    /**
     * The status column paints its own tint, so it cannot rely on CSS variables
     * alone: the light theme wants dark text on a faint wash, the dark theme
     * wants a brighter wash and a lighter label. Sampling the page background is
     * enough to tell the two apart.
     */
    const themeIsDark = () => {
      if (typeof document === 'undefined' || typeof window === 'undefined'
        || typeof window.getComputedStyle !== 'function') return false
      const luminance = value => {
        const match = /rgba?\(([^)]+)\)/.exec(String(value ?? ''))
        if (match === null) return null
        const parts = match[1].split(/[\s,/]+/).filter(part => part !== '').map(Number)
        if (parts.length < 3 || parts.some(Number.isNaN)) return null
        const alpha = parts.length > 3 ? parts[3] : 1
        if (alpha < 0.4) return null
        return 0.2126 * parts[0] + 0.7152 * parts[1] + 0.0722 * parts[2]
      }
      for (const node of [document.body, document.documentElement]) {
        if (node === null || node === undefined) continue
        const value = luminance(window.getComputedStyle(node).backgroundColor)
        if (value !== null) return value < 128
      }
      return false
    }

    // One label style for every field caption: it follows the theme's label token
    // so light and dark themes keep the same contrast.
    const FORM_LABEL = { fontSize: 12, color: token.secondary, fontWeight: 500, whiteSpace: 'nowrap' }

    /** One stylesheet for control hover/focus rings; inline borders can't express them. */
    function ensureFieldStyles() {
      if (typeof document === 'undefined' || document.getElementById('dsxe-field-css') !== null) return
      const node = document.createElement('style')
      node.id = 'dsxe-field-css'
      node.textContent = [
        '.dsxe-form input,.dsxe-form select,.dsxe-form button{transition:border-color 120ms ease,box-shadow 120ms ease}',
        '.dsxe-form input:hover:not(:disabled),.dsxe-form select:hover:not(:disabled),',
        '.dsxe-form button:hover:not(:disabled){border-color:var(--dsw-alias-border-l4)!important}',
        '.dsxe-form input:focus,.dsxe-form select:focus,.dsxe-form button:focus{outline:none;',
        'border-color:var(--dsw-alias-state-business-primary)!important;',
        'box-shadow:0 0 0 3px rgba(76,141,255,.18)!important}',
        '.dsxe-form input:disabled,.dsxe-form select:disabled,.dsxe-form button:disabled{opacity:.55}',
        'tr.dsxe-row>td{transition:background-color 90ms ease}',
        // Hover must overlay a cell, never replace its background: a replaced
        // colour drops the opaque paint of the sticky frozen-column cells and the
        // scrolled content shows through them on mouse-over. Painting the tint as
        // an image keeps the inline background-color underneath, so every sticky
        // cell stays opaque no matter how it is hovered.
        'tr.dsxe-row:not(.dsxe-sel):hover>td:not(.dsxe-state){background-image:linear-gradient(var(--dsw-alias-interactive-bg-hover),var(--dsw-alias-interactive-bg-hover))!important}',
      ].join('')
      const head = document.head
      if (head !== null && head !== undefined) head.appendChild(node)
    }

    const fieldBtnStyle = {
      border: `1px solid ${token.borderStrong}`,
      background: token.fieldBg,
      color: token.label,
      borderRadius: 8,
      fontSize: 12,
      fontFamily: 'inherit',
      cursor: 'pointer',
    }

    const fieldStyle = {
      height: 32,
      minWidth: 0,
      padding: '0 10px',
      borderRadius: 8,
      border: `1px solid ${token.borderStrong}`,
      background: token.fieldBg,
      color: token.label,
      fontSize: 13,
      fontFamily: 'inherit',
      outline: 'none',
      boxSizing: 'border-box',
    }

    const rowStyle = { display: 'flex', gap: 10, alignItems: 'center' }

    const smallButtonStyle = {
      height: 26,
      padding: '0 10px',
      borderRadius: 6,
      cursor: 'pointer',
      border: `1px solid ${token.borderStrong}`,
      background: 'transparent',
      color: token.label,
      fontSize: 12,
      fontFamily: 'inherit',
    }

    /** Re-render on a language switch so bound labels follow the UI. */
    function useLocaleRevision(ctx) {
      const subscribe = React.useCallback(listener => {
        const service = ctx?.locale
        if (typeof service?.subscribe !== 'function') return () => {}
        const off = service.subscribe(listener)
        return typeof off === 'function' ? off : () => {}
      }, [ctx])
      const getSnapshot = React.useCallback(() => {
        const snapshot = ctx?.locale?.getSnapshot?.()
        return typeof snapshot?.revision === 'number' ? snapshot.revision : 0
      }, [ctx])
      if (typeof React.useSyncExternalStore !== 'function') return 0
      return React.useSyncExternalStore(subscribe, getSnapshot, () => 0)
    }

    // ── Column model ──────────────────────────────────────────────────────

    const COLUMN_STORAGE = 'dsh-data-export.columns.v2'
    const WIDTH_STORAGE = 'dsh-data-export.widths.v1'
    const WIDTH_LAYOUT_KEY = 'dsh-data-export.widths.layout'
    const FOLD_KEY = 'dsh-data-export.fold.v1'
    const DIALOG_SIZE_KEY = 'dsh-data-export.dialogsize.v1'

    // The dialog title bar toggles the query form, so the fold state lives in a
    // shared store instead of inside the form component.
    const formFold = {
      value: loadStored(FOLD_KEY, false) === true,
      listeners: new Set(),
      emit() {
        for (const listener of Array.from(this.listeners)) {
          try { listener() } catch { /* a broken listener must not break the store */ }
        }
      },
      set(next) {
        this.value = next === true
        saveStored(FOLD_KEY, this.value)
        this.emit()
      },
      subscribe(listener) {
        formFold.listeners.add(listener)
        return () => { formFold.listeners.delete(listener) }
      },
      snapshot() { return formFold.value },
    }
    const useFormFold = () => (typeof React.useSyncExternalStore !== 'function'
      ? formFold.value
      : React.useSyncExternalStore(formFold.subscribe, formFold.snapshot, () => formFold.value))

    // ── Palette (header + selected row colours) ───────────────────────────
    const PALETTE_KEY = 'dsh-data-export.palette.v1'
    // Every preset pairs a header tint with a selected-row tint, so one click
    // sets a balanced combination instead of two unrelated picks. Each pair has
    // a light and a dark variant: a light fill glares on a dark theme, and a
    // dark fill disappears on a light one.
    const PALETTE_PAIRS = [
      { key: 'blue', light: ['#dbeafe', '#fef9c3'], dark: ['#1e3a8a', '#3f3208'] },
      { key: 'indigo', light: ['#e0e7ff', '#ffedd5'], dark: ['#312e81', '#43230a'] },
      { key: 'violet', light: ['#ede9fe', '#fce7f3'], dark: ['#3b0764', '#43102e'] },
      { key: 'cyan', light: ['#cffafe', '#fed7aa'], dark: ['#164e63', '#43270f'] },
      { key: 'teal', light: ['#ccfbf1', '#fee2e2'], dark: ['#134e4a', '#431313'] },
      { key: 'green', light: ['#dcfce7', '#fef3c7'], dark: ['#14532d', '#3f3208'] },
      { key: 'slate', light: ['#f1f5f9', '#fbcfe8'], dark: ['#334155', '#3f0f2c'] },
      { key: 'stone', light: ['#e2e8f0', '#fecaca'], dark: ['#1e293b', '#3f1414'] },
    ]
    const pairColours = (pair, dark) => (dark === true ? pair.dark : pair.light)
    const headPresets = dark => PALETTE_PAIRS.map(pair => pairColours(pair, dark)[0])
    const selectPresets = dark => PALETTE_PAIRS.map(pair => pairColours(pair, dark)[1])
    const hexColour = value => (typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value) ? value.toLowerCase() : '')
    const normalisePalette = value => ({
      head: hexColour(value?.head),
      select: hexColour(value?.select),
      stateActiveBg: hexColour(value?.stateActiveBg),
      stateActiveFg: hexColour(value?.stateActiveFg),
      stateArchiveBg: hexColour(value?.stateArchiveBg),
      stateArchiveFg: hexColour(value?.stateArchiveFg),
    })
    /** Dark text on a light fill, white text on a dark one. */
    const readableOn = hex => {
      if (hexColour(hex) === '') return undefined
      const channels = [1, 3, 5].map(index => parseInt(hex.slice(index, index + 2), 16))
      const luminance = (channels[0] * 299 + channels[1] * 587 + channels[2] * 114) / 1000
      return luminance > 150 ? '#111827' : '#ffffff'
    }
    const paletteStore = {
      value: normalisePalette(loadStored(PALETTE_KEY, null)),
      listeners: new Set(),
      emit() {
        for (const listener of Array.from(this.listeners)) {
          try { listener() } catch { /* a broken listener must not break the store */ }
        }
      },
      set(next) {
        this.value = normalisePalette(next)
        saveStored(PALETTE_KEY, this.value)
        this.emit()
      },
      subscribe(listener) {
        paletteStore.listeners.add(listener)
        return () => { paletteStore.listeners.delete(listener) }
      },
      snapshot() { return paletteStore.value },
    }
    const usePalette = () => (typeof React.useSyncExternalStore !== 'function'
      ? paletteStore.value
      : React.useSyncExternalStore(paletteStore.subscribe, paletteStore.snapshot, () => paletteStore.value))

    const PaletteDialog = ({ value, onChange, onClose, t }) => {
      const dark = themeIsDark()
      // Merge into the live store so two quick edits in the same render never
      // overwrite each other with a stale snapshot.
      const patch = changes => onChange({ ...paletteStore.value, ...changes })
      const swatch = (name, key, presets) => React.createElement('div', {
        key: name, style: { display: 'flex', flexDirection: 'column', gap: 6 },
      }, [
        React.createElement('span', { key: 'label', style: { ...FORM_LABEL } }, t(name)),
        React.createElement('div', { key: 'row', style: { display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' } }, [
          ...presets.map(hex => React.createElement('button', {
            key: hex,
            type: 'button',
            title: hex,
            'aria-label': hex,
            'aria-pressed': value[key] === hex,
            onClick: () => patch({ [key]: hex }),
            style: {
              width: 28, height: 28, borderRadius: 7, cursor: 'pointer', padding: 0,
              background: hex,
              border: value[key] === hex ? `2px solid ${token.primary}` : `1px solid ${token.border}`,
            },
          })),
          React.createElement('label', {
            key: 'custom',
            style: { display: 'flex', alignItems: 'center', gap: 4, fontSize: 12, color: token.secondary, cursor: 'pointer' },
          }, [
            t('paletteCustom'),
            React.createElement('input', {
              key: 'colour', type: 'color', value: value[key] === '' ? presets[0] : value[key],
              onChange: event => patch({ [key]: event.currentTarget.value }),
              style: { width: 30, height: 28, padding: 0, border: `1px solid ${token.border}`, borderRadius: 7, background: 'transparent', cursor: 'pointer' },
            }),
          ]),
          React.createElement('button', {
            key: 'reset', type: 'button', onClick: () => patch({ [key]: '' }),
            style: { ...fieldBtnStyle, padding: '4px 10px' },
          }, t('paletteDefault')),
        ]),
      ])
      const colourInput = (key, fallback) => React.createElement('input', {
        key: `${key}-input`, type: 'color', value: value[key] === '' ? fallback : value[key],
        onChange: event => patch({ [key]: event.currentTarget.value }),
        style: { width: 30, height: 26, padding: 0, border: `1px solid ${token.border}`, borderRadius: 7, background: 'transparent', cursor: 'pointer' },
      })
      const statusRow = (name, bgKey, fgKey) => React.createElement('div', {
        key: name, style: { display: 'flex', alignItems: 'center', gap: 12, flexWrap: 'wrap' },
      }, [
        React.createElement('span', { key: 'label', style: { ...FORM_LABEL, minWidth: 28 } }, t(name)),
        React.createElement('span', { key: 'bg', style: { display: 'flex', alignItems: 'center', gap: 6, fontSize: 12, color: token.secondary } },
          [t('paletteBg'), colourInput(bgKey, dark ? '#3f3f46' : '#f4f4f5')]),
        React.createElement('span', { key: 'fg', style: { display: 'flex', alignItems: 'center', gap: 6, fontSize: 12, color: token.secondary } },
          [t('paletteFg'), colourInput(fgKey, dark ? '#86efac' : '#18794e')]),
        React.createElement('button', {
          key: 'reset', type: 'button',
          onClick: () => patch({ [bgKey]: '', [fgKey]: '' }),
          style: { ...fieldBtnStyle, padding: '3px 9px' },
        }, t('paletteDefault')),
      ])
      return React.createElement('div', {
        key: 'palette',
        style: {
          position: 'fixed', inset: 0, zIndex: 2147483100, background: 'rgba(0, 0, 0, 0.35)',
          display: 'flex', alignItems: 'center', justifyContent: 'center',
        },
        onClick: onClose,
      }, React.createElement('div', {
        onClick: event => event.stopPropagation(),
        style: {
          width: 540, maxWidth: '92vw', background: token.cardBg, color: token.label,
          border: `1px solid ${token.borderStrong}`, borderRadius: 14, padding: 18, display: 'flex',
          flexDirection: 'column', gap: 12, boxShadow: '0 24px 64px rgba(0, 0, 0, 0.28)',
        },
      }, [
        React.createElement('div', { key: 'head', style: { display: 'flex', alignItems: 'center', justifyContent: 'space-between' } }, [
          React.createElement('span', { key: 'title', style: { fontSize: 14, fontWeight: 600 } }, t('paletteTitle')),
          React.createElement('button', {
            key: 'close', type: 'button', onClick: onClose,
            style: { border: 'none', background: 'transparent', cursor: 'pointer', color: token.secondary, fontSize: 18 },
            'aria-label': t('paletteClose'), title: t('paletteClose'),
          }, '\u00d7'),
        ]),
        React.createElement('span', { key: 'hint', style: { fontSize: 12, color: token.tertiary } }, t('paletteHint')),
        React.createElement('div', { key: 'pairs', style: { display: 'flex', flexDirection: 'column', gap: 6 } }, [
          React.createElement('span', { key: 'label', style: { ...FORM_LABEL } }, t('palettePair')),
          React.createElement('div', { key: 'row', style: { display: 'flex', gap: 6, flexWrap: 'wrap' } },
            PALETTE_PAIRS.map(pair => {
              const [head, select] = pairColours(pair, dark)
              const active = value.head === head && value.select === select
              return React.createElement('button', {
                key: pair.key,
                type: 'button',
                title: `${head} / ${select}`,
                'aria-label': `${head} ${select}`,
                'aria-pressed': active,
                onClick: () => onChange({ head, select }),
                style: {
                  display: 'flex', width: 52, height: 26, padding: 0, borderRadius: 7, overflow: 'hidden',
                  cursor: 'pointer',
                  border: active ? `2px solid ${token.primary}` : `1px solid ${token.border}`,
                },
              }, [
                React.createElement('span', { key: 'h', style: { flex: '1 1 50%', background: head } }),
                React.createElement('span', { key: 's', style: { flex: '1 1 50%', background: select } }),
              ])
            })),
        ]),
        swatch('paletteHead', 'head', headPresets(dark)),
        swatch('paletteSelect', 'select', selectPresets(dark)),
        React.createElement('div', { key: 'stateSection', style: { display: 'flex', flexDirection: 'column', gap: 6 } }, [
          React.createElement('span', { key: 'label', style: { ...FORM_LABEL } }, t('paletteState')),
          statusRow('paletteActive', 'stateActiveBg', 'stateActiveFg'),
          statusRow('paletteArchivedState', 'stateArchiveBg', 'stateArchiveFg'),
        ]),
        React.createElement('div', { key: 'foot', style: { display: 'flex', justifyContent: 'flex-end', gap: 8 } }, [
          React.createElement('button', {
            key: 'reset', type: 'button',
            onClick: () => onChange({ head: '', select: '', stateActiveBg: '', stateActiveFg: '', stateArchiveBg: '', stateArchiveFg: '' }),
            style: { ...fieldBtnStyle, padding: '6px 12px' },
          }, t('paletteReset')),
          React.createElement('button', {
            key: 'close2', type: 'button', onClick: onClose,
            style: { ...fieldBtnStyle, padding: '6px 14px', background: token.primary, color: token.primaryFg, border: 'none' },
          }, t('paletteClose')),
        ]),
      ]))
    }

    /** Ordered, user-toggleable columns. `pick` and the expander stay fixed. */
    // Token columns share the same compact formatting in the table, the footer and the summary line.
    const TOKEN_FIELD = { input: 'input', cacheRead: 'cacheRead', cacheWrite: 'cacheWrite', output: 'output', total: 'totalTokens' }
    const TOKEN_KEYS = Object.keys(TOKEN_FIELD)

    const COLUMNS = [
      { key: 'index', label: 'colIndex', width: 58, align: 'right', pinned: true },
      { key: 'state', label: 'colState', width: 58, sortKey: 'archived' },
      { key: 'workspace', label: 'colWorkspace', width: 150, sortKey: 'workspace' },
      { key: 'start', label: 'colStart', width: 134, sortKey: 'firstDate' },
      { key: 'end', label: 'colEnd', width: 134, sortKey: 'lastDate' },
      { key: 'title', label: 'colTitle', width: 300, sortKey: 'title' },
      { key: 'turns', label: 'colTurns', width: 72, align: 'right', sortKey: 'turns' },
      { key: 'duration', label: 'colDuration', width: 86, align: 'right', sortKey: 'durationMs' },
      { key: 'calls', label: 'colCalls', width: 88, align: 'right', sortKey: 'calls' },
      { key: 'input', label: 'colInput', width: 108, align: 'right', sortKey: 'input' },
      { key: 'cacheRead', label: 'colCacheRead', width: 108, align: 'right', sortKey: 'cacheRead' },
      { key: 'cacheHit', label: 'colCacheHit', width: 104, align: 'right', sortKey: 'cacheHit' },
      { key: 'cacheWrite', label: 'colCacheWrite', width: 108, align: 'right', defaultHidden: true, sortKey: 'cacheWrite' },
      { key: 'output', label: 'colOutput', width: 108, align: 'right', sortKey: 'output' },
      { key: 'total', label: 'colTotal', width: 116, align: 'right', sortKey: 'totalTokens' },
      { key: 'costCny', label: 'colCostCny', width: 104, align: 'right', sortKey: 'costCny' },
      { key: 'costUsd', label: 'colCostUsd', width: 104, align: 'right', sortKey: 'cost' },
      { key: 'id', label: 'colId', width: 210, sortKey: 'id' },
    ]

    const columnByKey = new Map(COLUMNS.map(column => [column.key, column]))
    const PINNED_KEYS = COLUMNS.filter(column => column.pinned === true).map(column => column.key)

    // Detail rows use their own field names, so map the session column's sort
    // key onto the matching turn field.
    const TURN_SORT_FIELDS = {
      firstDate: 'startMs', lastDate: 'endMs', durationMs: 'durationMs',
      title: 'prompt', turns: 'turn', calls: 'calls', input: 'input',
      cacheRead: 'cacheRead', cacheWrite: 'cacheWrite', output: 'output',
      totalTokens: 'totalTokens', costCny: 'costCny', cost: 'cost',
    }

    const turnAnchor = turn => turn.startMs || turn.calls?.[0]?.atMs || 0
    // Details always read in question order; only the optional "sort details
    // with the table" switch reorders them by the clicked column.
    const chronological = turns => turns.slice().sort((left, right) => turnAnchor(left) - turnAnchor(right) || left.turn - right.turn)
    const sortTurnsBy = (state, turns) => {
      if (state.sortTurns !== true || state.sortKey === '') return chronological(turns)
      const sign = state.sortDir === 'desc' ? -1 : 1
      if (state.sortKey === 'cacheHit') {
        return turns.slice().sort((left, right) => ((cacheHitRate(left) ?? -1) - (cacheHitRate(right) ?? -1)) * sign)
      }
      const field = TURN_SORT_FIELDS[state.sortKey]
      if (field === undefined) return turns
      return turns.slice().sort((left, right) => {
        const a = left[field]
        const b = right[field]
        if (typeof a === 'number' && typeof b === 'number') return (a - b) * sign
        return String(a ?? '').localeCompare(String(b ?? ''), 'zh-CN') * sign
      })
    }

    const DEFAULT_FREEZE = 'title'

    const defaultColumnState = () => ({
      order: COLUMNS.map(column => column.key),
      hidden: COLUMNS.filter(column => column.defaultHidden === true).map(column => column.key),
      freezeUntil: DEFAULT_FREEZE,
      sortKey: '',
      sortDir: 'asc',
      sortTurns: false,
      layout: 4,
    })

    const normaliseColumnState = value => {
      const base = defaultColumnState()
      if (value === null || typeof value !== 'object') return base
      const storedKeys = Array.isArray(value.order) ? value.order.filter(key => columnByKey.has(key)) : []
      let stored = storedKeys
      if (value.layout !== 3 && value.layout !== 4) {
        // v2 columns had no state column and kept workspace after the title;
        // move both behind the row number once, then respect later reorders.
        stored = storedKeys.filter(key => key !== 'state' && key !== 'workspace')
        const at = stored.indexOf('index')
        stored.splice(at + 1, 0, 'state', 'workspace')
      }
      if (value.layout !== 4) {
        // 0.11.33 introduced the cache hit rate right after cache read.
        stored = stored.filter(key => key !== 'cacheHit')
        const at = stored.indexOf('cacheRead')
        stored.splice(at >= 0 ? at + 1 : stored.length, 0, 'cacheHit')
      }
      const order = [...PINNED_KEYS, ...stored.filter(key => !PINNED_KEYS.includes(key))]
      for (const key of base.order) if (!order.includes(key)) order.push(key)
      const hidden = Array.isArray(value.hidden)
        ? value.hidden.filter(key => columnByKey.has(key) && !PINNED_KEYS.includes(key))
        : base.hidden
      // '' means "no frozen column"; any other value must still be a real column.
      const storedFreeze = value.freezeUntil
      const freezeUntil = storedFreeze === ''
        ? ''
        : typeof storedFreeze === 'string'
          && order.includes(storedFreeze)
          && !PINNED_KEYS.includes(storedFreeze)
          ? storedFreeze
          : base.freezeUntil
      const sortKey = typeof value.sortKey === 'string'
        && COLUMNS.some(column => column.sortKey === value.sortKey)
        ? value.sortKey
        : ''
      const sortDir = value.sortDir === 'desc' ? 'desc' : 'asc'
      // One-time migration: older builds could persist "sort details with the
      // table" switched on, which made the detail list follow whatever column
      // was clicked (often the prompt text) instead of question order.
      const sortTurns = value.v === 3 && value.sortTurns === true
      return { order, hidden, freezeUntil, sortKey, sortDir, sortTurns, layout: 4 }
    }

    function useColumnState() {
      const [state, setState] = React.useState(() => normaliseColumnState(loadStored(COLUMN_STORAGE, null)))
      React.useEffect(() => {
        saveStored(COLUMN_STORAGE, { ...state, v: 3 })
      }, [state])
      return [state, setState]
    }

    function useColumnWidths() {
      const [widths, setWidths] = React.useState(() => {
        const stored = loadStored(WIDTH_STORAGE, {})
        const merged = {}
        for (const column of COLUMNS) {
          const value = stored?.[column.key]
          merged[column.key] = typeof value === 'number' && value >= 56 ? value : column.width
        }
        // 0.11.32 narrowed the state column; drop the previous default width once
        // without touching any other customised width.
        if (loadStored(WIDTH_LAYOUT_KEY, 0) < 1) {
          if (stored?.state === 72) merged.state = 58
          saveStored(WIDTH_LAYOUT_KEY, 1)
        }
        return merged
      })
      React.useEffect(() => {
        saveStored(WIDTH_STORAGE, widths)
      }, [widths])
      return [widths, setWidths]
    }

    const PICK_WIDTH = 36
    const ROW_HEIGHT = 30
    const HEAD_HEIGHT = 32
    const FOOT_HEIGHT = 30
    const SELECTED_BG = 'rgba(64, 128, 255, 0.12)'
    // Sticky cells need an opaque layer, so the selection tint is painted over the card.
    const SELECTED_TINT = 'rgba(64, 128, 255, 0.14)'
    // Header fills with the same brand colour as the export button.
    const HEAD_OVERLAY_SORTED = 'rgba(0, 0, 0, 0.14)'

    const COLUMN_CELL = {
      padding: '4px 8px',
      borderBottom: `1px solid ${token.border}`,
      borderRight: `1px solid ${token.border}`,
      whiteSpace: 'nowrap',
      fontSize: 12,
      fontFamily: 'inherit',
      color: token.label,
      height: ROW_HEIGHT,
      boxSizing: 'border-box',
      overflow: 'hidden',
      textOverflow: 'ellipsis',
    }

    const COLUMN_HEAD = {
      ...COLUMN_CELL,
      position: 'sticky',
      top: 0,
      zIndex: 3,
      height: HEAD_HEIGHT,
      background: token.primary,
      borderBottom: '1px solid rgba(0, 0, 0, 0.12)',
      color: token.primaryFg,
      fontWeight: 600,
      fontSize: 11,
      userSelect: 'none',
    }

    const numericCell = { ...COLUMN_CELL, textAlign: 'right', fontVariantNumeric: 'tabular-nums' }

    /** `2026-11-25 14:03:11` for a timestamp, or '' when unknown. */
    const stampText = ms => {
      const date = dateOfMs(ms)
      if (date === '') return ''
      const time = timeOfMs(ms)
      return time === '' ? date : `${date} ${time}`
    }

    // ── Calendar date field ───────────────────────────────────────────────

    const parseIsoDate = value => {
      const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(value ?? ''))
      if (match === null) return null
      return { year: Number(match[1]), month: Number(match[2]), day: Number(match[3]) }
    }

    const isoDate = (year, month, day) =>
      `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`

    /** UTC ms bounds of an ISO date; `null` when the field is empty. */
    const isoToMs = (value, endOfDay) => {
      if (typeof value !== 'string' || value === '') return null
      const parts = parseIsoDate(value)
      if (parts === null) return null
      // Compare against Asia/Shanghai days, the same boundary the server uses.
      return Date.UTC(parts.year, parts.month - 1, parts.day) - 8 * 3600 * 1000 + (endOfDay === true ? 86399999 : 0)
    }

    const daysInMonth = (year, month) => new Date(Date.UTC(year, month, 0)).getUTCDate()

    /** Monday-first offset of the 1st of a month. */
    const monthOffset = (year, month) => (new Date(Date.UTC(year, month - 1, 1)).getUTCDay() + 6) % 7

    const CALENDAR_ICON = '<svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">'
      + '<rect x="2.5" y="3.5" width="11" height="10" rx="2" stroke="currentColor" stroke-width="1.2"/>'
      + '<path d="M2.75 6.75h10.5M5.75 2.25v2.5m4.5-2.5v2.5" stroke="currentColor" stroke-width="1.2" stroke-linecap="round"/>'
      + '</svg>'

    /** Two bounds sharing one calendar: the start segment picks a start (and an
     *  end on the second click), the end segment picks only an end. */
    // Only one date popover is open at a time: opening the other range
    // closes whatever popover was left open.
    const rangeClosers = new Set()

    function DateRangeField({ from, to, width, t, onChange }) {
      const [open, setOpen] = React.useState('')
      const today = parseIsoDate(dateOfMs(Date.now())) ?? { year: 2024, month: 1, day: 1 }
      const seed = parseIsoDate(from) ?? parseIsoDate(to) ?? today
      const [cursor, setCursor] = React.useState({ year: seed.year, month: seed.month })
      const root = React.useRef(null)
      const closeSelf = React.useCallback(() => setOpen(''), [])

      React.useEffect(() => {
        rangeClosers.add(closeSelf)
        return () => { rangeClosers.delete(closeSelf) }
      }, [closeSelf])

      React.useEffect(() => {
        if (open === '') return undefined
        const onDown = event => {
          const target = event.target
          const node = root.current
          if (node !== null && typeof node.contains === 'function' && node.contains(target)) return
          if (typeof target?.closest === 'function' && target.closest('[data-dsxe-daterange]') !== null) return
          setOpen('')
        }
        document.addEventListener('mousedown', onDown, true)
        return () => document.removeEventListener('mousedown', onDown, true)
      }, [open])

      const openAt = mode => {
        const base = parseIsoDate(mode === 'start' ? from : to) ?? parseIsoDate(from) ?? today
        for (const close of rangeClosers) {
          if (close !== closeSelf) close()
        }
        setCursor({ year: base.year, month: base.month })
        setOpen(mode)
      }

      const shiftMonth = delta => {
        let month = cursor.month + delta
        let year = cursor.year
        if (month < 1) { month = 12; year -= 1 }
        if (month > 12) { month = 1; year += 1 }
        setCursor({ year, month })
      }

      // The bounds are mutually exclusive: each half may be edited on its own
      // (editing one never clears the other), but a start later than the end
      // or an end earlier than the start is rejected.
      const blockedFor = (mode, iso) => {
        if (mode === 'end') return from !== '' && iso < from
        return to !== '' && iso > to
      }
      const pick = iso => {
        if (blockedFor(open, iso)) return
        if (open === 'end') {
          onChange(from, iso)
          setOpen('')
          return
        }
        onChange(iso, to)
        setOpen('')
      }

      const cells = []
      const offset = monthOffset(cursor.year, cursor.month)
      const total = daysInMonth(cursor.year, cursor.month)
      for (let blank = 0; blank < offset; blank += 1) cells.push({ key: `blank${blank}`, blank: true })
      for (let day = 1; day <= total; day += 1) {
        const iso = isoDate(cursor.year, cursor.month, day)
        const lo = from !== '' && to !== '' ? from : ''
        const hi = from !== '' && to !== '' ? to : ''
        cells.push({
          key: iso,
          day,
          iso,
          edge: iso === from || iso === to,
          middle: lo !== '' && hi !== '' && iso > lo && iso < hi,
          // Days that would cross the other bound are disabled.
          blocked: blockedFor(open, iso),
        })
      }

      const segment = (mode, value) => {
        const isEmpty = value === ''
        return React.createElement('div', {
          key: mode,
          role: 'button',
          tabIndex: 0,
          'aria-label': isEmpty ? t('datePlaceholder') : value,
          onClick: () => openAt(mode),
          onKeyDown: event => {
            if (event.key === 'Enter' || event.key === ' ') { event.preventDefault(); openAt(mode) }
          },
          style: {
            flex: '1 1 0', minWidth: 0, display: 'flex', alignItems: 'center', gap: 4,
            padding: '0 8px', height: '100%', cursor: 'pointer',
          },
        }, [
          React.createElement('span', {
            key: 'v',
            style: {
              flex: '1 1 auto', minWidth: 0, overflow: 'hidden', textOverflow: 'ellipsis',
              whiteSpace: 'nowrap', fontVariantNumeric: 'tabular-nums',
              color: isEmpty ? token.tertiary : token.label,
            },
          }, isEmpty ? t('datePlaceholder') : value),
          isEmpty
            ? null
            : React.createElement('span', {
                key: 'x',
                role: 'button',
                title: t('dateClear'),
                'aria-label': t('dateClear'),
                onMouseDown: event => event.stopPropagation(),
                onClick: event => {
                  event.stopPropagation()
                  if (mode === 'start') onChange('', to)
                  else onChange(from, '')
                  setOpen('')
                },
                style: {
                  display: 'inline-flex', alignItems: 'center', justifyContent: 'center',
                  width: 16, height: 16, borderRadius: 999, color: token.tertiary,
                  fontSize: 13, lineHeight: 1, cursor: 'pointer', flex: '0 0 auto',
                },
              }, '\u00d7'),
        ])
      }

      const pop = React.createElement('div', {
        key: 'pop',
        style: {
          position: 'absolute', top: 36, left: 0, zIndex: 60, width: 256,
          padding: 8, borderRadius: 10, border: `1px solid ${token.border}`,
          background: token.cardBg, boxShadow: '0 14px 32px rgba(0, 0, 0, 0.24)',
        },
      }, [
        React.createElement('div', {
          key: 'bar',
          style: { display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 6 },
        }, [
          React.createElement('button', {
            key: 'prev-year', type: 'button', onClick: () => shiftMonth(-12),
            title: t('datePrevYear'),
            style: { ...smallButtonStyle, border: 'none', width: 22, padding: 0 },
          }, '«'),
          React.createElement('button', {
            key: 'prev', type: 'button', onClick: () => shiftMonth(-1),
            style: { ...smallButtonStyle, border: 'none', width: 22, padding: 0 },
          }, '‹'),
          React.createElement('select', {
            key: 'year',
            value: cursor.year,
            'aria-label': t('dateYear'),
            title: t('dateYear'),
            onChange: event => {
              const year = Number(event.target.value)
              if (Number.isFinite(year)) setCursor(current => ({ ...current, year }))
            },
            style: { ...smallButtonStyle, border: 'none', width: 62, fontSize: 12, fontWeight: 600, padding: '0 2px' },
          }, Array.from({ length: 41 }, (_, index) => today.year - 20 + index).map(year => (
            React.createElement('option', { key: year, value: year }, String(year))))),
          React.createElement('select', {
            key: 'month',
            value: cursor.month,
            'aria-label': t('dateMonth'),
            title: t('dateMonth'),
            onChange: event => {
              const month = Number(event.target.value)
              if (Number.isFinite(month)) setCursor(current => ({ ...current, month }))
            },
            style: { ...smallButtonStyle, border: 'none', width: 52, fontSize: 12, fontWeight: 600, padding: '0 2px' },
          }, Array.from({ length: 12 }, (_, index) => index + 1).map(month => (
            React.createElement('option', { key: month, value: month }, String(month))))),
          React.createElement('button', {
            key: 'next', type: 'button', onClick: () => shiftMonth(1),
            style: { ...smallButtonStyle, border: 'none', width: 22, padding: 0 },
          }, '›'),
          React.createElement('button', {
            key: 'next-year', type: 'button', onClick: () => shiftMonth(12),
            title: t('dateNextYear'),
            style: { ...smallButtonStyle, border: 'none', width: 22, padding: 0 },
          }, '»'),
        ]),
        React.createElement('div', {
          key: 'week',
          style: { display: 'grid', gridTemplateColumns: 'repeat(7, 1fr)', gap: 2, marginBottom: 2 },
        }, '一 二 三 四 五 六 日'.split(' ').map(label => React.createElement('span', {
          key: label,
          style: { textAlign: 'center', fontSize: 10, color: token.tertiary },
        }, label))),
        React.createElement('div', {
          key: 'grid',
          style: { display: 'grid', gridTemplateColumns: 'repeat(7, 1fr)', gap: 2 },
        }, cells.map(cell => (cell.blank === true
          ? React.createElement('span', { key: cell.key })
          : React.createElement('button', {
              key: cell.key,
              type: 'button',
              disabled: cell.blocked === true,
              onMouseDown: event => event.preventDefault(),
              onClick: () => pick(cell.iso),
              style: {
                height: 26, padding: 0, borderRadius: 6, border: 'none',
                fontFamily: 'inherit', fontSize: 12,
                cursor: cell.blocked === true ? 'default' : 'pointer',
                opacity: cell.blocked === true ? 0.3 : 1,
                background: cell.edge === true ? token.primary : (cell.middle === true ? 'rgba(76, 141, 255, 0.16)' : 'transparent'),
                color: cell.edge === true ? token.primaryFg : token.label,
              },
            }, String(cell.day))))),
        React.createElement('div', {
          key: 'foot',
          style: { display: 'flex', justifyContent: 'space-between', marginTop: 6 },
        }, [
          React.createElement('button', {
            key: 'clear', type: 'button',
            onMouseDown: event => event.preventDefault(),
            onClick: () => { onChange('', ''); setOpen('') },
            style: { ...smallButtonStyle, border: 'none', fontSize: 11, padding: '2px 6px' },
          }, t('dateClear')),
          React.createElement('button', {
            key: 'today', type: 'button',
            onMouseDown: event => event.preventDefault(),
            onClick: () => { const iso = dateOfMs(Date.now()); onChange(iso, iso); setOpen('') },
            style: { ...smallButtonStyle, border: 'none', fontSize: 11, padding: '2px 6px' },
          }, t('dateToday')),
        ]),
      ])

      return React.createElement('div', {
        ref: root,
        'data-dsxe-daterange': '',
        style: { position: 'relative', flex: `0 0 ${width ?? 316}px`, width: width ?? 316 },
      }, [
        React.createElement('div', {
          key: 'field',
          style: {
            ...fieldStyle, width: '100%', height: 32, padding: 0, display: 'flex',
            alignItems: 'center', gap: 0, boxSizing: 'border-box',
          },
        }, [
          segment('start', from),
          React.createElement('span', {
            key: 'sep',
            style: { fontSize: 12, color: token.tertiary, flex: '0 0 auto', padding: '0 2px' },
          }, '–'),
          segment('end', to),
          React.createElement('span', {
            key: 'icon',
            style: { display: 'inline-flex', alignItems: 'center', color: token.tertiary, paddingRight: 8, flex: '0 0 auto' },
            dangerouslySetInnerHTML: { __html: CALENDAR_ICON },
          }),
        ]),
        open === '' ? null : pop,
      ])
    }

    // ── Chart dialog ──────────────────────────────────────────────────────

    const CHART_ORDER_KEY = 'dsh-data-export.charts.v1'
    const CHART_LABEL_KEY = 'dsh-data-export.chartlabels.v1'
    const CHART_SIZE_KEY = 'dsh-data-export.chartsize.v1'
    const CHART_SYNC_KEY = 'dsh-data-export.chartsync.v1'
    const CHART_SORT_KEY = 'dsh-data-export.chartsort.v1'
    const CHART_ORDINAL_KEY = 'dsh-data-export.chartordinal.v1'
    const CHART_CARDS_KEY = 'dsh-data-export.cards.v1'
    const CHART_METRICS_KEY = 'dsh-data-export.metrickeys.v1'
    const CHART_COLUMNS_KEY = 'dsh-data-export.metriccolumns.v1'
    const CHART_ROWS_KEY = 'dsh-data-export.chartrows.v1'
    const CHART_ROW_OPTIONS = [10, 20, 30, 40, 50]
    const DEFAULT_CHARTS = ['calls', 'input', 'output', 'total', 'duration', 'cost']
    const CARD_ORDER = ['turns', 'calls', 'input', 'output', 'cacheRead', 'total', 'duration', 'cost']

    // ── window dragging ──────────────────────────────────────────
    // Both dialogs open centred; the title bar lets the user move them away
    // from whatever is underneath. Drags that start on a button or a field
    // keep their normal behaviour.
    const DRAG_IGNORE = 'button, input, select, textarea, a'
    function useWindowDrag() {
      const [offset, setOffset] = React.useState({ x: 0, y: 0 })
      const offsetRef = React.useRef(offset)
      offsetRef.current = offset
      const beginMove = React.useCallback(event => {
        if (typeof event.button === 'number' && event.button !== 0) return
        const target = event.target
        if (target !== null && typeof target === 'object' && typeof target.closest === 'function' && target.closest(DRAG_IGNORE) !== null) return
        if (typeof document === 'undefined') return
        event.preventDefault()
        const startX = event.clientX - offsetRef.current.x
        const startY = event.clientY - offsetRef.current.y
        const viewW = typeof window !== 'undefined' && Number.isFinite(window.innerWidth) ? window.innerWidth : 1440
        const viewH = typeof window !== 'undefined' && Number.isFinite(window.innerHeight) ? window.innerHeight : 900
        const maxX = Math.max(0, viewW / 2 - 160)
        const maxY = Math.max(0, viewH / 2 - 100)
        const move = moveEvent => {
          setOffset({
            x: Math.max(-maxX, Math.min(maxX, moveEvent.clientX - startX)),
            y: Math.max(-maxY, Math.min(maxY, moveEvent.clientY - startY)),
          })
        }
        const up = () => {
          document.removeEventListener('mousemove', move)
          document.removeEventListener('mouseup', up)
        }
        document.addEventListener('mousemove', move)
        document.addEventListener('mouseup', up)
      }, [])
      return [offset, beginMove]
    }

    function ChartDialog({ rows, t, onClose, range, turnsByKey, mode = 'rows' }) {
      const detailMode = mode === 'details'
      const [loaded, setLoaded] = React.useState(() => (detailMode ? null : { collected: [], rate: 6.6645 }))
      const [dragKey, setDragKey] = React.useState('')
      const [configOpen, setConfigOpen] = React.useState(false)
      const configRef = React.useRef(null)
      const [cardKeys, setCardKeys] = React.useState(() => {
        const stored = loadStored(CHART_CARDS_KEY, null)
        return Array.isArray(stored)
          ? stored.filter(key => CARD_ORDER.includes(key))
          : CARD_ORDER.slice()
      })
      const [metricKeys, setMetricKeys] = React.useState(() => {
        const stored = loadStored(CHART_METRICS_KEY, null)
        return Array.isArray(stored)
          ? stored.filter(key => DEFAULT_CHARTS.includes(key))
          : DEFAULT_CHARTS.slice()
      })
      const [metricPerRow, setMetricPerRow] = React.useState(() => {
        const stored = Number(loadStored(CHART_COLUMNS_KEY, 3))
        return Number.isFinite(stored) && stored >= 1 && stored <= 4 ? Math.round(stored) : 3
      })
      const [chartRows, setChartRows] = React.useState(() => {
        const stored = Number(loadStored(CHART_ROWS_KEY, 20))
        return CHART_ROW_OPTIONS.includes(stored) ? stored : 20
      })
      React.useEffect(() => {
        saveStored(CHART_CARDS_KEY, cardKeys)
      }, [cardKeys])
      React.useEffect(() => {
        saveStored(CHART_METRICS_KEY, metricKeys)
      }, [metricKeys])
      React.useEffect(() => {
        saveStored(CHART_COLUMNS_KEY, metricPerRow)
      }, [metricPerRow])
      React.useEffect(() => {
        saveStored(CHART_ROWS_KEY, chartRows)
      }, [chartRows])
      // Close the settings popover when clicking anywhere outside it, except
      // on the gear itself (that click is the toggle).
      React.useEffect(() => {
        if (!configOpen) return undefined
        const onMouseDown = event => {
          const target = event.target
          if (!(target instanceof Node)) return
          if (configRef.current !== null && configRef.current.contains(target)) return
          if (target instanceof Element && target.closest('[data-chart-config]') !== null) return
          setConfigOpen(false)
        }
        document.addEventListener('mousedown', onMouseDown, true)
        return () => document.removeEventListener('mousedown', onMouseDown, true)
      }, [configOpen])
      const [order, setOrder] = React.useState(() => {
        const stored = loadStored(CHART_ORDER_KEY, null)
        const migrated = Array.isArray(stored) ? stored.map(key => (key === 'turns' ? 'calls' : key)) : []
        // Older saves can contain both turns and calls; keep the first of each key.
        const kept = []
        for (const key of migrated) {
          if (DEFAULT_CHARTS.includes(key) && !kept.includes(key)) kept.push(key)
        }
        return [...kept, ...DEFAULT_CHARTS.filter(key => !kept.includes(key))]
      })
      const [perTurnSort, setPerTurnSort] = React.useState({ key: '', dir: 'desc' })
      const [sortModes, setSortModes] = React.useState(() => {
        const stored = loadStored(CHART_SORT_KEY, null)
        return stored !== null && typeof stored === 'object' ? stored : {}
      })
      const cycleSort = key => setSortModes(current => {
        const mode = current[key] === 'desc' ? 'asc' : current[key] === 'asc' ? 'none' : 'desc'
        const next = { ...current }
        if (mode === 'none') delete next[key]
        else next[key] = mode
        saveStored(CHART_SORT_KEY, next)
        return next
      })
      const sortRows = (key, rows, valueOf) => {
        const mode = sortModes[key]
        if (mode !== 'desc' && mode !== 'asc') return rows
        const sorted = [...rows].sort((left, right) => valueOf(left) - valueOf(right))
        return mode === 'desc' ? sorted.reverse() : sorted
      }
      const sortButton = (key, extraStyle) => React.createElement('button', {
        key: `sort-${key}`, type: 'button', onClick: event => { event.stopPropagation(); cycleSort(key) },
        'aria-label': t('chartSort'), title: t('chartSort'),
        style: {
          ...smallButtonStyle, border: 'none', fontSize: 11, minWidth: 22, height: 20, padding: '0 4px',
          color: sortModes[key] === undefined ? token.tertiary : token.primary,
          ...extraStyle,
        },
      }, sortModes[key] === 'desc' ? '\u2193' : sortModes[key] === 'asc' ? '\u2191' : '\u21c5')
      const [maximized, setMaximized] = React.useState(false)
      const [offset, beginMove] = useWindowDrag()
      const [labels, setLabels] = React.useState(() => {
        const stored = loadStored(CHART_LABEL_KEY, null)
        return {
          metrics: typeof stored?.metrics === 'number' ? stored.metrics : 150,
          token: typeof stored?.token === 'number' ? stored.token : 180,
          metricsManual: stored?.metricsManual === true,
          tokenManual: stored?.tokenManual === true,
        }
      })
      const labelDrag = React.useRef(null)
      React.useEffect(() => {
        saveStored(CHART_LABEL_KEY, labels)
      }, [labels])
      const shellRef = React.useRef(null)
      const [size, setSize] = React.useState(() => {
        const stored = loadStored(CHART_SIZE_KEY, null)
        const width = typeof stored?.w === 'number' ? stored.w : NaN
        const height = typeof stored?.h === 'number' ? stored.h : NaN
        return Number.isFinite(width) && Number.isFinite(height) && width > 0 && height > 0
          ? { w: Math.round(width), h: Math.round(height) }
          : null
      })
      const sizeRef = React.useRef(size)
      sizeRef.current = size
      const sizeDrag = React.useRef(null)
      const [avail, setAvail] = React.useState(0)
      const beginResize = (edge, event) => {
        event.preventDefault()
        event.stopPropagation()
        const rect = typeof shellRef.current?.getBoundingClientRect === 'function' ? shellRef.current.getBoundingClientRect() : null
        const base = size ?? (rect !== null ? { w: Math.round(rect.width), h: Math.round(rect.height) } : { w: 1000, h: 700 })
        sizeDrag.current = { edge, startX: event.clientX, startY: event.clientY, w: base.w, h: base.h }
        const move = moveEvent => {
          const drag = sizeDrag.current
          if (drag === null) return
          const viewW = typeof window !== 'undefined' && Number.isFinite(window.innerWidth) ? window.innerWidth : 1920
          const viewH = typeof window !== 'undefined' && Number.isFinite(window.innerHeight) ? window.innerHeight : 1080
          const width = drag.edge === 's' ? drag.w : Math.min(viewW - 16, Math.max(760, drag.w + (moveEvent.clientX - drag.startX)))
          const height = drag.edge === 'e' ? drag.h : Math.min(viewH - 16, Math.max(420, drag.h + (moveEvent.clientY - drag.startY)))
          setSize({ w: Math.round(width), h: Math.round(height) })
        }
        const up = () => {
          sizeDrag.current = null
          document.removeEventListener('mousemove', move)
          document.removeEventListener('mouseup', up)
          if (sizeRef.current !== null) saveStored(CHART_SIZE_KEY, sizeRef.current)
        }
        document.addEventListener('mousemove', move)
        document.addEventListener('mouseup', up)
      }
      React.useEffect(() => {
        const node = shellRef.current
        if (node === null || typeof ResizeObserver === 'undefined') return undefined
        const observer = new ResizeObserver(entries => {
          const width = entries[0]?.contentRect?.width ?? 0
          if (width > 0) setAvail(Math.round(width))
        })
        observer.observe(node)
        return () => observer.disconnect()
      }, [maximized, size])
      React.useEffect(() => {
        const onKeyDown = event => {
          if (event.key === 'Escape') onClose()
        }
        document.addEventListener('keydown', onKeyDown, true)
        return () => document.removeEventListener('keydown', onKeyDown, true)
      }, [])
      const beginLabelDrag = (kind, event, min, max) => {
        event.preventDefault()
        event.stopPropagation()
        labelDrag.current = { kind, startX: event.clientX, start: labels[kind], min, max }
        setLabels(current => (current[`${kind}Manual`] === true ? current : { ...current, [`${kind}Manual`]: true }))
        const move = moveEvent => {
          const drag = labelDrag.current
          if (drag === null) return
          const next = Math.min(drag.max, Math.max(drag.min, drag.start + (moveEvent.clientX - drag.startX)))
          setLabels(current => (current[drag.kind] === next ? current : { ...current, [drag.kind]: next }))
        }
        const up = () => {
          labelDrag.current = null
          document.removeEventListener('mousemove', move)
          document.removeEventListener('mouseup', up)
        }
        document.addEventListener('mousemove', move)
        document.addEventListener('mouseup', up)
      }

      // Detail charts read per-turn data so the dialog honours the chosen date
      // range; row charts only show the main-table session rows.
      React.useEffect(() => {
        if (!detailMode) return undefined
        let cancelled = false
        const fromMs = typeof range?.from === 'string' && range.from !== '' ? dayStartMs(range.from) : -Infinity
        const toMs = typeof range?.to === 'string' && range.to !== '' ? dayEndMs(range.to) : Infinity
        const load = async () => {
          const collected = []
          let rate = 6.6645
          for (const row of rows) {
            let turns = []
            try {
              const res = await fetch(`/dsh-data-export/session?key=${encodeURIComponent(row.key)}`)
              const json = await res.json()
              if (json?.ok === true && Array.isArray(json.turns)) {
                turns = json.turns
                if (typeof json.exchangeRate === 'number') rate = json.exchangeRate
              }
            } catch {
              turns = []
            }
            collected.push({
              row,
              turns: turns.filter(turn => {
                const picked = Array.isArray(turnsByKey?.[row.key])
                  ? turnsByKey[row.key].map(Number)
                  : []
                // The date window always applies; ticked detail rows can only
                // narrow it, never bypass it.
                const at = typeof turn.startMs === 'number' ? turn.startMs : 0
                const inWindow = at >= fromMs && at <= toMs
                if (picked.length > 0) return picked.includes(Number(turn.turn)) && inWindow
                return inWindow
              }),
            })
          }
          if (!cancelled) setLoaded({ collected, rate })
        }
        void load()
        return () => { cancelled = true }
      }, [])

      const singleSource = detailMode && rows.length === 1
      const items = React.useMemo(() => {
        if (!detailMode) {
          return rows.map(row => ({
            key: row.key,
            label: row.title || row.id || row.key,
            turns: row.turns ?? 0,
            calls: row.calls ?? 0,
            input: row.input ?? 0,
            cacheRead: row.cacheRead ?? 0,
            cacheWrite: row.cacheWrite ?? 0,
            output: row.output ?? 0,
            totalTokens: row.totalTokens ?? 0,
            durationMs: row.durationMs ?? 0,
            costCny: typeof row.costCny === 'number' ? row.costCny : (row.cost ?? 0) * 6.6645,
          }))
        }
        if (loaded === null) return []
        const details = []
        for (const { row, turns } of loaded.collected) {
          for (const turn of turns) {
            details.push({
              key: `${row.key}#${turn.turn}`,
              label: turn.prompt || t('turnLabel', { n: turn.turn }),
              turns: 1,
              calls: turn.calls ?? 0,
              input: turn.input ?? 0,
              cacheRead: turn.cacheRead ?? 0,
              cacheWrite: turn.cacheWrite ?? 0,
              output: turn.output ?? 0,
              totalTokens: turn.totalTokens ?? 0,
              durationMs: turn.durationMs ?? 0,
              costCny: typeof turn.costCny === 'number' ? turn.costCny : (turn.cost ?? 0) * loaded.rate,
            })
          }
        }
        return details
      }, [loaded, detailMode, rows, t])

      const list = items
      const [ordinalFollow, setOrdinalFollow] = React.useState(() => loadStored(CHART_ORDINAL_KEY, true) !== false)
      const ordinalOf = new Map(list.map((row, index) => [row.key, index + 1]))
      const labelWithOrdinal = (row, index) => {
        const ordinal = ordinalFollow ? index + 1 : (ordinalOf.get(row.key) ?? index + 1)
        return `${ordinal}. ${row.label ?? ''}`
      }
      const ordinalToggle = () => React.createElement('label', {
        key: 'ordinal', style: { display: 'inline-flex', alignItems: 'center', gap: 4, fontSize: 11, color: token.secondary, cursor: 'pointer' },
      }, [
        React.createElement('input', {
          key: 'box', type: 'checkbox', checked: ordinalFollow,
          onChange: event => {
            const next = event.target.checked
            setOrdinalFollow(next)
            saveStored(CHART_ORDINAL_KEY, next)
          },
        }),
        React.createElement('span', { key: 'text' }, t('chartOrdinal')),
      ])
      // Sync-scroll is per section now: the metric grid and the token chart
      // each carry their own switch in the section header.
      const [syncGroups, setSyncGroups] = React.useState(() => {
        const stored = loadStored(CHART_SYNC_KEY, null)
        if (typeof stored === 'boolean') return { metrics: stored, token: stored }
        return { metrics: stored?.metrics === true, token: stored?.token === true }
      })
      const syncGroupsRef = React.useRef(syncGroups)
      syncGroupsRef.current = syncGroups
      const chartScrolls = React.useRef(new Map())
      const onChartScroll = React.useCallback((name, event) => {
        const group = name === 'token' ? 'token' : 'metrics'
        if (syncGroupsRef.current[group] !== true) return
        const top = event.currentTarget.scrollTop
        for (const [key, node] of chartScrolls.current) {
          if (key === name || node === null || node === undefined) continue
          const other = key === 'token' ? 'token' : 'metrics'
          if (other === group) node.scrollTop = top
        }
      }, [])
      const toggleGroup = (group, next) => {
        const value = { ...syncGroups, [group]: next }
        setSyncGroups(value)
        saveStored(CHART_SYNC_KEY, value)
      }
      const syncToggle = group => React.createElement('label', {
        key: `${group}Sync`,
        title: t('syncScroll'),
        style: {
          display: 'flex', alignItems: 'center', gap: 4, fontSize: 11,
          color: token.secondary, whiteSpace: 'nowrap', cursor: 'pointer',
        },
      }, [
        React.createElement('input', {
          key: 'box', type: 'checkbox', checked: syncGroups[group] === true,
          onChange: event => toggleGroup(group, event.target.checked),
          style: { margin: 0 },
        }),
        t('syncScroll'),
      ])
      // Every chart keeps a viewport of at most `chartRows` rows. Shorter
      // sources keep their natural height; longer ones scroll inside the chart.
      const chartFrame = (name, rowHeight, rowCount, child, limit = 12) => {
        if (rowCount <= limit) return child
        const height = limit * rowHeight + 4
        return React.createElement('div', {
          key: `${name}Scroll`,
          ref: node => { chartScrolls.current.set(name, node) },
          onScroll: event => onChartScroll(name, event),
          style: { height, overflowY: 'auto', overflowX: 'hidden' },
        }, child)
      }
      const viewWidth = typeof window !== 'undefined' && Number.isFinite(window.innerWidth) ? window.innerWidth : 1920
      const dialogWidth = maximized
        ? Math.round(viewWidth * 0.97)
        : size === null
          ? Math.min(1386, Math.round(viewWidth * 0.71))
          : size.w
      const chartWidth = avail > 0 ? Math.max(420, avail - 40) : Math.max(420, dialogWidth - 48)
      const width = 760
      const labelWidth = 158
      const plotWidth = width - labelWidth - 104
      const rowHeight = 30
      const height = Math.max(60, list.length * rowHeight + 12)
      const tokensOf = row => (row.input ?? 0) + (row.cacheRead ?? 0) + (row.output ?? 0)
      const perTurnAvg = (row, value) => {
        const turns = row.turns ?? 0
        return turns > 0 ? value / turns : 0
      }
      const totalCny = list.reduce((sum, row) => sum + (row.costCny ?? 0), 0)
      const totalTokens = list.reduce((sum, row) => sum + tokensOf(row), 0)
      const maxCny = Math.max(0.000001, ...list.map(row => row.costCny ?? 0))
      const maxTokens = Math.max(1, ...list.map(tokensOf))

      const sum = {
        turns: list.reduce((acc, row) => acc + (row.turns ?? 0), 0),
        calls: list.reduce((acc, row) => acc + (row.calls ?? 0), 0),
        input: list.reduce((acc, row) => acc + (row.input ?? 0), 0),
        output: list.reduce((acc, row) => acc + (row.output ?? 0), 0),
        cacheRead: list.reduce((acc, row) => acc + (row.cacheRead ?? 0), 0),
        cacheWrite: list.reduce((acc, row) => acc + (row.cacheWrite ?? 0), 0),
        duration: list.reduce((acc, row) => acc + (row.durationMs ?? 0), 0),
      }
      const totalAll = sum.input + sum.output + sum.cacheRead + sum.cacheWrite

      const cardDefs = [
        { key: 'turns', label: t('cardTurns'), value: formatCount(sum.turns) },
        { key: 'calls', label: t('cardCalls'), value: formatCount(sum.calls) },
        { key: 'input', label: t('cardInput'), value: compactTokens(sum.input) },
        { key: 'output', label: t('cardOutput'), value: compactTokens(sum.output) },
        { key: 'cacheRead', label: t('cardCacheRead'), value: compactTokens(sum.cacheRead) },
        { key: 'total', label: t('cardTotal'), value: compactTokens(totalAll) },
        { key: 'duration', label: t('cardDuration'), value: durationText(sum.duration) || '0:00:00' },
        { key: 'cost', label: t('cardCost'), value: moneyCny(totalCny) },
      ]
      const cards = cardDefs.filter(def => cardKeys.includes(def.key)).map(def => React.createElement('div', {
        key: def.key,
        style: {
          minWidth: 140, padding: '8px 10px 8px 14px', borderRadius: 10,
          border: `1px solid ${token.border}`,
          backgroundImage: 'linear-gradient(180deg, rgba(76, 141, 255, 0.08), rgba(76, 141, 255, 0))',
          backgroundColor: token.fieldBg,
          display: 'flex', flexDirection: 'column', gap: 2, position: 'relative', overflow: 'hidden',
        },
      }, [
        React.createElement('span', {
          key: 'accent',
          style: {
            position: 'absolute', left: 0, top: 0, bottom: 0, width: 3,
            background: token.primary, opacity: 0.75,
          },
        }),
        React.createElement('span', {
          key: 'value',
          style: {
            fontSize: 17, fontWeight: 600, color: token.label,
            fontVariantNumeric: 'tabular-nums', lineHeight: 1.05,
          },
        }, def.value),
        React.createElement('span', {
          key: 'label',
          style: { fontSize: 10, color: token.tertiary, whiteSpace: 'nowrap', letterSpacing: 0.2 },
        }, def.label),
      ]))

      const gridLines = amount => [0, 0.25, 0.5, 0.75, 1].map(fraction => React.createElement('line', {
        key: `grid${fraction}`,
        x1: labelWidth + fraction * plotWidth,
        x2: labelWidth + fraction * plotWidth,
        y1: 0,
        y2: height,
        stroke: token.border,
        strokeWidth: fraction === 0 ? 1 : 0.6,
        strokeDasharray: fraction === 0 ? undefined : '3 4',
      }))

      const bars = (valueOf, maxValue, formatter, color) => list.map((row, index) => {
        const y = index * rowHeight + 6
        const value = valueOf(row)
        const length = Math.max(2, (value / maxValue) * plotWidth)
        return React.createElement('g', { key: `bar${index}` }, [
          React.createElement('text', {
            key: 'label', x: 0, y: y + 15, fontSize: 12, fill: token.secondary,
          }, String(row.label ?? '').slice(0, 22)),
          React.createElement('rect', {
            key: 'track', x: labelWidth, y, width: plotWidth, height: 16, rx: 8,
            fill: token.hover, opacity: 0.6,
          }),
          React.createElement('rect', {
            key: 'bar', x: labelWidth, y, width: length, height: 16, rx: 8,
            fill: color, opacity: 0.92,
          }),
          React.createElement('text', {
            key: 'value', x: labelWidth + length + 8, y: y + 13, fontSize: 12,
            fill: token.tertiary, fontVariantNumeric: 'tabular-nums',
          }, formatter(value)),
        ])
      })

      const legend = [
        ['#4C8DFF', t('chartLegendInput')],
        ['#E0A33E', t('chartLegendOutput')],
      ].map(([color, label]) => React.createElement('span', {
        key: label,
        style: { display: 'inline-flex', alignItems: 'center', gap: 5, fontSize: 12, color: token.secondary },
      }, [
        React.createElement('span', { key: 'dot', style: { width: 8, height: 8, borderRadius: 2, background: color } }),
        React.createElement('span', { key: 'text' }, label),
      ]))

      // Token composition as a 100% share bar: cache hits usually dominate, so
      // absolute widths would erase input/output differences.
      const stacked = list.map((row, index) => {
        const y = index * rowHeight + 6
        const parts = [
          { key: 'input', value: row.input ?? 0, color: '#4C8DFF' },
          { key: 'cacheRead', value: row.cacheRead ?? 0, color: '#38B48B' },
          { key: 'output', value: row.output ?? 0, color: '#E0A33E' },
        ]
        const rowTotal = parts.reduce((acc, part) => acc + part.value, 0)
        let x = labelWidth
        const nodes = [
          React.createElement('text', {
            key: 'label', x: 0, y: y + 15, fontSize: 12, fill: token.secondary,
          }, String(row.label ?? '').slice(0, 22)),
        ]
        for (const part of parts) {
          const fraction = rowTotal > 0 ? part.value / rowTotal : 0
          const length = fraction * plotWidth
          if (length <= 0) continue
          nodes.push(React.createElement('rect', {
            key: part.key, x, y, width: length, height: 16,
            fill: part.color, opacity: 0.94,
          }))
          if (fraction >= 0.14) {
            nodes.push(React.createElement('text', {
              key: `${part.key}-pct`, x: x + length / 2, y: y + 12, textAnchor: 'middle',
              fontSize: 11, fill: '#FFFFFF', fontVariantNumeric: 'tabular-nums',
            }, `${Math.round(fraction * 100)}%`))
          }
          x += length
        }
        nodes.push(React.createElement('text', {
          key: 'value', x: x + 8, y: y + 13, fontSize: 12, fill: token.tertiary,
          fontVariantNumeric: 'tabular-nums',
        }, compactTokens(rowTotal)))
        return React.createElement('g', { key: `stack${index}` }, nodes)
      })

      // Input vs output only (cache excluded) — the two numbers are close in
      // magnitude, so a plain grouped bar makes their gap readable.
      const nonCacheMax = Math.max(1e-9, ...list.flatMap(row => [row.input ?? 0, row.output ?? 0]))
      const nonCache = list.map((row, index) => {
        const y = index * rowHeight + 4
        const nodes = [React.createElement('text', {
          key: 'label', x: 0, y: y + 18, fontSize: 12, fill: token.secondary,
        }, String(row.label ?? '').slice(0, 22))]
        const slots = [['input', row.input ?? 0, '#4C8DFF'], ['output', row.output ?? 0, '#E0A33E']]
        for (const [key, value, color] of slots) {
          const slot = key === 'input' ? 0 : 1
          const length = value > 0 ? Math.max(2, (value / nonCacheMax) * plotWidth) : 0
          nodes.push(React.createElement('rect', {
            key: `${key}-track`, x: labelWidth, y: y + slot * 10, width: plotWidth, height: 8, rx: 4,
            fill: token.hover, opacity: 0.5,
          }))
          if (length > 0) {
            nodes.push(React.createElement('rect', {
              key, x: labelWidth, y: y + slot * 10, width: length, height: 8, rx: 4,
              fill: color, opacity: 0.95,
            }))
          }
          nodes.push(React.createElement('text', {
            key: `${key}-value`, x: labelWidth + plotWidth + 8, y: y + slot * 10 + 8,
            fontSize: 12, fill: token.tertiary, fontVariantNumeric: 'tabular-nums',
          }, compactTokens(value)))
        }
        return React.createElement('g', { key: `noncache${index}` }, nodes)
      })

      // Cost share donut: the biggest spenders stay readable, the tail folds
      // into one "other" slice.
      const palette = ['#4C8DFF', '#38B48B', '#E0A33E', '#B473FF', '#EF5B7A', '#4FC3D9']
      const ranked = list.slice().sort((left, right) => (right.costCny ?? 0) - (left.costCny ?? 0))
      const sliceCount = detailMode ? 8 : 6
      const topSlices = ranked.slice(0, sliceCount)
      const restCost = ranked.slice(sliceCount).reduce((acc, row) => acc + (row.costCny ?? 0), 0)
      const slices = topSlices.map((row, index) => ({
        key: row.key ?? String(index),
        label: String(row.label ?? '').slice(0, 18),
        cost: row.costCny ?? 0,
        color: palette[index % palette.length],
      }))
      if (restCost > 0) slices.push({ key: 'other', label: t('chartOther'), cost: restCost, color: token.tertiary })
      const shareTotal = slices.reduce((acc, slice) => acc + slice.cost, 0)
      const donutRadius = 74
      const donutStroke = 24
      const donutCenter = 96
      const circumference = 2 * Math.PI * donutRadius
      let donutOffset = 0
      const donutSegments = slices.map(slice => {
        const fraction = shareTotal > 0 ? slice.cost / shareTotal : 0
        const length = Math.max(0, fraction * circumference)
        const node = React.createElement('circle', {
          key: slice.key,
          cx: donutCenter,
          cy: donutCenter,
          r: donutRadius,
          fill: 'none',
          stroke: slice.color,
          strokeWidth: donutStroke,
          strokeDasharray: `${length} ${Math.max(0, circumference - length)}`,
          strokeDashoffset: -donutOffset,
          transform: `rotate(-90 ${donutCenter} ${donutCenter})`,
        })
        donutOffset += length
        return node
      })

      const donutSize = detailMode
        ? Math.min(240, Math.max(180, Math.round((chartWidth > 0 ? chartWidth : 1284) * 0.16)))
        : 192
      const donut = React.createElement('div', {
        key: 'donut', style: {
          display: 'flex', alignItems: 'center', gap: 18, flexWrap: 'wrap',
          justifyContent: detailMode ? 'space-between' : 'flex-start', width: '100%',
        },
      }, [
        React.createElement('svg', {
          key: 'svg', width: donutSize, height: donutSize, viewBox: `0 0 192 192`, role: 'img',
          'aria-label': t('chartCostShare'),
        }, [
          React.createElement('g', { key: 'segments' }, donutSegments),
          React.createElement('text', {
            key: 'total',
            x: donutCenter, y: donutCenter - 2, textAnchor: 'middle',
            fontSize: 15, fontWeight: 600, fill: token.label,
          }, moneyCny(shareTotal)),
          React.createElement('text', {
            key: 'caption',
            x: donutCenter, y: donutCenter + 16, textAnchor: 'middle',
            fontSize: 11, fill: token.tertiary,
          }, t('chartTotalCost')),
        ]),
        React.createElement('div', {
          key: 'legend', style: {
            display: 'flex', flexDirection: 'column', gap: 6,
            flex: '1 1 auto', minWidth: 220, alignItems: 'flex-start',
          },
        }, slices.map(slice => {
          const fraction = shareTotal > 0 ? (slice.cost / shareTotal) * 100 : 0
          return React.createElement('div', {
            key: `legend-${slice.key}`,
            style: { display: 'flex', alignItems: 'center', gap: 8, fontSize: 12, color: token.secondary },
          }, [
            React.createElement('span', {
              key: 'dot', style: { width: 9, height: 9, borderRadius: 2, background: slice.color, flex: 'none' },
            }),
            React.createElement('span', {
              key: 'name', style: { whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis', maxWidth: 260 },
            }, slice.label),
            React.createElement('span', {
              key: 'pct', style: { fontVariantNumeric: 'tabular-nums', color: token.tertiary, marginLeft: 2 },
            }, `${fraction.toFixed(1)}%`),
          ])
        })),
      ])

      // Per-turn averages give a second dimension the raw totals hide.
      const perTurnColumns = [
        { key: 'label', label: t('colTitle'), value: row => String(row.label ?? ''), text: row => String(row.label ?? '').slice(0, 28) },
        { key: 'turns', label: t('chartTurns'), value: row => row.turns ?? 0, text: row => formatCount(row.turns ?? 0) },
        { key: 'avgTokens', label: t('chartAvgTokens'), value: row => perTurnAvg(row, tokensOf(row)), text: row => compactTokens(Math.round(perTurnAvg(row, tokensOf(row)))) },
        { key: 'avgCost', label: t('chartAvgCost'), value: row => perTurnAvg(row, row.costCny ?? 0), text: row => moneyCny(perTurnAvg(row, row.costCny ?? 0)) },
        { key: 'avgCalls', label: t('chartAvgCalls'), value: row => perTurnAvg(row, row.calls ?? 0), text: row => perTurnAvg(row, row.calls ?? 0).toFixed(1) },
      ]
      const perTurnRows = (() => {
        if (perTurnSort.key === '') return list
        const column = perTurnColumns.find(item => item.key === perTurnSort.key)
        if (column === undefined) return list
        const sorted = [...list].sort((left, right) => {
          const a = column.value(left)
          const b = column.value(right)
          return typeof a === 'string' ? a.localeCompare(b, 'zh-CN') : a - b
        })
        return perTurnSort.dir === 'desc' ? sorted.reverse() : sorted
      })()
      const cyclePerTurnSort = key => setPerTurnSort(current => (
        current.key === key ? { key, dir: current.dir === 'desc' ? 'asc' : 'desc' } : { key, dir: 'desc' }
      ))
      const perTurnCell = { padding: '6px 8px', fontSize: 12, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }
      const perTurn = React.createElement('div', {
        key: 'perturn', style: { border: `1px solid ${token.border}`, borderRadius: 10, overflow: 'auto', maxHeight: 260 },
      }, React.createElement('table', {
        style: { borderCollapse: 'collapse', width: '100%', tableLayout: 'fixed' },
      }, [
        React.createElement('thead', { key: 'head' }, React.createElement('tr', { key: 'row' },
          perTurnColumns.map((column, index) => {
            const active = perTurnSort.key === column.key
            return React.createElement('th', {
              key: column.key,
              onClick: () => cyclePerTurnSort(column.key),
              title: t('chartSort'),
              style: {
                ...perTurnCell, position: 'sticky', top: 0,
                // Sticky header: an opaque base plus a translucent tint. A
                // translucent background-color alone would let the rows scroll
                // through this header.
                backgroundColor: token.cardBg,
                backgroundImage: 'linear-gradient(rgba(0, 0, 0, 0.05), rgba(0, 0, 0, 0.05))',
                borderBottom: `1px solid ${token.border}`,
                textAlign: index === 0 ? 'left' : 'right', fontWeight: 600,
                color: active ? token.primary : token.secondary, cursor: 'pointer', whiteSpace: 'nowrap',
              },
            }, `${column.label}${active ? (perTurnSort.dir === 'desc' ? ' \u2193' : ' \u2191') : ''}`)
          }))),
        React.createElement('tbody', { key: 'body' }, perTurnRows.map(row => {
          return React.createElement('tr', { key: row.key }, perTurnColumns.map((column, index) => React.createElement('td', {
            key: column.key,
            style: {
              ...perTurnCell, textAlign: index === 0 ? 'left' : 'right',
              color: index === 0 ? token.label : token.secondary,
              fontVariantNumeric: 'tabular-nums', borderTop: `1px solid ${token.border}`,
            },
          }, column.text(row))))
        })),
      ]))

      const METRICS = {
        calls: { label: t('chartCalls'), valueOf: row => row.calls ?? 0, format: formatCount, color: '#4FC3D9' },
        input: { label: t('colInput'), valueOf: row => row.input ?? 0, format: compactTokens, color: '#38B48B' },
        output: { label: t('colOutput'), valueOf: row => row.output ?? 0, format: compactTokens, color: '#E0A33E' },
        total: { label: t('colTotal'), valueOf: row => row.totalTokens ?? 0, format: compactTokens, color: '#B473FF' },
        duration: { label: t('colDuration'), valueOf: row => row.durationMs ?? 0, format: value => durationText(value) || '0:00:00', color: '#6C7CFF' },
        cost: { label: t('chartTotalCost'), valueOf: row => row.costCny ?? 0, format: moneyCny, color: '#EF5B7A' },
      }

      // Every chart counts model calls, so single- and multi-session views stay comparable.
      const specOf = key => METRICS[key]

      const moveMetric = (from, to) => {
        setOrder(current => {
          const next = current.filter(key => key !== from)
          const at = next.indexOf(to)
          next.splice(at < 0 ? next.length : at, 0, from)
          saveStored(CHART_ORDER_KEY, next)
          return next
        })
      }

      // One card per dimension; dragging a card reorders the grid and the
      // arrangement is remembered for the next dialog.
      const visibleMetricKeys = order.filter(key => metricKeys.includes(key))
      const metricColumns = Math.max(1, Math.min(metricPerRow, visibleMetricKeys.length))
      const metricCharts = React.createElement('div', {
        key: 'metricCharts',
        style: { display: 'grid', gridTemplateColumns: `repeat(${metricColumns}, minmax(0, 1fr))`, gap: 12 },
      }, visibleMetricKeys.map(key => {
        const spec = specOf(key)
        const chartList = sortRows(key, list, row => spec.valueOf(row))
        const max = Math.max(1e-9, ...chartList.map(row => spec.valueOf(row)))
        const cardWidth = chartWidth > 0 ? Math.max(180, Math.floor((chartWidth - 24) / metricColumns) - 24) : 410
        const cardInner = Math.max(180, cardWidth - 24)
        const metricNeed = Math.ceil(Math.max(80, ...chartList.map((row, index) => textWidth(labelWithOrdinal(row, index), 12) + 26)))
        const metricBarMin = Math.max(20, Math.round(cardInner * 0.1))
        const metricBase = labels.metricsManual ? labels.metrics : Math.min(labels.metrics, metricNeed)
        const nameWidth = Math.max(80, Math.min(metricBase, cardInner - 70 - metricBarMin))
        const barWidth = Math.max(metricBarMin, cardInner - nameWidth - 70)
        const rowHeight = 22
        const chartHeight = Math.max(30, chartList.length * rowHeight + 4)
        const metricRowElements = chartList.map((row, index) => {
          const value = spec.valueOf(row)
          const rowLabel = labelWithOrdinal(row, index)
          const length = value > 0 ? Math.max(3, (value / max) * barWidth) : 0
          const y = index * rowHeight + 2
          return React.createElement('g', { key: `metric-${index}` }, [
            React.createElement('text', {
              key: 'name', x: 0, y: y + 8, fontSize: 12, fill: token.secondary,
            }, fitText(rowLabel, nameWidth - 24, 12)),
            React.createElement('rect', {
              key: 'track', x: nameWidth, y: y + 1, width: barWidth, height: 8, rx: 4,
              fill: token.hover, opacity: 0.55,
            }),
            React.createElement('rect', {
              key: 'bar', x: nameWidth, y: y + 1, width: length, height: 8, rx: 4, fill: spec.color, opacity: 0.92,
            }),
            React.createElement('text', {
              key: 'value', x: nameWidth + barWidth + 10, y: y + 8, fontSize: 12,
              fill: token.secondary, fontVariantNumeric: 'tabular-nums',
            }, spec.format(value)),
          ])
        })
        return React.createElement('div', {
          key,
          draggable: true,
          onDragStart: () => setDragKey(key),
          onDragEnd: () => setDragKey(''),
          onDragOver: event => event.preventDefault(),
          onDrop: event => {
            event.preventDefault()
            if (dragKey !== '' && dragKey !== key) moveMetric(dragKey, key)
            setDragKey('')
          },
          style: {
            border: `${dragKey === key ? 2 : 1}px solid ${dragKey === key ? token.primary : token.borderStrong}`,
            borderRadius: 10, padding: '8px 10px',
            background: token.fieldBg, display: 'flex', flexDirection: 'column', gap: 6,
            cursor: 'grab',
          },
        }, [
          React.createElement('div', {
            key: 'titleRow', style: { display: 'flex', alignItems: 'center', gap: 6 },
          }, [
            React.createElement('span', {
              key: 'title', style: { flex: '1 1 auto', fontSize: 12, fontWeight: 600, color: token.label, padding: '4px 8px', borderRadius: 4, background: 'rgba(64, 128, 255, 0.14)' },
            }, spec.label),
            sortButton(key),
            React.createElement('span', {
              key: 'grip', role: 'slider', 'aria-label': t('chartLabelWidth'), title: t('chartLabelWidth'),
              onMouseDown: event => beginLabelDrag('metrics', event, 40, 4000),
              style: {
                flex: '0 0 10px', width: 10, height: 18, borderRadius: 2,
                background: token.borderStrong, cursor: 'col-resize', opacity: 0.75,
              },
            }),
          ]),
          chartFrame(`metric:${key}`, 22, chartList.length, React.createElement('svg', {
            key: 'svg', width: nameWidth + barWidth + 70, height: chartHeight,
            role: 'img', 'aria-label': spec.label,
            style: { maxWidth: '100%', display: 'block' },
            viewBox: `0 0 ${nameWidth + barWidth + 70} ${chartHeight}`,
          }, metricRowElements), chartRows),
        ])
      }))

      const titleStrip = (title, extra) => React.createElement('div', {
        key: 'title',
        style: {
          display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 10,
          padding: '7px 12px', borderRadius: 4,
          background: 'linear-gradient(90deg, rgba(76, 141, 255, 0.16), rgba(76, 141, 255, 0.05))',
          borderLeft: `4px solid ${token.primary}`,
        },
      }, [
        React.createElement('span', { key: 'text', style: { fontSize: 14, fontWeight: 600, color: token.label } }, title),
        extra === undefined || extra === null ? null : extra,
      ])

      const metricSection = React.createElement('div', {
        key: 'metrics', style: { display: 'flex', flexDirection: 'column', gap: 10 },
      }, [titleStrip(detailMode ? t('chartMetricsSingle') : t('chartMetrics'), React.createElement('div', {
        key: 'extra', style: { display: 'flex', alignItems: 'center', gap: 12 },
      }, [ordinalToggle(), syncToggle('metrics')])), metricCharts])

      const section = (key, title, extra, chart) => React.createElement('div', {
        key, style: { display: 'flex', flexDirection: 'column', gap: 10 },
      }, [
        titleStrip(title, extra),
        chart === undefined ? null : chart,
      ])

      // One bar per row, split into its token dimensions, all bars on one scale.
      const tokPadX = 12
      const tokPadY = 8
      const tokValueW = 90
      const tokCanvasW = chartWidth > 0 ? Math.max(640, chartWidth - 8) : 1284
      const tokenList = sortRows('token', list, row => (row.input ?? 0) + (row.output ?? 0))
      const tokenNeed = Math.ceil(Math.max(100, ...tokenList.map((row, index) => textWidth(labelWithOrdinal(row, index), 12) + 26)))
      const tokenBarMin = Math.max(40, Math.round(tokCanvasW * 0.1))
      const tokenBase = labels.tokenManual ? labels.token : Math.min(labels.token, tokenNeed)
      const tokNameW = Math.max(100, Math.min(
        tokenBase,
        tokCanvasW - tokPadX * 2 - tokValueW - tokenBarMin,
      ))
      const tokBarW = Math.max(tokenBarMin, tokCanvasW - tokPadX * 2 - tokNameW - tokValueW)
      const tokRowH = 23
      const TOKEN_PARTS = [
        ['input', '#4C8DFF'],
        ['output', '#E0A33E'],
      ]
      const tokenTotals = tokenList.map(row => (row.input ?? 0) + (row.output ?? 0))
      const tokMax = Math.max(1, ...tokenTotals)
      const tokRows = tokenList.map((row, index) => {
        const y = index * tokRowH + 5
        let x = tokNameW
        const segments = []
        for (const [field, color] of TOKEN_PARTS) {
          const value = row[field] ?? 0
          if (value <= 0) continue
          const length = (value / tokMax) * tokBarW
          segments.push(React.createElement('rect', {
            key: field, x, y: y + 1, width: length, height: 10, fill: color, opacity: 0.95,
          }))
          x += length
        }
        return React.createElement('g', { key: `tok-${index}` }, [
          React.createElement('text', {
            key: 'name', x: 0, y: y + 9, fontSize: 12, fill: token.secondary,
          }, fitText(labelWithOrdinal(row, index), tokNameW - 24, 12)),
          React.createElement('rect', {
            key: 'track', x: tokNameW, y: y + 1, width: tokBarW, height: 10, rx: 5,
            fill: token.hover, opacity: 0.5,
          }),
          ...segments,
          React.createElement('text', {
            key: 'value', x: tokNameW + tokBarW + 10, y: y + 9, fontSize: 12,
            fill: token.tertiary, fontVariantNumeric: 'tabular-nums',
          }, compactTokens(tokenTotals[index])),
          React.createElement('title', { key: 'tip' },
            `${String(row.label ?? '')}\n${t('colInput')}: ${formatCount(row.input ?? 0)}\n${t('colOutput')}: ${formatCount(row.output ?? 0)}\n${t('colTotal')}: ${formatCount(tokenTotals[index])}`),
        ])
      })
      const tokInnerW = tokNameW + tokBarW + tokValueW
      const tokInnerH = Math.max(28, tokenList.length * tokRowH + 6)
      const tokenChart = React.createElement('svg', {
        key: 'tokenstack', width: tokInnerW + tokPadX * 2, height: tokInnerH + tokPadY * 2,
        role: 'img', 'aria-label': t('chartTokensTitle'),
        style: {
          width: '100%', maxWidth: '100%', height: 'auto', display: 'block',
          border: `1px solid ${token.borderStrong}`, borderRadius: 10, background: token.fieldBg,
        },
        viewBox: `0 0 ${tokInnerW + tokPadX * 2} ${tokInnerH + tokPadY * 2}`,
      }, React.createElement('g', { key: 'pad', transform: `translate(${tokPadX}, ${tokPadY})` }, tokRows))

      const toggleKey = (list, setList, key) => {
        setList(current => (current.includes(key)
          ? current.filter(item => item !== key)
          : [...current, key]))
      }
      const configToggle = (key, checked, onChange, label) => React.createElement('label', {
        key,
        style: {
          display: 'flex', alignItems: 'center', gap: 6, padding: '5px 6px', borderRadius: 6,
          background: token.fieldBg, fontSize: 12, color: token.label, cursor: 'pointer',
        },
      }, [
        React.createElement('input', {
          key: 'box', type: 'checkbox', checked, onChange: event => onChange(event.target.checked),
        }),
        React.createElement('span', { key: 'text' }, label),
      ])

      const configPanel = configOpen === false ? null : React.createElement('div', {
        key: 'chartConfig',
        ref: configRef,
        style: {
          position: 'absolute', top: 54, right: 16, zIndex: 8, width: 340,
          maxHeight: '72%', overflow: 'auto', padding: 12, borderRadius: 10,
          border: `1px solid ${token.borderStrong}`, background: token.cardBg,
          boxShadow: '0 16px 40px rgba(0, 0, 0, 0.26)', display: 'flex', flexDirection: 'column', gap: 8,
        },
      }, [
        React.createElement('div', {
          key: 'bar', style: { display: 'flex', alignItems: 'center', justifyContent: 'space-between' },
        }, [
          React.createElement('span', { key: 'title', style: { fontSize: 13, fontWeight: 600 } }, t('chartConfigTitle')),
          React.createElement('button', {
            key: 'close', type: 'button', onClick: () => setConfigOpen(false),
            style: { ...smallButtonStyle, border: 'none', fontSize: 16, width: 24, height: 24, padding: 0 },
            'aria-label': t('close'), title: t('close'),
          }, '\u00d7'),
        ]),
        React.createElement('div', { key: 'hint', style: { fontSize: 11, color: token.tertiary } }, t('chartConfigHint')),
        React.createElement('div', { key: 'cardsLabel', style: { fontSize: 12, fontWeight: 600, color: token.secondary } }, t('dashboardCards')),
        React.createElement('div', {
          key: 'cards', style: { display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 6 },
        }, cardDefs.map(def => configToggle(
          def.key,
          cardKeys.includes(def.key),
          enabled => (enabled ? setCardKeys(current => [...current, def.key]) : setCardKeys(current => current.filter(key => key !== def.key))),
          def.label,
        ))),
        React.createElement('div', { key: 'metricsLabel', style: { fontSize: 12, fontWeight: 600, color: token.secondary } }, t('chartVisible')),
        React.createElement('label', {
          key: 'columnsRow',
          style: { display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8, fontSize: 12, color: token.secondary },
        }, [
          React.createElement('span', { key: 'label' }, t('chartColumns')),
          React.createElement('select', {
            key: 'select',
            value: metricPerRow,
            style: { ...fieldStyle, width: 70, height: 26 },
            onChange: event => setMetricPerRow(Number(event.target.value)),
          }, [1, 2, 3, 4].map(value => React.createElement('option', { key: value, value }, String(value)))),
        ]),
        React.createElement('label', {
          key: 'rowsRow',
          style: { display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8, fontSize: 12, color: token.secondary },
        }, [
          React.createElement('span', { key: 'label' }, t('chartRows')),
          React.createElement('select', {
            key: 'select',
            value: chartRows,
            style: { ...fieldStyle, width: 84, height: 26 },
            onChange: event => setChartRows(Number(event.target.value)),
          }, CHART_ROW_OPTIONS.map(value => React.createElement('option', { key: value, value },
            t('chartRowsOption', { n: value })))),
        ]),
        React.createElement('div', {
          key: 'metrics', style: { display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 6 },
        }, order.map(key => configToggle(
          key,
          metricKeys.includes(key),
          enabled => (enabled ? setMetricKeys(current => [...current, key]) : setMetricKeys(current => current.filter(item => item !== key))),
          METRICS[key].label,
        ))),
        React.createElement('button', {
          key: 'reset', type: 'button',
          style: { ...smallButtonStyle, alignSelf: 'flex-start', marginTop: 2 },
          onClick: () => {
            setCardKeys(CARD_ORDER.slice())
            setMetricKeys(DEFAULT_CHARTS.slice())
            setMetricPerRow(3)
            setChartRows(20)
          },
        }, t('chartConfigReset')),
      ])

      const panel = React.createElement('div', {
        style: {
          position: 'fixed', inset: 0, zIndex: 2147483000, display: 'flex',
          alignItems: 'center', justifyContent: 'center', background: token.scrim, padding: 24,
        },
      }, React.createElement('div', {
        ref: shellRef,
        style: {
          position: 'relative',
          width: maximized ? '97vw' : size === null ? 'min(1386px, 71vw)' : `${size.w}px`,
          height: maximized ? '95vh' : size === null ? undefined : `${size.h}px`,
          maxHeight: maximized ? '95vh' : '92vh',
          overflow: 'hidden', padding: 0, borderRadius: 14, border: `1px solid ${token.borderStrong}`,
          background: token.cardBg, boxShadow: '0 24px 64px rgba(0, 0, 0, 0.28)',
          display: 'flex', flexDirection: 'column',
          // Offsets use left/top rather than transform: a transform would make this
          // panel the containing block for fixed children and shift the context menu.
          left: maximized ? 0 : offset.x,
          top: maximized ? 0 : offset.y,
        },
      }, [
        React.createElement('div', {
          key: 'bar', style: {
            display: 'flex', alignItems: 'flex-start', justifyContent: 'space-between', gap: 12,
            padding: '14px 16px 10px', borderBottom: `1px solid ${token.border}`,
            background: token.cardBg, flex: '0 0 auto',
            cursor: maximized ? 'default' : 'move',
          },
          onMouseDown: maximized ? undefined : beginMove,
        }, [
          React.createElement('div', { key: 'titles', style: { display: 'flex', flexDirection: 'column', gap: 2 } }, [
            React.createElement('span', { key: 'title', style: { fontSize: 14, fontWeight: 600 } },
              detailMode
                ? (singleSource
                    ? t('chartTitleSingle', { title: rows[0].title || rows[0].id || rows[0].key })
                    : t('chartTitleDetails'))
                : t('chartTitle')),
            React.createElement('span', { key: 'sub', style: { fontSize: 13, color: token.tertiary } }, singleSource
              ? t('chartSubtitleSingle', { from: range?.from ?? '-', to: range?.to ?? '-' })
              : t('chartSubtitleRange', { from: range?.from ?? '-', to: range?.to ?? '-' })),
          ]),
          React.createElement('div', { key: 'buttons', style: { display: 'flex', alignItems: 'center', gap: 4 } }, [
            React.createElement('button', {
              key: 'config', type: 'button', onClick: () => setConfigOpen(value => !value),
              style: {
                ...smallButtonStyle, border: 'none', fontSize: 18, width: 30, height: 30, padding: 0,
                color: configOpen ? token.primary : token.secondary,
              },
              'aria-label': t('chartConfig'), title: t('chartConfig'),
              'data-chart-config': 'true',
            }, '\u2699'),
            React.createElement('button', {
              key: 'max', type: 'button', onClick: () => setMaximized(value => !value),
              style: { ...smallButtonStyle, border: 'none', fontSize: 18, width: 30, height: 30, padding: 0 },
              'aria-label': maximized ? t('restore') : t('maximize'),
              title: maximized ? t('restore') : t('maximize'),
            }, maximized ? '\u2750' : '\u26f6'),
            React.createElement('button', {
              key: 'close', type: 'button', onClick: onClose,
              style: { ...smallButtonStyle, border: 'none', fontSize: 18, width: 30, height: 30, padding: 0 },
              'aria-label': t('close'), title: t('close'),
            }, '\u00d7'),
          ]),
        ]),
        cards.length === 0 ? null : React.createElement('div', {
          key: 'dashboard',
          style: {
            flex: '0 0 auto', display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))',
            gap: 8, padding: '10px 16px', borderBottom: `1px solid ${token.border}`,
            background: token.cardBg,
          },
        }, cards),
        configPanel,
        React.createElement('div', {
          key: 'body',
          style: {
            flex: '1 1 auto', minHeight: 0, overflow: 'auto',
            padding: '12px 16px 16px', display: 'flex', flexDirection: 'column', gap: 12,
          },
        }, [
        loaded === null
          ? React.createElement('div', { key: 'empty', style: { fontSize: 12, color: token.tertiary } }, t('loadingTurns'))
          : list.length === 0
            ? React.createElement('div', { key: 'empty', style: { fontSize: 12, color: token.tertiary } },
                t(detailMode ? 'chartEmptyDetails' : 'chartEmpty'))
            : React.createElement(React.Fragment, null, [
              visibleMetricKeys.length === 0 ? null : metricSection,
              React.createElement('div', {
                key: 'tokensrow',
                style: { display: 'flex', flexDirection: 'column', width: '100%', gridColumn: '1 / -1', minWidth: 0 },
              }, section('tokens', t('chartTokensTitle'), React.createElement('div', {
                key: 'legend', style: { display: 'flex', alignItems: 'center', gap: 12, flexWrap: 'wrap' },
              }, [
                React.createElement('div', { key: 'items', style: { display: 'flex', gap: 12, flexWrap: 'wrap' } }, legend),
                sortButton('token'),
                ordinalToggle(),
                React.createElement('span', {
                  key: 'grip', role: 'slider', 'aria-label': t('chartLabelWidth'), title: t('chartLabelWidth'),
                  onMouseDown: event => beginLabelDrag('token', event, 40, 4000),
                  style: {
                    flex: '0 0 10px', width: 10, height: 18, borderRadius: 2,
                    background: token.borderStrong, cursor: 'col-resize', opacity: 0.75,
                  },
                }),
                syncToggle('token'),
              ]), chartFrame('token', 23, list.length, tokenChart, chartRows))),
              React.createElement('div', {
                key: 'bottom',
                style: {
                  display: 'grid',
                  gridTemplateColumns: detailMode ? 'minmax(0, 1fr)' : 'repeat(2, minmax(0, 1fr))',
                  gap: 12, alignItems: 'stretch',
                },
              }, [
                section('share', t('chartCostShare'), null, donut),
                detailMode ? null : section('perturn', t('chartPerTurn'), null, perTurn),
              ]),
              !detailMode && list.length < rows.length
                ? React.createElement('div', {
                    key: 'slice', style: { fontSize: 11, color: token.tertiary },
                  }, t('sliceHint'))
                : null,
            ]),
        ]),
        maximized
          ? null
          : React.createElement(React.Fragment, null, [
            React.createElement('span', {
              key: 'resize-s', onMouseDown: event => beginResize('s', event),
              style: { position: 'absolute', left: 0, right: 0, bottom: -3, height: 8, cursor: 'row-resize', zIndex: 4 },
            }),
            React.createElement('span', {
              key: 'resize-e', onMouseDown: event => beginResize('e', event),
              style: { position: 'absolute', top: 0, bottom: 0, right: -3, width: 8, cursor: 'col-resize', zIndex: 4 },
            }),
            React.createElement('span', {
              key: 'resize-se', onMouseDown: event => beginResize('se', event),
              style: {
                position: 'absolute', right: -3, bottom: -3, width: 14, height: 14,
                cursor: 'nwse-resize', zIndex: 5,
                background: `linear-gradient(135deg, transparent 45%, ${token.borderStrong} 45%, ${token.borderStrong} 60%, transparent 60%, transparent 72%, ${token.borderStrong} 72%, ${token.borderStrong} 87%, transparent 87%)`,
              },
            }),
          ]),
      ]))
      return createPortal !== null ? createPortal(panel, document.body) : panel
    }

    // ── Export form ───────────────────────────────────────────────────────

    function makeExportTab(t, ctx) {
      return function ExportTab({ open }) {
        useLocaleRevision(ctx)
        const palette = usePalette()
        const selectedTint = palette.select === '' ? SELECTED_TINT : palette.select
        const columnHead = palette.head === ''
          ? COLUMN_HEAD
          : { ...COLUMN_HEAD, background: palette.head, color: readableOn(palette.head) }

        const [workspaces, setWorkspaces] = React.useState([])
        const [pathKey, setPathKey] = React.useState('')
        const [workspaceKey, setWorkspaceKey] = React.useState('all')
        const [rows, setRows] = React.useState([])
        const [rowsPhase, setRowsPhase] = React.useState('idle')
        const [selected, setSelected] = React.useState([])
        const [anchorKey, setAnchorKey] = React.useState('')
        // Default query window: the last seven days (both windows), so the list
        // opens on recent work; clearing a field makes that bound unbounded.
        const [start, setStart] = React.useState(() => dateOfMs(Date.now() - 6 * 86400000))
        const [end, setEnd] = React.useState(() => dateOfMs(Date.now()))
        // Two independent query windows: the session window keeps sessions
        // whose first..last record overlaps it, the conversation window keeps
        // turns whose own start falls inside it. Either may stay empty (= no
        // filtering), and they are ANDed for the export query.
        const [contentStart, setContentStart] = React.useState(() => dateOfMs(Date.now() - 6 * 86400000))
        const [contentEnd, setContentEnd] = React.useState(() => dateOfMs(Date.now()))
        const [query, setQuery] = React.useState('')
        const [searchContent, setSearchContent] = React.useState(false)
        const [searchState, setSearchState] = React.useState({ phase: 'idle', results: null, partial: false })
        const collapsed = useFormFold()
        const [format, setFormat] = React.useState('xlsx')
        const [filename, setFilename] = React.useState(() => defaultName(t('exportName'), 'xlsx'))
        const [filenameDirty, setFilenameDirty] = React.useState(false)
        const [fieldLayout, setFieldLayout] = React.useState(() => normaliseFieldLayout(loadStored(FIELDS_KEY, null)))
        const [sheetEnabled, setSheetEnabled] = React.useState(() => normaliseSheetEnabled(loadStored(SHEETS_KEY, null)))
        const [fieldsOpen, setFieldsOpen] = React.useState(false)
        React.useEffect(() => {
          saveStored(FIELDS_KEY, fieldLayout)
        }, [fieldLayout])
        React.useEffect(() => {
          saveStored(SHEETS_KEY, sheetEnabled)
        }, [sheetEnabled])
        // The default name carries the moment the dialog opened; a name the user
        // typed is kept, and switching format only swaps the extension.
        React.useEffect(() => {
          if (open !== true || filenameDirty) return
          setFilename(defaultName(t('exportName'), suffixOfFormat(format)))
        }, [open, format, filenameDirty])
        // Read once per render so a theme switch is picked up on the next paint.
        const darkTheme = themeIsDark()
        const [phase, setPhase] = React.useState('loading')
        // Every transient message lives in the title bar. These two helpers keep
        // the old call sites working: they publish to panelStatus instead of
        // rendering an extra line at the bottom of the list.
        const noticeTimer = React.useRef(0)
        const retryRef = React.useRef(null)
        const setNotice = React.useCallback(message => {
          window.clearTimeout(noticeTimer.current)
          if (message === '' || message === undefined) {
            if (panelStatus.value.tone === 'success') panelStatus.set('', 0, 'success')
            return
          }
          panelStatus.set(message, 0, 'success')
          noticeTimer.current = window.setTimeout(() => {
            if (panelStatus.value.text === message) panelStatus.set('', 0, 'success')
          }, 4000)
        }, [])
        const setError = React.useCallback(message => {
          if (message === '' || message === undefined) {
            if (panelStatus.value.tone === 'error' && panelStatus.value.busySince === 0) panelStatus.set('', 0)
            return
          }
          panelStatus.set(message, 0, 'error', null, {
            label: t('retry'),
            onClick: () => {
              panelStatus.set('', 0)
              const retry = retryRef.current
              if (retry !== null) retry()
            },
          })
        }, [t])
        const [exporting, setExporting] = React.useState(false)
        const [importing, setImporting] = React.useState(false)
        const [showEmpty, setShowEmpty] = React.useState(false)
        const [columns, setColumns] = useColumnState()
        const [widths, setWidths] = useColumnWidths()
        const [configOpen, setConfigOpen] = React.useState(false)
        const [expanded, setExpanded] = React.useState([])
        const [turnData, setTurnData] = React.useState({})
        const [turnBusy, setTurnBusy] = React.useState({})
        const [turnSelected, setTurnSelected] = React.useState([])
        const [turnAnchor, setTurnAnchor] = React.useState('')
        const turnDrag = React.useRef(null)
        const turnClickSuppress = React.useRef(false)
        const [menu, setMenu] = React.useState(null)
        const [menuHover, setMenuHover] = React.useState('')
        const menuRef = React.useRef(null)
        const [chartMode, setChartMode] = React.useState(null)
        // Latest content-date window and ticked sessions, readable from async
        // callbacks without making the loaders depend on every date change.
        const contentRangeRef = React.useRef({ from: contentStart, to: contentEnd })
        contentRangeRef.current = { from: contentStart, to: contentEnd }
        const selectedRef = React.useRef(selected)
        selectedRef.current = selected
        const turnDataRef = React.useRef(turnData)
        turnDataRef.current = turnData
        // Sessions whose details were already auto-ticked once. Ticking a session
        // selects all of its visible turns; un-ticking one detail must survive a
        // collapse/expand cycle, so seeding happens only once per selection.
        const seededDetails = React.useRef(new Set())
        const turnLoading = React.useRef(new Set())
        const rowsRequest = React.useRef(0)
        const contentStamp = `${contentStart}|${contentEnd}`
        const lastContentStamp = React.useRef(contentStamp)

        const detailIdsFrom = (key, turns) => {
          const contentFromMs = isoToMs(contentRangeRef.current.from, false)
          const contentToMs = isoToMs(contentRangeRef.current.to, true)
          const ids = []
          for (const turn of Array.isArray(turns) ? turns : []) {
            const at = typeof turn.startMs === 'number' ? turn.startMs : 0
            if (at > 0 && ((contentFromMs !== null && at < contentFromMs) || (contentToMs !== null && at > contentToMs))) continue
            ids.push(`${key}#${turn.turn}`)
          }
          return ids
        }
        // A session row is ticked only while every visible detail row of that
        // session is ticked; a partial detail selection leaves it unticked.
        React.useEffect(() => {
          const detailSet = new Set(turnSelected)
          const current = selectedRef.current
          const next = []
          const seen = new Set()
          const consider = key => {
            if (seen.has(key)) return
            seen.add(key)
            const turns = turnDataRef.current[key]
            if (!Array.isArray(turns)) {
              if (current.includes(key)) next.push(key)
              return
            }
            const ids = detailIdsFrom(key, turns)
            if (ids.length === 0) {
              if (current.includes(key)) next.push(key)
              return
            }
            if (ids.every(id => detailSet.has(id))) next.push(key)
          }
          for (const key of current) consider(key)
          const parents = new Set()
          for (const id of turnSelected) {
            const at = id.lastIndexOf('#')
            if (at > 0) parents.add(id.slice(0, at))
          }
          for (const key of parents) consider(key)
          if (next.length === current.length && next.every((key, index) => current[index] === key)) return
          setSelected(next)
        }, [turnSelected, turnData, selected])
        const seedDetailsFor = React.useCallback((key, turns) => {
          if (seededDetails.current.has(key)) return
          seededDetails.current.add(key)
          const ids = detailIdsFrom(key, turns)
          if (ids.length === 0) return
          setTurnSelected(current => {
            const next = new Set(current)
            let changed = false
            for (const id of ids) {
              if (!next.has(id)) {
                next.add(id)
                changed = true
              }
            }
            return changed ? [...next] : current
          })
        }, [])
        const seedLoadedDetails = React.useCallback(keys => {
          for (const key of keys) {
            if (seededDetails.current.has(key)) continue
            const turns = turnDataRef.current[key]
            if (Array.isArray(turns)) seedDetailsFor(key, turns)
          }
        }, [seedDetailsFor])
        const forgetDetailSeeds = keys => {
          for (const key of keys) seededDetails.current.delete(key)
        }
        const dropDetailsOf = keys => {
          if (keys.length === 0) return
          const keySet = new Set(keys)
          forgetDetailSeeds(keys)
          setTurnSelected(current => {
            const next = current.filter(id => !keySet.has(id.slice(0, id.lastIndexOf('#'))))
            return next.length === current.length ? current : next
          })
        }

        const titleOf = row => row.title || row.id
        const rowOf = key => rows.find(row => row.key === key) ?? null
        // Ticking a detail row also targets its session: exports and charts must
        // work when only detail rows are ticked, even across several sessions.
        const turnParentKeys = [...new Set(turnSelected.map(id => id.slice(0, id.lastIndexOf('#'))))]
          .filter(key => key !== '')
        const pickedKeys = [...new Set([...selected, ...turnParentKeys])]
        const pickedRows = pickedKeys.map(rowOf).filter(Boolean)

        // The bottom summary sums the ticked detail rows rather than whole
        // parent sessions. Only a session whose turns are not loaded yet falls
        // back to its filtered session row.
        const selectedTurnTotals = (() => {
          const wantedByKey = new Map()
          for (const id of turnSelected) {
            const at = id.lastIndexOf('#')
            const key = id.slice(0, at)
            const turn = Number(id.slice(at + 1))
            if (key === '' || !Number.isInteger(turn)) continue
            if (!wantedByKey.has(key)) wantedByKey.set(key, new Set())
            wantedByKey.get(key).add(turn)
          }
          const totals = {
            turns: 0, durationMs: 0, calls: 0, input: 0, cacheRead: 0,
            cacheWrite: 0, output: 0, totalTokens: 0, cost: 0, costCny: 0,
          }
          const addFields = source => {
            for (const field of Object.keys(totals)) {
              if (field !== 'turns' && typeof source[field] === 'number') totals[field] += source[field]
            }
          }
          for (const key of pickedKeys) {
            const turns = turnData[key]
            const wanted = wantedByKey.get(key)
            if (Array.isArray(turns)) {
              if (wanted === undefined || wanted.size === 0) continue
              for (const turn of turns) {
                if (!wanted.has(turn.turn)) continue
                totals.turns += 1
                addFields(turn)
              }
              continue
            }
            const row = rowOf(key)
            if (row && selected.includes(key)) {
              totals.turns += row.turns ?? 0
              addFields(row)
            }
          }
          return totals
        })()
        const turnsTotal = selectedTurnTotals.turns
        const callsTotal = selectedTurnTotals.calls
        const costTotal = selectedTurnTotals.cost
        const cnyTotal = selectedTurnTotals.costCny
        const durationTotal = selectedTurnTotals.durationMs
        const inputTotal = selectedTurnTotals.input
        const cacheReadTotal = selectedTurnTotals.cacheRead
        const cacheWriteTotal = selectedTurnTotals.cacheWrite
        const outputTotal = selectedTurnTotals.output
        const tokensTotal = selectedTurnTotals.totalTokens
        const durationLabel = durationText(durationTotal) || '0:00:00'

        const pathOptions = React.useMemo(() => {
          const seen = new Map()
          for (const item of workspaces) {
            if (!seen.has(item.cwd)) seen.set(item.cwd, item.cwd)
          }
          return [...seen.values()].sort((a, b) => a.localeCompare(b))
        }, [workspaces])

        const pathWorkspaces = React.useMemo(
          () => (pathKey === '' ? workspaces : workspaces.filter(item => item.cwd === pathKey)),
          [workspaces, pathKey],
        )

        React.useEffect(() => {
          if (pathKey !== '' && !pathOptions.includes(pathKey)) setPathKey('')
        }, [pathOptions, pathKey])

        React.useEffect(() => {
          if (workspaceKey === 'all') return
          if (!pathWorkspaces.some(item => item.key === workspaceKey)) {
            setWorkspaceKey(pathKey === '' ? 'all' : (pathWorkspaces[0]?.key ?? 'all'))
          }
        }, [pathWorkspaces, workspaceKey, pathKey])

        const visibleColumns = columns.order
          .filter(key => !columns.hidden.includes(key))
          .map(key => columnByKey.get(key))
          .filter(Boolean)

        // Columns up to and including the configured freeze point stay pinned.
        // Nothing is pinned when the freeze point is empty or hidden: without the
        // anchor check the loop would run to the end and pin every visible column.
        const frozenLeft = new Map()
        {
          const anchor = columns.freezeUntil
          const anchorAt = anchor === '' ? -1 : columns.order.indexOf(anchor)
          if (anchorAt >= 0) {
            let left = PICK_WIDTH
            for (const column of visibleColumns) {
              if (columns.order.indexOf(column.key) > anchorAt) break
              frozenLeft.set(column.key, left)
              left += widths[column.key] ?? column.width
            }
          }
        }

        const totalWidth = PICK_WIDTH + visibleColumns.reduce((sum, column) => sum + (widths[column.key] ?? column.width), 0)

        const loadIndex = React.useCallback(async () => {
          setPhase('loading')
          setError('')
          try {
            const payload = await requestJson('/dsh-data-export/index')
            const list = Array.isArray(payload.workspaces) ? payload.workspaces : []
            setWorkspaces(list)
            setPhase('ready')
          } catch (failure) {
            setPhase('error')
            setError(`${t('loadFailed')}: ${failure instanceof Error ? failure.message : String(failure)}`)
          }
        }, [t])

        React.useEffect(() => {
          retryRef.current = () => { void loadIndex() }
        }, [loadIndex])

        const loadRows = React.useCallback(async (key, { quiet = false } = {}) => {
          if (key === '') {
            setRows([])
            setRowsPhase('idle')
            return
          }
          const scope = key === 'all' ? 'all' : key
          const seq = ++rowsRequest.current
          if (!quiet) setRowsPhase('loading')
          try {
            const { from, to } = contentRangeRef.current
            const query = [`workspace=${encodeURIComponent(scope)}`]
            if (from !== '') query.push(`from=${encodeURIComponent(from)}`)
            if (to !== '') query.push(`to=${encodeURIComponent(to)}`)
            const payload = await requestJson(`/dsh-data-export/sessions?${query.join('&')}`)
            if (seq !== rowsRequest.current) return
            const list = Array.isArray(payload.sessions) ? payload.sessions : []
            setRows(list)
            setRowsPhase('ready')
            setSelected(current => {
              const live = new Set(list.map(row => row.key))
              const next = current.filter(item => live.has(item))
              return next.length === current.length ? current : next
            })
          } catch (failure) {
            if (seq !== rowsRequest.current) return
            setRows([])
            setRowsPhase('error')
            setError(`${t('loadFailed')}: ${failure instanceof Error ? failure.message : String(failure)}`)
          }
        }, [t])

        React.useEffect(() => {
          void loadIndex()
        }, [loadIndex])

        React.useEffect(() => {
          setSelected([])
          setAnchorKey('')
          setExpanded([])
          setTurnData({})
          seededDetails.current.clear()
          turnLoading.current.clear()
          setSearchState({ phase: 'idle', results: null, partial: false })
          setFilenameDirty(false)
          setRows([])
          void loadRows(workspaceKey)
        }, [workspaceKey, loadRows])

        // The session rows carry content-window statistics now, so a change of
        // the conversation dates reloads the list quietly.
        React.useEffect(() => {
          if (lastContentStamp.current === contentStamp) return
          lastContentStamp.current = contentStamp
          void loadRows(workspaceKey, { quiet: true })
        }, [contentStamp, workspaceKey, loadRows])

        // Every query input change invalidates the tick marks: the list on
        // screen is the query result, so keeping rows ticked that the new
        // filters may hide would export something the user cannot see.
        const loadTurns = React.useCallback(async key => {
          const existing = turnDataRef.current[key]
          if (existing !== undefined) {
            if (selectedRef.current.includes(key)) seedDetailsFor(key, existing)
            return existing
          }
          if (turnLoading.current.has(key)) return null
          turnLoading.current.add(key)
          setTurnBusy(current => ({ ...current, [key]: true }))
          try {
            const payload = await requestJson(`/dsh-data-export/session?key=${encodeURIComponent(key)}`)
            const turns = Array.isArray(payload.turns) ? payload.turns : []
            setTurnData(current => ({ ...current, [key]: turns }))
            turnDataRef.current = { ...turnDataRef.current, [key]: turns }
            if (selectedRef.current.includes(key)) seedDetailsFor(key, turns)
            return turns
          } catch (failure) {
            setError(`${t('loadFailed')}: ${failure instanceof Error ? failure.message : String(failure)}`)
            return null
          } finally {
            turnLoading.current.delete(key)
            setTurnBusy(current => ({ ...current, [key]: false }))
          }
        }, [seedDetailsFor, t])

        // Content search: debounced, scoped to the current workspace.
        React.useEffect(() => {
          if (!searchContent) {
            setSearchState({ phase: 'idle', results: null, partial: false })
            return undefined
          }
          const needle = query.trim()
          if (needle.length < 2) {
            setSearchState({ phase: 'idle', results: null, partial: false })
            return undefined
          }
          const controller = new AbortController()
          const timer = window.setTimeout(() => {
            setSearchState(state => ({ ...state, phase: 'searching' }))
            const url = `/dsh-data-export/search?workspace=${encodeURIComponent(workspaceKey)}&q=${encodeURIComponent(needle)}&content=1`
            requestJson(url, { signal: controller.signal })
              .then(payload => {
                setSearchState({
                  phase: 'ready',
                  results: Array.isArray(payload.sessions) ? payload.sessions : [],
                  partial: payload.partial === true,
                })
              })
              .catch(failure => {
                if (failure instanceof Error && failure.name === 'AbortError') return
                setSearchState({ phase: 'error', results: [], partial: false })
              })
          }, 450)
          return () => {
            controller.abort()
            window.clearTimeout(timer)
          }
        }, [searchContent, query, workspaceKey])

        const contentResults = searchState.results
        const matchesByKey = React.useMemo(() => {
          const map = new Map()
          if (!Array.isArray(contentResults)) return map
          for (const item of contentResults) {
            if (item?.key) map.set(item.key, item)
          }
          return map
        }, [contentResults])

        // A content hit opens its session and shows the matching turns.
        React.useEffect(() => {
          if (searchState.phase !== 'ready' || !Array.isArray(searchState.results)) return
          const keys = searchState.results.filter(item => item.contentHits > 0).map(item => item.key)
          if (keys.length === 0) return
          setExpanded(current => [...new Set([...current, ...keys])])
          for (const key of keys) void loadTurns(key)
        }, [searchState, loadTurns])

        // Empty sessions (0 turns / 0 calls / 0 input) are noise by default.
        const [scope, setScope] = React.useState('all')
        // Query changes invalidate earlier ticks: what the user sees on
        const queryStamp = React.useRef('')
        React.useEffect(() => {
          // Every control that narrows the list participates: switching the
          // category or workspace must drop ticks that no longer match.
          const stamp = [workspaceKey, pathKey, scope, start, end, contentStart, contentEnd, query, searchContent, showEmpty].join('|')
          if (queryStamp.current === '') {
            queryStamp.current = stamp
            return
          }
          if (queryStamp.current === stamp) return
          queryStamp.current = stamp
          setSelected([])
          setTurnSelected([])
          seededDetails.current.clear()
          setAnchorKey('')
          setTurnAnchor('')
        }, [workspaceKey, pathKey, scope, start, end, contentStart, contentEnd, query, searchContent, showEmpty])

        const emptyKeys = React.useMemo(
          () => rows.filter(row => (row.turns ?? 0) === 0 && (row.calls ?? 0) === 0 && (row.input ?? 0) === 0).map(row => row.key),
          [rows],
        )
        const emptySet = new Set(emptyKeys)

        const visibleRows = React.useMemo(() => {
          const needle = query.trim().toLowerCase()
          let base
          if (searchContent) {
            if (contentResults === null) {
              base = needle === ''
                ? rows
                : rows.filter(row => titleOf(row).toLowerCase().includes(needle) || row.id.toLowerCase().includes(needle))
            } else {
              const byKey = new Map(rows.map(row => [row.key, row]))
              base = contentResults.map(item => byKey.get(item.key)).filter(Boolean)
            }
          } else {
            base = needle === ''
              ? rows
              : rows.filter(row => titleOf(row).toLowerCase().includes(needle) || row.id.toLowerCase().includes(needle))
          }
          const scoped = base.filter(row => {
            if (scope === 'active') return row.archived !== true
            if (scope === 'archived') return row.archived === true
            return true
          })
          const sessionFromMs = isoToMs(start, false)
          const sessionToMs = isoToMs(end, true)
          const inSession = row => {
            if (sessionFromMs === null && sessionToMs === null) return true
            const first = row.firstDate ?? row.lastDate ?? ''
            const last = row.lastDate ?? row.firstDate ?? ''
            if (first === '' || last === '') return false
            const rowFrom = isoToMs(first, false)
            const rowTo = isoToMs(last, true)
            if (rowFrom === null || rowTo === null) return false
            // The session window is an overlap test: a session whose span
            // touches the picked days is listed even if it started earlier or
            // finished later (the conversation window still narrows its turns).
            return (sessionFromMs === null || rowTo >= sessionFromMs)
              && (sessionToMs === null || rowFrom <= sessionToMs)
          }
          // The conversation window decides which sessions belong to the
          // result even when the session window is empty: a session shows up
          // only if one of its own turns falls inside the conversation dates.
          // The session window then narrows that set further.
          const contentFromMs = isoToMs(contentStart, false)
          const contentToMs = isoToMs(contentEnd, true)
          // A host that predates the day-list payload cannot answer the
          // conversation filter at all; fall back to the unfiltered list
          // instead of hiding every row.
          const dayAware = scoped.some(row => Array.isArray(row.days))
          const inContentDays = row => {
            if (contentFromMs === null && contentToMs === null) return true
            if (!dayAware) return true
            const days = row.days
            if (!Array.isArray(days)) return false
            // Sessions without any turn only appear when the user explicitly
            // asks for empty sessions.
            if (days.length === 0) return showEmpty === true
            return days.some(day => {
              const at = isoToMs(day, false)
              const until = isoToMs(day, true)
              if (at === null || until === null) return false
              return (contentFromMs === null || until >= contentFromMs)
                && (contentToMs === null || at <= contentToMs)
            })
          }
          const filtered = (showEmpty ? scoped : scoped.filter(row => !emptySet.has(row.key)))
            .filter(inSession)
            .filter(inContentDays)
          const list = filtered
          if (columns.sortKey === '') return list
          const direction = columns.sortDir === 'desc' ? -1 : 1
          return [...list].sort((left, right) => {
            const a = columns.sortKey === 'cacheHit' ? (cacheHitRate(left) ?? -1) : left[columns.sortKey]
            const b = columns.sortKey === 'cacheHit' ? (cacheHitRate(right) ?? -1) : right[columns.sortKey]
            if (typeof a === 'number' || typeof b === 'number') {
              return ((Number(a) || 0) - (Number(b) || 0)) * direction
            }
            return String(a ?? '').localeCompare(String(b ?? ''), 'zh-CN') * direction
          })
        }, [rows, query, searchContent, contentResults, showEmpty, emptySet, scope, start, end, contentStart, contentEnd, columns.sortKey, columns.sortDir])

        // Expanded detail rows in visual order, so dragging can select a range.
        const turnRows = React.useMemo(() => {
          const list = []
          const contentFromMs = isoToMs(contentStart, false)
          const contentToMs = isoToMs(contentEnd, true)
          const inContent = turn => {
            if (contentFromMs === null && contentToMs === null) return true
            const at = typeof turn.startMs === 'number' ? turn.startMs : 0
            // Logs without a turn start time cannot be judged: keep them.
            if (at <= 0) return true
            return (contentFromMs === null || at >= contentFromMs) && (contentToMs === null || at <= contentToMs)
          }
          visibleRows.forEach((row, rowIndex) => {
            if (!expanded.includes(row.key)) return
            const turns = sortTurnsBy(columns, turnData[row.key] ?? []).filter(inContent)
            turns.forEach((turn, turnIndex) => {
              list.push({
                id: `${row.key}#${turn.turn}`,
                parentKey: row.key,
                turn,
              })
            })
          })
          return list
        }, [visibleRows, expanded, turnData, contentStart, contentEnd, columns, rows])

        // Selected detail rows grouped per session for the export payload. The
        // detail list is date-filtered, so a tick that no longer shows there
        // (dates changed after ticking) simply drops out of the export.
        const visibleTurnIds = React.useMemo(() => new Set(turnRows.map(row => row.id)), [turnRows])
        const turnsByKey = React.useMemo(() => {
          const map = {}
          for (const id of turnSelected) {
            if (!visibleTurnIds.has(id)) continue
            const at = id.lastIndexOf('#')
            const key = id.slice(0, at)
            const turn = Number(id.slice(at + 1))
            if (key === '' || !Number.isInteger(turn)) continue
            if (!Array.isArray(map[key])) map[key] = []
            map[key].push(turn)
          }
          return map
        }, [turnSelected, visibleTurnIds])
        // Detail charts use every ticked detail row, including rows whose
        // session is currently collapsed; choosing this menu entry is an
        // explicit request for detail data rather than the session summary.
        const detailTurnsByKey = React.useMemo(() => {
          const map = {}
          for (const id of turnSelected) {
            const at = id.lastIndexOf('#')
            const key = id.slice(0, at)
            const turn = Number(id.slice(at + 1))
            if (key === '' || !Number.isInteger(turn)) continue
            if (!Array.isArray(map[key])) map[key] = []
            map[key].push(turn)
          }
          return map
        }, [turnSelected])
        const detailRows = Object.keys(detailTurnsByKey).map(rowOf).filter(Boolean)

        React.useEffect(() => {
          setTurnSelected([])
          setTurnAnchor('')
        }, [workspaceKey])

        // Footer totals follow the filtered list (not only the selection).
        // When the content window hides turns, a loaded session contributes only
        // the sums of the turns still on screen, so the footer matches the rows.
        const footerRows = React.useMemo(() => {
          const contentFrom = isoToMs(contentStart, false)
          const contentTo = isoToMs(contentEnd, true)
          if (contentFrom === null && contentTo === null) return visibleRows
          return visibleRows.map(row => {
            const turns = turnData[row.key]
            if (!Array.isArray(turns) || turns.length === 0) return row
            const shown = turns.filter(turn => {
              const at = typeof turn.startMs === 'number' && turn.startMs > 0 ? turn.startMs : 0
              if (at <= 0) return true
              return (contentFrom === null || at >= contentFrom) && (contentTo === null || at <= contentTo)
            })
            if (shown.length === turns.length) return row
            const sum = key => shown.reduce((total, turn) => total + (typeof turn[key] === 'number' ? turn[key] : 0), 0)
            return {
              ...row,
              turns: shown.length,
              calls: sum('calls'),
              durationMs: sum('durationMs'),
              input: sum('input'),
              cacheRead: sum('cacheRead'),
              cacheWrite: sum('cacheWrite'),
              output: sum('output'),
              totalTokens: sum('totalTokens'),
              cost: sum('cost'),
              costCny: sum('costCny'),
            }
          })
        }, [visibleRows, turnData, contentStart, contentEnd])

        const footer = React.useMemo(() => {
          const sum = key => footerRows.reduce((total, row) => total + (typeof row[key] === 'number' ? row[key] : 0), 0)
          return {
            duration: sum('durationMs'),
            turns: sum('turns'),
            calls: sum('calls'),
            input: sum('input'),
            cacheRead: sum('cacheRead'),
            cacheWrite: sum('cacheWrite'),
            output: sum('output'),
            total: sum('totalTokens'),
            cost: sum('cost'),
            costCny: sum('costCny'),
          }
        }, [footerRows])

        // repair-sessions leaves identical copies behind; flag them.
        const duplicates = React.useMemo(() => {
          const buckets = new Map()
          for (const row of rows) {
            const signature = `${row.turns}|${row.calls}|${row.totalTokens}|${Math.round((row.cost ?? 0) * 1e6)}`
            const bucket = buckets.get(signature)
            if (bucket === undefined) buckets.set(signature, [row.key])
            else bucket.push(row.key)
          }
          const marked = new Set()
          for (const keys of buckets.values()) {
            if (keys.length < 2) continue
            for (const key of keys) marked.add(key)
          }
          return marked
        }, [rows])

        // The date windows are query filters: they survive selection changes and
        // are only edited by the user (or cleared from the calendar popup).
        const replaceSelection = (keys, { loadMissing = false } = {}) => {
          const unique = [...new Set(keys)]
          setSelected(unique)
          setTurnSelected([])
          seededDetails.current.clear()
          const ids = []
          for (const key of unique) {
            const turns = turnDataRef.current[key]
            if (!Array.isArray(turns)) continue
            seededDetails.current.add(key)
            ids.push(...detailIdsFrom(key, turns))
          }
          if (ids.length > 0) setTurnSelected(ids)
          if (loadMissing) {
            for (const key of unique) {
              if (!Array.isArray(turnDataRef.current[key])) void loadTurns(key)
            }
          }
        }

        const toggle = key => {
          if (selectedRef.current.includes(key)) {
            setSelected(current => current.filter(item => item !== key))
            dropDetailsOf([key])
          } else {
            setSelected(current => (current.includes(key) ? current : [...current, key]))
            seedLoadedDetails([key])
            void loadTurns(key)
          }
          setAnchorKey(key)
        }

        /** Row-drag multi-selection: press on a row, sweep up/down, release. */
        const dragSelect = React.useRef(null)
        const clickSuppress = React.useRef(false)

        const selectRange = (fromKey, toKey) => {
          const from = visibleRows.findIndex(row => row.key === fromKey)
          const to = visibleRows.findIndex(row => row.key === toKey)
          if (from < 0 || to < 0) return
          const [lo, hi] = from <= to ? [from, to] : [to, from]
          replaceSelection(visibleRows.slice(lo, hi + 1).map(row => row.key))
          setAnchorKey(fromKey)
          const selection = typeof window !== 'undefined' && typeof window.getSelection === 'function'
            ? window.getSelection()
            : null
          if (selection !== null) selection.removeAllRanges()
        }

        const onRowMouseDown = (key, event) => {
          if (event.button !== 0) return
          const target = event.target
          const tag = target !== null && typeof target === 'object' && typeof target.tagName === 'string'
            ? target.tagName.toLowerCase()
            : ''
          if (tag === 'button' || tag === 'input' || tag === 'a' || tag === 'label') return
          // Do not suppress the default yet: a horizontal drag stays a normal
          // text selection, only a vertical sweep turns into row multi-select.
          clickSuppress.current = false
          dragSelect.current = {
            anchor: key,
            moved: false,
            active: false,
            x: typeof event.clientX === 'number' ? event.clientX : 0,
            y: typeof event.clientY === 'number' ? event.clientY : 0,
          }
        }

        const onRowMouseEnter = (key, event) => {
          const drag = dragSelect.current
          if (drag === null) return
          const x = typeof event?.clientX === 'number' ? event.clientX : drag.x
          const y = typeof event?.clientY === 'number' ? event.clientY : drag.y
          const dx = Math.abs(x - drag.x)
          const dy = Math.abs(y - drag.y)
          if (drag.active !== true) {
            // Six pixels of vertical travel with a mostly vertical direction is
            // the threshold that separates a row sweep from selecting text.
            if (dy < 6 || dy <= dx) return
            drag.active = true
          }
          if (drag.anchor === key) return
          drag.moved = true
          selectRange(drag.anchor, key)
        }

        React.useEffect(() => {
          const onUp = () => {
            const drag = dragSelect.current
            if (drag !== null) {
              dragSelect.current = null
              clickSuppress.current = drag.moved
            }
            const turn = turnDrag.current
            if (turn !== null) {
              turnDrag.current = null
              turnClickSuppress.current = turn.moved
            }
          }
          if (typeof window.addEventListener !== 'function') return () => {}
          window.addEventListener('mouseup', onUp)
          return () => window.removeEventListener('mouseup', onUp)
        }, [])

        /** Plain click selects one row, Ctrl toggles, Shift extends the range. */
        const onRowClick = (key, event) => {
          if (clickSuppress.current) {
            clickSuppress.current = false
            return
          }
          const additive = event.ctrlKey === true || event.metaKey === true || event.altKey === true
          const ranged = event.shiftKey === true
          if (ranged && anchorKey !== '') {
            const from = visibleRows.findIndex(row => row.key === anchorKey)
            const to = visibleRows.findIndex(row => row.key === key)
            if (from >= 0 && to >= 0) {
              const [lo, hi] = from <= to ? [from, to] : [to, from]
              replaceSelection(visibleRows.slice(lo, hi + 1).map(row => row.key))
              // Shift-click must not leave the browser's text selection behind.
              const selection = typeof window !== 'undefined' && typeof window.getSelection === 'function'
                ? window.getSelection()
                : null
              if (selection !== null) selection.removeAllRanges()
              return
            }
          }
          if (additive) {
            toggle(key)
            return
          }
          if (selectedRef.current.includes(key)) {
            setSelected(current => current.filter(item => item !== key))
            dropDetailsOf([key])
          } else {
            replaceSelection([key], { loadMissing: true })
          }
          setAnchorKey(key)
        }

        const onTurnMouseDown = (id, event) => {
          if (event.button !== 0) return
          const target = event.target
          const tag = target !== null && typeof target === 'object' && typeof target.tagName === 'string'
            ? target.tagName.toLowerCase()
            : ''
          if (tag === 'button' || tag === 'input' || tag === 'a' || tag === 'label') return
          // Same rule as the session rows: a mostly vertical sweep selects rows,
          // a horizontal drag keeps the browser's text selection.
          turnClickSuppress.current = false
          turnDrag.current = {
            anchor: id,
            moved: false,
            active: false,
            x: typeof event.clientX === 'number' ? event.clientX : 0,
            y: typeof event.clientY === 'number' ? event.clientY : 0,
          }
        }

        const onTurnMouseEnter = (id, event) => {
          const drag = turnDrag.current
          if (drag === null) return
          const x = typeof event?.clientX === 'number' ? event.clientX : drag.x
          const y = typeof event?.clientY === 'number' ? event.clientY : drag.y
          const dx = Math.abs(x - drag.x)
          const dy = Math.abs(y - drag.y)
          if (drag.active !== true) {
            if (dy < 6 || dy <= dx) return
            drag.active = true
          }
          if (drag.anchor === id) return
          drag.moved = true
          selectTurnRange(drag.anchor, id)
        }

        const onTurnClick = (id, event) => {
          if (turnClickSuppress.current) {
            turnClickSuppress.current = false
            return
          }
          const additive = event.ctrlKey === true || event.metaKey === true || event.altKey === true
          if (additive) {
            toggleTurn(id)
            return
          }
          if (event.shiftKey === true && turnAnchor !== '') {
            selectTurnRange(turnAnchor, id)
            return
          }
          // A plain click is single-selection like a session row: it toggles
          // the clicked detail and clears every other ticked detail. Modifier
          // clicks above keep their own additive/range behaviour.
          setSelected([])
          seededDetails.current.clear()
          setTurnSelected(current => (current.includes(id) ? [] : [id]))
          setTurnAnchor(id)
        }

        /** Double-clicking the row body toggles the same outline as the caret. */
        const onRowDoubleClick = (key, event) => {
          const target = event.target
          const tag = target !== null && typeof target === 'object' && typeof target.tagName === 'string'
            ? target.tagName.toLowerCase()
            : ''
          if (tag === 'button' || tag === 'input' || tag === 'a' || tag === 'label') return
          event.preventDefault()
          toggleExpand(key)
        }

        const toggleExpand = key => {
          if (expanded.includes(key)) {
            setExpanded(current => current.filter(item => item !== key))
            return
          }
          setExpanded(current => [...current, key])
          void loadTurns(key)
        }

        // Menu-level outline helpers: selection narrows the target, otherwise
        // they act on every visible session.
        const expandSelectedOrAll = () => {
          const keys = selected.length > 0 ? selected : visibleRows.map(row => row.key)
          setExpanded(current => [...new Set([...current, ...keys])])
          for (const key of keys) if (!expanded.includes(key)) void loadTurns(key)
        }

        const collapseSelectedOrAll = () => {
          const keys = selected.length > 0 ? selected : visibleRows.map(row => row.key)
          setExpanded(current => current.filter(key => !keys.includes(key)))
        }

        const collapseOthers = () => {
          setExpanded(current => (selected.length === 0
            ? []
            : current.filter(key => selected.includes(key))))
        }

        const clearSelection = () => {
          setSelected([])
          setTurnSelected([])
          setTurnAnchor('')
          seededDetails.current.clear()
        }

        const toggleTurn = id => {
          setTurnSelected(current => (current.includes(id)
            ? current.filter(item => item !== id)
            : [...current, id]))
          setTurnAnchor(id)
        }

        const selectTurnRange = (from, to) => {
          const a = turnRows.findIndex(item => item.id === from)
          const b = turnRows.findIndex(item => item.id === to)
          if (a < 0 || b < 0) return
          const [low, high] = a <= b ? [a, b] : [b, a]
          setTurnSelected(turnRows.slice(low, high + 1).map(item => item.id))
          setTurnAnchor(from)
          const selection = typeof window !== 'undefined' && typeof window.getSelection === 'function'
            ? window.getSelection()
            : null
          if (selection !== null) selection.removeAllRanges()
        }

        // Each side may stay empty (unbounded); only a reversed pair is invalid.
        const pairInvalid = (from, to) => from !== '' && to !== '' && from > to
        const rangeInvalid = pairInvalid(start, end) || pairInvalid(contentStart, contentEnd)
        const canExport = pickedKeys.length > 0 && !exporting
          && (format === 'bundle' || !rangeInvalid)

        // The four bounds are independent query inputs: editing one never
        // rewrites another. A reversed pair is reported instead of silently
        // snapping to a value the user did not pick.
        const onSessionRange = (from, to) => {
          setStart(from)
          setEnd(to)
        }

        const onContentRange = (from, to) => {
          setContentStart(from)
          setContentEnd(to)
        }

        // Ask for the destination first: the picker runs inside the click's
        // user activation, so a cancelled dialog never starts a backend export.
        const SAVE_TYPES = {
          xlsx: { description: 'Excel', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] } },
          md: { description: 'Markdown', accept: { 'text/markdown': ['.md'] } },
          json: { description: 'JSON', accept: { 'application/json': ['.json'] } },
          zip: { description: 'Zip', accept: { 'application/zip': ['.zip'] } },
        }

        // Chrome keeps the save dialog's folder for the session only. The
        // handle of the last chosen directory is kept in IndexedDB so the next
        // dialog opens where the previous export went, across restarts.
        const HANDLE_DB = 'dsh-data-export.handles'
        const HANDLE_STORE = 'handles'
        const openHandleDb = () => new Promise((resolve, reject) => {
          if (typeof indexedDB === 'undefined') {
            reject(new Error('indexedDB unavailable'))
            return
          }
          const request = indexedDB.open(HANDLE_DB, 1)
          request.onupgradeneeded = () => {
            if (!request.result.objectStoreNames.contains(HANDLE_STORE)) request.result.createObjectStore(HANDLE_STORE)
          }
          request.onsuccess = () => resolve(request.result)
          request.onerror = () => reject(request.error)
        })
        const readRememberedDir = async () => {
          try {
            const db = await openHandleDb()
            return await new Promise(resolve => {
              const tx = db.transaction(HANDLE_STORE, 'readonly')
              const request = tx.objectStore(HANDLE_STORE).get('lastDir')
              request.onsuccess = () => resolve(request.result ?? null)
              request.onerror = () => resolve(null)
            })
          } catch {
            return null
          }
        }
        const rememberDir = async handle => {
          try {
            // Prefer the parent directory; browsers without getParent() accept
            // the file handle itself and open the picker in its folder.
            const dir = typeof handle?.getParent === 'function' ? await handle.getParent() : handle
            if (dir === null || dir === undefined) return
            const db = await openHandleDb()
            await new Promise(resolve => {
              const tx = db.transaction(HANDLE_STORE, 'readwrite')
              tx.objectStore(HANDLE_STORE).put(dir, 'lastDir')
              tx.oncomplete = () => resolve()
              tx.onerror = () => resolve()
            })
          } catch {
            // Storing the handle is best effort; the dialog simply starts at the
            // browser default next time.
          }
        }

        const pickSaveTarget = async (name, targetFormat) => {
          if (typeof window.showSaveFilePicker !== 'function') return undefined
          const base = {
            suggestedName: name,
            types: [SAVE_TYPES[targetFormat] ?? SAVE_TYPES.xlsx],
          }
          const remembered = await readRememberedDir()
          const open = extra => window.showSaveFilePicker({ ...base, ...extra })
          let handle
          try {
            // A stale permission or a handle the build cannot use must not turn
            // the button into a no-op: retry once without `startIn`.
            handle = remembered === null ? await open({}) : await open({ startIn: remembered })
          } catch (failure) {
            if (failure?.name === 'AbortError') return null
            try {
              handle = await open({})
            } catch (retry) {
              return retry?.name === 'AbortError' ? null : undefined
            }
          }
          void rememberDir(handle)
          return handle
        }

        // Reads the response body while reporting progress, then either writes
        // it through the save handle chosen earlier or falls back to a plain
        // download (some webviews expose the picker but refuse the write).
        const download = async (response, fallbackName, handle, report) => {
          const type = response.headers.get('content-type') ?? 'application/octet-stream'
          const total = Number(response.headers.get('content-length')) || 0
          let blob
          if (response.body !== undefined && response.body !== null && typeof response.body.getReader === 'function') {
            const reader = response.body.getReader()
            const chunks = []
            let loaded = 0
            for (;;) {
              const step = await reader.read()
              if (step.done === true) break
              chunks.push(step.value)
              loaded += step.value.length
              if (report !== undefined && total > 0) report(Math.min(0.95, loaded / total))
            }
            blob = new Blob(chunks, { type })
          } else {
            blob = await response.blob()
          }
          if (report !== undefined) report(0.97)
          const disposition = response.headers.get('content-disposition') ?? ''
          const encoded = /filename\*=UTF-8''([^;]+)/i.exec(disposition)
          let name = fallbackName
          if (encoded !== null) {
            try {
              name = decodeURIComponent(encoded[1])
            } catch {
              // Keep the local default when the header is malformed.
            }
          }
          const anchorSave = () => {
            const url = URL.createObjectURL(blob)
            const anchor = document.createElement('a')
            anchor.href = url
            anchor.download = name
            document.body.appendChild(anchor)
            anchor.click()
            anchor.remove()
            window.setTimeout(() => URL.revokeObjectURL(url), 4000)
          }
          const finish = async outcome => {
            if (report !== undefined) report(1)
            return outcome
          }
          if (handle !== undefined && handle !== null) {
            try {
              // The picker may hand back a handle whose write permission the
              // browser dropped (for example after the folder was changed in
              // another window): ask again explicitly instead of failing late.
              // A refused prompt is fatal, but an API that simply does not
              // answer must not block the write path.
              let denied = false
              if (typeof handle.queryPermission === 'function') {
                try {
                  const granted = await handle.queryPermission({ mode: 'readwrite' })
                  if (granted !== 'granted' && typeof handle.requestPermission === 'function') {
                    const asked = await handle.requestPermission({ mode: 'readwrite' })
                    denied = asked === 'denied'
                  }
                } catch {
                  // Permission helpers differ across builds; createWritable
                  // below reports the real outcome.
                }
              }
              if (denied) throw new Error('write permission denied')
              const writable = await handle.createWritable()
              try {
                await writable.write(blob)
                await writable.close()
              } catch (failure) {
                // Drop the partial file before falling back.
                try {
                  await writable.abort()
                } catch {
                  // Aborting is best effort: the fallback below still runs.
                }
                throw failure
              }
              return finish({ saved: 'file' })
            } catch (failure) {
              if (typeof console !== 'undefined') {
                console.warn('[dsh-data-export] could not write through the save handle, falling back to a download', failure)
              }
              anchorSave()
              return finish({ saved: 'download' })
            }
          }
          anchorSave()
          return finish({ saved: 'download' })
        }

        // The click handler only delegates; anything that fails before the
        // request (save picker, JSON payload, DOM APIs) becomes visible
        // instead of a silent no-op.
        const onExport = async () => {
          try {
            await runExport()
          } catch (failure) {
            const message = `${t('exportFailed')}: ${failure instanceof Error ? failure.message : String(failure)}`
            setError(message)
            setExporting(false)
            panelStatus.set(message, 0)
            if (typeof console !== 'undefined') console.error('[dsh-data-export] export failed', failure)
          }
        }

        const runExport = async () => {
          if (!canExport) return
          // Dates are the filter: a session hidden by the current windows is
          // not exported even if it was ticked before the dates changed.
          const inRangeKeys = pickedKeys.filter(key => visibleRows.some(row => row.key === key))
          if (inRangeKeys.length === 0) {
            setError(t('outsideRange'))
            return
          }
          const suffix = format === 'md' ? 'md' : (format === 'json' ? 'json' : (format === 'bundle' ? 'zip' : 'xlsx'))
          let sentName = filenameDirty && filename.trim() !== '' ? filename.trim() : undefined
          if (sentName === undefined) {
            sentName = defaultName(t('exportName'), suffix)
            setFilename(sentName)
          } else if (!/\.[a-z0-9]+$/i.test(sentName)) {
            // The picker writes exactly this name; keep the format's extension.
            sentName = `${sentName}.${suffix}`
            setFilename(sentName)
          }
          const targetFormat = format
          // Feedback appears before the picker opens, so a click never looks
          // like it did nothing while the OS dialog is loading.
          panelStatus.set(t('exportingNow'), 0, 'error', 0)
          // A native save dialog that opens behind the window looks exactly
          // like a dead button, so say something after a few quiet seconds.
          const waiting = window.setTimeout(() => {
            if (panelStatus.value.progress === 0) panelStatus.set(t('pickerHint'), 0)
          }, 8000)
          let handle
          try {
            handle = await pickSaveTarget(sentName, targetFormat)
          } finally {
            window.clearTimeout(waiting)
          }
          if (handle === null) {
            // Closing the dialog is a cancellation, not a silent crash: say so
            // briefly so a dismissed dialog cannot look like a dead button.
            const cancelled = t('exportCancelled')
            panelStatus.set(cancelled, 0)
            window.setTimeout(() => {
              if (panelStatus.value.text === cancelled) panelStatus.set('', 0)
            }, 3000)
            return
          }
          if (handle === undefined && typeof console !== 'undefined') {
            console.info('[dsh-data-export] save picker unavailable, falling back to a plain download')
          }
          setExporting(true)
          setError('')
          // Exports show a percentage instead of seconds; 0% appears the moment
          // the destination is confirmed so the click always has feedback.
          // The body arrives only after the server finished building the
          // workbook, so a percentage alone would sit at 0% for seconds. The
          // bar eases towards 90% while the request is running, then follows
          // the real byte stream (90–99%) and snaps to 100% once written.
          const started = Date.now()
          let shown = 0
          const paint = value => {
            const next = Math.max(shown, Math.min(100, Math.round(value)))
            if (next === shown && shown > 0) return
            shown = next
            panelStatus.set(t('exportingNow'), started, 'error', next)
          }
          let ticker
          const report = fraction => paint(90 + fraction * 9)
          try {
            paint(1)
            ticker = window.setInterval(() => {
              paint(Math.min(90, shown + Math.max(0.6, (90 - shown) * 0.05)))
            }, 250)
            const payload = {
              keys: inRangeKeys,
              format,
              filename: sentName,
            }
            if (format === 'xlsx') {
              // Only ticked fields travel: order is the stored slot order.
              payload.fields = Object.fromEntries(FIELD_SHEETS.map(item => [item.id,
                (fieldLayout[item.id] ?? [])
                  .filter(entry => entry.on !== false)
                  .map(entry => ({ key: entry.key, label: entry.label }))]))
              payload.sheets = FIELD_SHEETS.map(sheet => sheet.id).filter(id => sheetEnabled[id] === true)
            }
            if (format !== 'bundle') {
              payload.sessionFrom = start
              payload.sessionTo = end
              payload.from = contentStart
              payload.to = contentEnd
              if (Object.keys(turnsByKey).length > 0) payload.turns = turnsByKey
            }
            const response = await fetch('/dsh-data-export/export', {
              method: 'POST',
              headers: { 'content-type': 'application/json' },
              body: JSON.stringify(payload),
            })
            if (!response.ok) {
              let message = `HTTP ${response.status}`
              try {
                const body = await response.json()
                message = body?.error?.message ?? message
              } catch {
                // Non-JSON failures keep the status text.
              }
              throw new Error(message)
            }
            const fallback = filename !== '' ? filename : (format === 'bundle' ? 'sessions.zip' : (format === 'json' ? 'export.json' : 'token-export.xlsx'))
            const outcome = await download(response, fallback, handle, report)
            paint(100)
            // A refused handle is not a failure, but the file is not where the
            // user pointed: name the folder it actually reached.
            const doneText = outcome?.saved === 'download' ? t('savedToDownloads') : t('done')
            panelStatus.set(doneText, 0, 'success')
            window.setTimeout(() => {
              if (panelStatus.value.text === doneText) panelStatus.set('', 0)
            }, 4000)
          } catch (failure) {
            const message = `${t('exportFailed')}: ${failure instanceof Error ? failure.message : String(failure)}`
            panelStatus.set(message, 0)
            window.setTimeout(() => {
              if (panelStatus.value.text === message) panelStatus.set('', 0)
            }, 8000)
          } finally {
            if (ticker !== undefined) window.clearInterval(ticker)
            setExporting(false)
          }
        }

        const onImport = async event => {
          const file = event.target.files?.[0] ?? null
          event.target.value = ''
          if (file === null) return
          setImporting(true)
          setError('')
          setNotice('')
          try {
            const response = await fetch('/dsh-data-export/import?overwrite=0', {
              method: 'POST',
              headers: { 'content-type': 'application/zip' },
              body: await file.arrayBuffer(),
            })
            const body = await response.json().catch(() => null)
            if (!response.ok || body?.ok !== true) {
              throw new Error(body?.error?.message ?? `HTTP ${response.status}`)
            }
            setNotice(t('importDone').replace('{restored}', String(body.restored)).replace('{skipped}', String(body.skipped)))
            await loadIndex()
            await loadRows(workspaceKey, { quiet: true })
          } catch (failure) {
            setError(`${t('importFailed')}: ${failure instanceof Error ? failure.message : String(failure)}`)
          } finally {
            setImporting(false)
          }
        }

        // Refresh only the rows the user ticked; with no selection fall back to
        // reloading the whole list from cache.
        const refreshSelected = React.useCallback(async () => {
          panelStatus.set(t('readingNow'), Date.now())
          if (selected.length === 0) {
            await loadRows(workspaceKey, { quiet: true })
            panelStatus.set('', 0)
            return
          }
          setError('')
          try {
            const payload = await requestJson('/dsh-data-export/refresh', {
              method: 'POST',
              headers: { 'content-type': 'application/json' },
              body: JSON.stringify({
                keys: selected,
                from: contentRangeRef.current.from,
                to: contentRangeRef.current.to,
              }),
            })
            const updated = new Map((Array.isArray(payload.rows) ? payload.rows : []).map(row => [row.key, row]))
            setRows(current => current.map(row => updated.get(row.key) ?? row))
            setTurnData(current => {
              const next = { ...current }
              for (const key of selected) delete next[key]
              return next
            })
            const done = t('refreshDone').replace('{n}', String(updated.size))
            panelStatus.set(done, 0, 'success')
            window.setTimeout(() => {
              if (panelStatus.value.text === done) panelStatus.set('', 0)
            }, 4000)
          } catch {
            // Older host builds have no /refresh route yet: reload the list.
            panelStatus.set('', 0)
            await loadRows(workspaceKey, { quiet: true })
          }
        }, [selected, loadRows, workspaceKey, t, setRows, setTurnData, setNotice])

        // ── Column resizing / ordering ────────────────────────────────────
        const beginResize = (columnKey, event) => {
          event.preventDefault()
          event.stopPropagation()
          const startX = event.clientX
          const startWidth = widths[columnKey] ?? columnByKey.get(columnKey)?.width ?? 100
          const onMove = moveEvent => {
            const next = Math.max(56, Math.min(720, startWidth + moveEvent.clientX - startX))
            setWidths(current => ({ ...current, [columnKey]: next }))
          }
          const onUp = () => {
            document.removeEventListener('mousemove', onMove)
            document.removeEventListener('mouseup', onUp)
          }
          document.addEventListener('mousemove', onMove)
          document.addEventListener('mouseup', onUp)
        }

        const moveColumn = (columnKey, delta) => {
          setColumns(current => {
            const order = current.order.slice()
            const from = order.indexOf(columnKey)
            const to = from + delta
            if (from < 0 || to < PINNED_KEYS.length || to >= order.length) return current
            order.splice(from, 1)
            order.splice(to, 0, columnKey)
            return { ...current, order }
          })
        }

        const dropColumn = (sourceKey, targetKey) => {
          if (sourceKey === targetKey) return
          setColumns(current => {
            if (PINNED_KEYS.includes(sourceKey)) return current
            const order = current.order.filter(key => key !== sourceKey)
            const at = order.indexOf(targetKey)
            if (at < 0) return current
            order.splice(at, 0, sourceKey)
            return { ...current, order }
          })
        }

        const toggleColumn = columnKey => {
          if (PINNED_KEYS.includes(columnKey)) return
          setColumns(current => {
            const hidden = current.hidden.includes(columnKey)
              ? current.hidden.filter(key => key !== columnKey)
              : [...current.hidden, columnKey]
            return { ...current, hidden }
          })
        }

        // ── Copy / context menu ───────────────────────────────────────────
        const cellText = (row, key, isTurn, compact = false, parent = null) => {
          switch (key) {
            case 'first':
              return isTurn === true ? stampText(row.startMs) : (row.firstDate ?? '')
            case 'start':
              return isTurn === true ? stampText(row.startMs) : (row.firstDate ?? '')
            case 'last':
              return isTurn === true ? stampText(row.endMs) : (row.lastDate ?? '')
            case 'end':
              return isTurn === true ? stampText(row.endMs) : (row.lastDate ?? '')
            case 'duration':
              return durationText(row.durationMs)
            case 'title':
              return titleOf(row)
            case 'state': {
              const archived = parent !== null && parent !== undefined ? parent.archived === true : row.archived === true
              return archived ? t('archivedState') : t('activeTag')
            }
            case 'workspace':
              return (parent !== null && parent !== undefined ? parent.workspace : row.workspace) ?? ''
            case 'turns':
              // A detail row carries the real turn number; the 序号 column is
              // the table's own running number.
              return isTurn === true ? formatCount(row.turn) : formatCount(row.turns)
            case 'calls':
              return formatCount(row.calls)
            case 'input':
              return compact ? compactTokens(row.input) : formatCount(row.input)
            case 'cacheRead':
              return compact ? compactTokens(row.cacheRead) : formatCount(row.cacheRead)
            case 'cacheHit':
              return cacheHitText(row)
            case 'cacheWrite':
              return compact ? compactTokens(row.cacheWrite) : formatCount(row.cacheWrite)
            case 'output':
              return compact ? compactTokens(row.output) : formatCount(row.output)
            case 'total':
              return compact ? compactTokens(row.totalTokens) : formatCount(row.totalTokens)
            case 'costCny':
              return moneyCny(row.costCny)
            case 'costUsd':
              return moneyUsd(row.cost)
            case 'id':
              return row.id ?? ''
            default:
              return ''
          }
        }

        // Canvas measurement keeps auto-fit close to Excel; the fallback estimate
        // keeps the harness (no canvas) deterministic.
        const measureText = (() => {
          let context = null
          try {
            context = document.createElement('canvas').getContext('2d')
          } catch {
            context = null
          }
          return text => {
            const value = String(text ?? '')
            if (context !== null && typeof context.measureText === 'function') {
              try {
                context.font = '12px "Segoe UI", "Microsoft YaHei", system-ui, sans-serif'
                return context.measureText(value).width
              } catch {
                // Fall through to the estimate below.
              }
            }
            let width = 0
            for (const char of value) width += char.codePointAt(0) > 0x2e80 ? 12 : 6.6
            return width
          }
        })()

        // Double-clicking a header boundary fits the column to its widest cell,
        // mirroring Excel's auto-size behaviour.
        const autoFit = (columnKey, event) => {
          event.preventDefault()
          event.stopPropagation()
          const column = columnByKey.get(columnKey)
          if (column === undefined) return
          let widest = measureText(t(column.label)) + 38
          for (const row of visibleRows) {
            widest = Math.max(widest, measureText(cellText(row, columnKey, false)) + 38)
            if (!expanded.includes(row.key)) continue
            for (const turn of turnData[row.key] ?? []) {
              widest = Math.max(widest, measureText(cellText(turn, columnKey, true)) + 38)
            }
          }
          const next = Math.round(Math.max(56, Math.min(720, widest)))
          setWidths(current => ({ ...current, [columnKey]: next }))
        }

        const copyText = async text => {
          try {
            if (navigator.clipboard?.writeText !== undefined) {
              await navigator.clipboard.writeText(text)
              return true
            }
          } catch {
            /* fall through to the legacy path */
          }
          try {
            const area = document.createElement('textarea')
            area.value = text
            area.style.position = 'fixed'
            area.style.opacity = '0'
            document.body.appendChild(area)
            area.select()
            document.execCommand('copy')
            area.remove()
            return true
          } catch {
            return false
          }
        }

        // The sequence number gets its own leading column, so skip the table's
        // index column instead of emitting an empty duplicate.
        const copyColumns = visibleColumns.filter(column => column.key !== 'index')

        const copySelected = async () => {
          const list = pickedRows.length > 0 ? pickedRows : visibleRows
          if (list.length === 0) return
          const header = ['序号', ...copyColumns.map(column => t(column.label))].join('\t')
          const lines = list.map((row, index) => [String(index + 1), ...copyColumns.map(column => cellText(row, column.key, false))].join('\t'))
          const text = [header, ...lines].join('\n')
          if (await copyText(text)) setNotice(t('copied').replace('{n}', String(list.length)))
          else setError(t('copyFailed'))
        }

        // A detail row alone has no session title, so copying it would lose the
        // session context. Fill session-level cells from the parent row.
        const turnCopyText = (item, key) => {
          const parent = rowOf(item.parentKey)
          const promptText = typeof item.turn.prompt === 'string' ? item.turn.prompt.trim() : ''
          const prompt = promptText !== '' ? promptText : t('turnLabel').replace('{n}', String(item.turn.turn ?? ''))
          switch (key) {
            case 'title':
              return parent === null ? prompt : `${titleOf(parent)} / ${prompt}`
            case 'state':
              return parent === null ? '' : (parent.archived === true ? t('archivedState') : t('activeTag'))
            case 'workspace':
              return parent?.workspace ?? ''
            case 'id':
              return parent?.id ?? ''
            default:
              return cellText(item.turn, key, true)
          }
        }

        // Ticked detail rows win; otherwise every expanded detail row is copied.
        // Selected rows are rebuilt from cached turns so collapsing their parent
        // after ticking does not silently drop them from the clipboard.
        const copyTurns = async () => {
          let list = turnRows
          if (turnSelected.length > 0) {
            const wanted = new Set(turnSelected)
            list = []
            visibleRows.forEach(row => {
              const turns = sortTurnsBy(columns, turnData[row.key] ?? [])
              turns.forEach(turn => {
                const id = `${row.key}#${turn.turn}`
                if (wanted.has(id)) {
                  list.push({ id, parentKey: row.key, turn })
                }
              })
            })
          }
          if (list.length === 0) {
            setNotice('')
            setError(t('noTurnRows'))
            return
          }
          const header = ['序号', ...copyColumns.map(column => t(column.label))].join('\t')
          // Same numbering as the table: session number plus a per-session detail index.
          const sessionOrdinalOf = new Map(visibleRows.map((row, index) => [row.key, index + 1]))
          const seen = new Map()
          const lines = list.map(item => {
            const detailNo = (seen.get(item.parentKey) ?? 0) + 1
            seen.set(item.parentKey, detailNo)
            const sessionNo = sessionOrdinalOf.get(item.parentKey) ?? ''
            return [`${sessionNo}-${detailNo}`, ...copyColumns.map(column => turnCopyText(item, column.key))].join('\t')
          })
          const text = [header, ...lines].join('\n')
          if (await copyText(text)) {
            setError('')
            setNotice(t('copiedTurns').replace('{n}', String(list.length)))
          } else {
            setError(t('copyFailed'))
          }
        }

        const selectionText = () => {
          if (typeof window === 'undefined' || typeof window.getSelection !== 'function') return ''
          const selection = window.getSelection()
          return selection === null ? '' : String(selection.toString()).trim()
        }

        const copySelection = async () => {
          const text = selectionText()
          if (text === '') return
          if (await copyText(text)) setNotice(t('copiedText'))
          else setError(t('copyFailed'))
        }

        // Ctrl+C copies the selected rows, unless the user has selected text in
        // a cell — then the browser's native copy keeps the cell text only.
        const copyShortcut = React.useRef(null)
        copyShortcut.current = { copySelected, selectionText, hasSelection: selected.length > 0 }
        React.useEffect(() => {
          const onCopyKey = event => {
            if (!(event.ctrlKey === true || event.metaKey === true)) return
            if (event.altKey === true || event.shiftKey === true) return
            if (String(event.key).toLowerCase() !== 'c') return
            const state = copyShortcut.current
            if (state.selectionText() !== '') return
            if (!state.hasSelection) return
            event.preventDefault()
            void state.copySelected()
          }
          document.addEventListener('keydown', onCopyKey, true)
          return () => document.removeEventListener('keydown', onCopyKey, true)
        }, [])

        const openMenu = (event, key) => {
          event.preventDefault()
          // Right-clicking never rewrites the row selection: the chart and the
          // export act on whatever is ticked, and fall back to the visible rows.
          setMenu({ x: event.clientX, y: event.clientY })
          setMenuHover('')
        }

        React.useEffect(() => {
          if (menu === null) return undefined
          const close = event => {
            if (menuRef.current !== null && event.target instanceof Node && menuRef.current.contains(event.target)) return
            setMenu(null)
          }
          const closeOnScroll = () => setMenu(null)
          document.addEventListener('mousedown', close, true)
          document.addEventListener('scroll', closeOnScroll, true)
          return () => {
            document.removeEventListener('mousedown', close, true)
            document.removeEventListener('scroll', closeOnScroll, true)
          }
        }, [menu])

        // Keep the menu inside the viewport: right/bottom edges (including the
        // Windows taskbar area) must never clip the last entries.
        React.useLayoutEffect(() => {
          if (menu === null || menuRef.current === null) return
          const rect = menuRef.current.getBoundingClientRect()
          if (rect.width <= 0 || rect.height <= 0) return
          const maxX = Math.max(8, window.innerWidth - rect.width - 8)
          const maxY = Math.max(8, window.innerHeight - rect.height - 8)
          const x = Math.max(8, Math.min(menu.x, maxX))
          const y = Math.max(8, Math.min(menu.y, maxY))
          if (Math.abs(x - menu.x) < 1 && Math.abs(y - menu.y) < 1) return
          setMenu(current => (current === null ? current : { ...current, x, y }))
        }, [menu])

        // ── Cell rendering ────────────────────────────────────────────────
        const markText = (text, needle) => {
          const source = String(text ?? '')
          if (needle === '') return source
          const lower = source.toLowerCase()
          const nodes = []
          let from = 0
          let at = lower.indexOf(needle)
          let index = 0
          while (at !== -1) {
            if (at > from) nodes.push(source.slice(from, at))
            nodes.push(React.createElement('mark', {
              key: `m${index}`,
              style: { background: 'transparent', color: token.primary, fontWeight: 600 },
            }, source.slice(at, at + needle.length)))
            from = at + needle.length
            at = lower.indexOf(needle, from)
            index += 1
          }
          if (from < source.length) nodes.push(source.slice(from))
          return nodes
        }

        const needle = searchContent ? query.trim().toLowerCase() : ''

        const renderRow = (row, { isTurn = false, parentKey = '', seq = '', turnIndex = 0 } = {}) => {
          const id = isTurn === true ? `${parentKey}#${row.turn}` : row.key
          const parent = isTurn === true ? rowOf(parentKey) : null
          const checked = isTurn === true ? turnSelected.includes(id) : selected.includes(row.key)
          // A selected row is painted cell by cell with one opaque tint so the
          // frozen columns and the scrolling area never show a seam.
          const baseColor = isTurn === true ? token.fieldBg : token.cardBg
          const rowBg = checked ? 'transparent' : baseColor
          const selectedPaint = {
            backgroundColor: baseColor,
            backgroundImage: `linear-gradient(${selectedTint}, ${selectedTint})`,
          }
          const plainBg = { backgroundColor: baseColor }
          // Sticky cells stack above scrolling content, so they must be fully opaque.
          const stickyBg = checked ? selectedPaint : plainBg
          const cells = []
          cells.push(React.createElement('td', {
            key: 'pick',
            style: {
              ...COLUMN_CELL, width: PICK_WIDTH, padding: '2px 6px',
              position: 'sticky', left: 0, zIndex: 2, ...stickyBg,
            },
            onClick: event => event.stopPropagation(),
          }, isTurn === true
            ? React.createElement('input', {
                type: 'checkbox',
                checked,
                onChange: () => toggleTurn(id),
                'aria-label': t('turnLabel').replace('{n}', String(row.turn ?? '')),
              })
            : React.createElement('input', {
                type: 'checkbox',
                checked,
                onChange: () => toggle(row.key),
                'aria-label': titleOf(row),
              })))

          for (const column of visibleColumns) {
            const style = column.align === 'right'
              ? { ...numericCell, ...(column.key === 'total' ? { fontWeight: 600 } : {}) }
              : COLUMN_CELL
            const pinned = frozenLeft.has(column.key)
            const base = {
              ...style,
              width: widths[column.key] ?? column.width,
              ...(pinned ? { position: 'sticky', left: frozenLeft.get(column.key), zIndex: 2 } : {}),
              ...(pinned || checked ? stickyBg : {}),
            }
            if (column.key === 'state') {
              const archived = (isTurn === true ? parent?.archived : row.archived) === true
              // Dark themes need a stronger wash and a lighter label or the badge
              // disappears into the row; light themes keep the original pair.
              // A custom colour from the palette replaces the built-in pair.
              const defaultTint = archived
                ? (darkTheme ? 'rgba(248, 113, 113, 0.22)' : 'rgba(220, 38, 38, 0.10)')
                : (darkTheme ? 'rgba(74, 222, 128, 0.20)' : 'rgba(22, 163, 74, 0.10)')
              const defaultInk = archived
                ? (darkTheme ? '#fca5a5' : '#b42318')
                : (darkTheme ? '#86efac' : '#18794e')
              const statusTint = (archived ? palette.stateArchiveBg : palette.stateActiveBg) || defaultTint
              base.textAlign = 'center'
              // The status cell is sticky, so its paint must stay opaque: the
              // tint is layered over the row colour and never replaces it.
              base.backgroundColor = baseColor
              base.backgroundImage = checked
                ? `linear-gradient(${statusTint}, ${statusTint}), linear-gradient(${selectedTint}, ${selectedTint})`
                : `linear-gradient(${statusTint}, ${statusTint})`
              base.color = (archived ? palette.stateArchiveFg : palette.stateActiveFg) || defaultInk
              base.fontWeight = 400
            }
            if (column.key === 'index') {
              const isExpanded = isTurn === false && expanded.includes(row.key)
              const busy = turnBusy[row.key] === true
              cells.push(React.createElement('td', {
                key: column.key,
                style: { ...base, padding: '0 6px' },
                title: isTurn === false ? t('colExpand') : undefined,
              }, [
                isTurn === false
                  ? React.createElement('button', {
                      key: 'caret',
                      type: 'button',
                      'aria-label': t('colExpand'),
                      onClick: event => {
                        event.stopPropagation()
                        toggleExpand(row.key)
                      },
                      style: {
                        width: 22, height: 22, marginRight: 6, padding: 0, border: 'none',
                        background: 'transparent', color: token.secondary, cursor: 'pointer', fontSize: 14,
                        fontFamily: 'inherit', lineHeight: '22px',
                      },
                    }, busy ? '…' : (isExpanded ? '\u25be' : '\u25b8'))
                  : null,
                React.createElement('span', { key: 'value' }, seq),
              ]))
              continue
            }
            if (column.key === 'title') {
              const promptText = isTurn === true && typeof row.prompt === 'string' ? row.prompt.trim() : ''
              const titleText = isTurn === true
                ? (promptText !== '' ? promptText : t('turnLabel').replace('{n}', String(row.turn ?? '')))
                : titleOf(row)
              const match = isTurn === false ? (matchesByKey.get(row.key) ?? null) : null
              cells.push(React.createElement('td', {
                key: column.key,
                title: isTurn === true ? (promptText !== '' ? promptText : (row.models || '')) : titleOf(row),
                style: { ...base, paddingLeft: isTurn === true ? 20 : undefined },
              }, [
                React.createElement('span', {
                  key: 'text',
                  style: { color: isTurn === true ? token.secondary : token.label },
                }, isTurn === true && needle !== ''
                  ? markText(`${titleText}${row.snippet ? ` · ${row.snippet.slice(0, 60)}` : ''}`, needle)
                  : titleText),
                isTurn === false && row.archived === true
                  ? React.createElement('span', {
                      key: 'archived',
                      style: {
                        marginLeft: 6, padding: '0 5px', borderRadius: 4, fontSize: 10,
                        border: `1px solid ${token.border}`, color: token.tertiary, background: token.fieldBg,
                      },
                    }, t('archivedTag'))
                  : null,
                isTurn === false && duplicates.has(row.key)
                  ? React.createElement('span', {
                      key: 'dup',
                      style: {
                        marginLeft: 6, padding: '0 5px', borderRadius: 4, fontSize: 10,
                        border: `1px solid ${token.border}`, color: token.tertiary,
                      },
                    }, t('duplicate'))
                  : null,
                isTurn === false && match !== null && (match.contentHits ?? 0) > 0
                  ? React.createElement('span', {
                      key: 'hit',
                      style: {
                        marginLeft: 6, padding: '0 5px', borderRadius: 4, fontSize: 10,
                        background: 'transparent', color: token.primary, border: `1px solid ${token.primary}`,
                      },
                    }, t('matchBadge').replace('{n}', String(match.contentHits)))
                  : null,
              ]))
              continue
            }
            const exactTokens = TOKEN_KEYS.includes(column.key) && typeof row[TOKEN_FIELD[column.key]] === 'number'
              ? formatCount(row[TOKEN_FIELD[column.key]])
              : undefined
            cells.push(React.createElement('td', {
              key: column.key,
              className: column.key === 'state' ? 'dsxe-state' : undefined,
              title: column.key === 'costCny' && typeof row.cost === 'number'
                ? `$${row.cost.toFixed(6)}`
                : exactTokens,
              style: { ...base },
            }, cellText(row, column.key, isTurn, true, parent)))
          }

          return React.createElement('tr', {
            key: id,
            className: `dsxe-row${checked ? ' dsxe-sel' : ''}`,
            title: isTurn === true ? undefined : t('rowHint'),
            onClick: isTurn === true ? event => onTurnClick(id, event) : event => onRowClick(row.key, event),
            onDoubleClick: isTurn === true ? undefined : event => onRowDoubleClick(row.key, event),
            onMouseDown: isTurn === true ? event => onTurnMouseDown(id, event) : event => onRowMouseDown(row.key, event),
            onMouseEnter: isTurn === true ? event => onTurnMouseEnter(id, event) : event => onRowMouseEnter(row.key, event),
            onContextMenu: event => openMenu(event, isTurn === true ? parentKey : row.key),
            style: {
              cursor: 'pointer',
              background: rowBg,
            },
          }, cells)
        }

        const cycleSort = key => setColumns(current => {
          if (current.sortKey !== key) return { ...current, sortKey: key, sortDir: 'asc' }
          if (current.sortDir === 'asc') return { ...current, sortDir: 'desc' }
          return { ...current, sortKey: '', sortDir: 'asc' }
        })

        // Header checkbox state follows what the current filters show.
        const invertVisible = () => {
          const keys = new Set(visibleRows.map(row => row.key))
          const current = selectedRef.current
          const removed = current.filter(key => keys.has(key))
          const added = visibleRows.filter(row => !current.includes(row.key)).map(row => row.key)
          setSelected([...current.filter(key => !keys.has(key)), ...added])
          dropDetailsOf(removed)
          seedLoadedDetails(added)
        }

        const allVisibleSelected = visibleRows.length > 0 && visibleRows.every(row => selected.includes(row.key))
        const someVisibleSelected = !allVisibleSelected && visibleRows.some(row => selected.includes(row.key))
        const toggleVisible = () => {
          const keys = visibleRows.map(row => row.key)
          const current = selectedRef.current
          const allOn = keys.length > 0 && keys.every(key => current.includes(key))
          if (allOn) {
            setSelected(current.filter(key => !keys.includes(key)))
            dropDetailsOf(keys)
          } else {
            const missing = keys.filter(key => !current.includes(key))
            setSelected([...new Set([...current, ...keys])])
            seedLoadedDetails(missing)
          }
        }

        const headCells = []
        headCells.push(React.createElement('th', {
          key: 'pick',
          style: { ...columnHead, width: PICK_WIDTH, padding: '2px 6px', left: 0, zIndex: 4 },
        }, React.createElement('input', {
          type: 'checkbox',
          checked: allVisibleSelected,
          ref: node => {
            if (node !== null) node.indeterminate = someVisibleSelected
          },
          onChange: toggleVisible,
          'aria-label': t('selectAll'),
        })))

        for (const column of visibleColumns) {
          const pinned = frozenLeft.has(column.key)
          const sorted = column.sortKey !== undefined && columns.sortKey === column.sortKey
          const arrow = sorted ? (columns.sortDir === 'desc' ? ' \u25bc' : ' \u25b2') : ''
          headCells.push(React.createElement('th', {
            key: column.key,
            style: {
              ...columnHead,
              width: widths[column.key] ?? column.width,
              textAlign: column.key === 'state' ? 'center' : (column.align === 'right' ? 'right' : 'left'),
              position: 'sticky',
              top: 0,
              left: pinned ? frozenLeft.get(column.key) : undefined,
              zIndex: pinned ? 5 : 3,
              userSelect: 'none',
              ...(sorted
                ? { backgroundImage: `linear-gradient(${HEAD_OVERLAY_SORTED}, ${HEAD_OVERLAY_SORTED})` }
                : {}),
            },
          }, [
            // Only the title itself sorts, so clicking empty header space does nothing.
            React.createElement('span', {
              key: 'label',
              onClick: column.sortKey === undefined ? undefined : event => {
                if (event.detail > 1) return
                cycleSort(column.sortKey)
              },
              title: column.sortKey === undefined ? undefined : t('sortHint'),
              style: {
                display: 'inline-block', maxWidth: '100%', overflow: 'hidden', textOverflow: 'ellipsis',
                cursor: column.sortKey === undefined ? 'default' : 'pointer',
              },
            }, `${t(column.label)}${arrow}`),
            React.createElement('span', {
              key: 'grip',
              onMouseDown: event => beginResize(column.key, event),
              onClick: event => event.stopPropagation(),
              onDoubleClick: event => autoFit(column.key, event),
              title: t('fitHint'),
              style: {
                position: 'absolute', top: 0, right: -3, width: 6, height: '100%',
                cursor: 'col-resize', userSelect: 'none', zIndex: 6,
              },
            }),
          ]))
        }

        const bodyNodes = []
        // The 序号 column is a plain running number over the rendered table:
        // session rows and their detail rows share one sequence.
        // Sessions are numbered 1..N by their place in the filtered list and each
        // expanded detail is numbered under its session (5-1, 5-2); the real turn
        // number stays in the 「轮数」 column.
        let sessionOrdinal = 0
        const turnFilter = key => {
          const match = matchesByKey.get(key) ?? null
          if (match === null || needle === '') return null
          const turns = new Set((match.matches ?? []).map(item => item.turn).filter(turn => typeof turn === 'number'))
          return turns.size > 0 ? turns : null
        }

        visibleRows.forEach(row => {
          sessionOrdinal += 1
          bodyNodes.push(renderRow(row, { seq: String(sessionOrdinal) }))
          if (!expanded.includes(row.key)) return
          const turns = sortTurnsBy(columns, turnData[row.key] ?? [])
          if (turns.length === 0) {
            bodyNodes.push(React.createElement('tr', { key: `${row.key}#loading` },
              React.createElement('td', {
                colSpan: visibleColumns.length + 1,
                style: { ...COLUMN_CELL, color: token.tertiary, paddingLeft: 30 },
              }, t('loadingTurns'))))
            return
          }
          const contentFromMs = isoToMs(contentStart, false)
          const contentToMs = isoToMs(contentEnd, true)
          const dated = turns.filter(turn => {
            if (contentFromMs === null && contentToMs === null) return true
            const at = typeof turn.startMs === 'number' ? turn.startMs : 0
            // Logs without a turn start time cannot be judged: keep them.
            if (at <= 0) return true
            return (contentFromMs === null || at >= contentFromMs) && (contentToMs === null || at <= contentToMs)
          })
          if (dated.length === 0) {
            bodyNodes.push(React.createElement('tr', { key: `${row.key}#norange` },
              React.createElement('td', {
                colSpan: visibleColumns.length + 1,
                style: { ...COLUMN_CELL, color: token.tertiary, paddingLeft: 30 },
              }, t('noTurnsInRange'))))
            return
          }
          const filter = turnFilter(row.key)
          const shown = filter === null ? dated : dated.filter(turn => filter.has(turn.turn))
          shown.forEach((turn, turnIndex) => {
            bodyNodes.push(renderRow(turn, {
              isTurn: true,
              parentKey: row.key,
              seq: `${sessionOrdinal}-${turnIndex + 1}`,
              turnIndex,
            }))
          })
        })

        const emptyText = rows.length === 0
          ? (rowsPhase === 'loading' ? t('loadingSessions') : t('noSession'))
          : (searchState.phase === 'searching' ? t('searching') : t('noMatch'))

        // Keep exactly twenty row slots so the sticky totals row stays glued to
        // the bottom of the viewport while the list is shorter than a page.
        const bodyContent = bodyNodes.length === 0
          ? [React.createElement('tr', { key: 'empty' }, React.createElement('td', {
              colSpan: visibleColumns.length + 1,
              style: { ...COLUMN_CELL, color: token.tertiary, padding: '14px 12px' },
            }, emptyText))]
          : bodyNodes
        const filler = []
        for (let index = bodyContent.length; index < 20; index += 1) {
          filler.push(React.createElement('tr', { key: `filler-${index}` }, React.createElement('td', {
            colSpan: visibleColumns.length + 1,
            style: { height: ROW_HEIGHT, padding: 0 },
          })))
        }

        const colgroup = React.createElement('colgroup', null, [
          React.createElement('col', { key: 'pick', style: { width: PICK_WIDTH } }),
          ...visibleColumns.map(column => React.createElement('col', {
            key: column.key,
            style: { width: widths[column.key] ?? column.width },
          })),
        ])

        const footCells = []
        footCells.push(React.createElement('td', {
          key: 'pick',
          style: { ...COLUMN_CELL, width: PICK_WIDTH, position: 'sticky', left: 0, bottom: 0, zIndex: 3, background: token.fieldBg },
        }))
        for (const column of visibleColumns) {
          const pinned = frozenLeft.has(column.key)
          let value = ''
          const dash = number => (number > 0 ? null : '-')
          if (column.key === 'index') value = t('totals')
          else if (column.key === 'duration') value = dash(footer.duration) ?? (durationText(footer.duration) || '-')
          else if (column.key === 'turns') value = dash(footer.turns) ?? formatCount(footer.turns)
          else if (column.key === 'calls') value = dash(footer.calls) ?? formatCount(footer.calls)
          else if (column.key === 'input') value = dash(footer.input) ?? compactTokens(footer.input)
          else if (column.key === 'cacheRead') value = dash(footer.cacheRead) ?? compactTokens(footer.cacheRead)
          else if (column.key === 'cacheHit') value = cacheHitText(footer)
          else if (column.key === 'cacheWrite') value = dash(footer.cacheWrite) ?? compactTokens(footer.cacheWrite)
          else if (column.key === 'output') value = dash(footer.output) ?? compactTokens(footer.output)
          else if (column.key === 'total') value = dash(footer.total) ?? compactTokens(footer.total)
          else if (column.key === 'costCny') value = moneyCny(footer.costCny)
          else if (column.key === 'costUsd') value = moneyUsd(footer.cost)
          footCells.push(React.createElement('td', {
            key: column.key,
            style: {
              ...(column.align === 'right' ? numericCell : COLUMN_CELL),
              position: 'sticky',
              bottom: 0,
              left: pinned ? frozenLeft.get(column.key) : undefined,
              zIndex: pinned ? 4 : 3,
              background: token.fieldBg,
              fontWeight: column.key === 'index' ? 600 : 500,
              color: column.key === 'index' ? token.secondary : token.label,
            },
          }, value))
        }

        const table = React.createElement('div', {
          key: 'table',
          tabIndex: 0,
          onKeyDown: event => {
            if ((event.ctrlKey === true || event.metaKey === true) && event.key === 'c') {
              event.preventDefault()
              void copySelected()
            }
          },
          onContextMenu: event => openMenu(event),
          style: {
            width: '100%',
            flex: '1 1 auto',
            minHeight: 200,
            maxHeight: 'none',
            overflow: 'auto',
            border: `1px solid ${token.border}`,
            borderRadius: 10,
            background: token.cardBg,
            outline: 'none',
          },
        }, React.createElement('table', {
          style: {
            borderCollapse: 'separate',
            borderSpacing: 0,
            width: totalWidth,
            tableLayout: 'fixed',
          },
        }, [
          colgroup,
          React.createElement('thead', { key: 'head' }, React.createElement('tr', null, headCells)),
          React.createElement('tbody', { key: 'body' }, bodyContent.concat(filler)),
          React.createElement('tfoot', { key: 'foot' }, React.createElement('tr', null, footCells)),
        ]))

        const columnDialog = configOpen === true
          ? React.createElement('div', {
              key: 'columns',
              style: {
                position: 'absolute', inset: 0, zIndex: 55, display: 'flex',
                alignItems: 'center', justifyContent: 'center', background: token.scrim, borderRadius: 14,
              },
              onMouseDown: event => {
                if (event.target === event.currentTarget) setConfigOpen(false)
              },
            }, React.createElement('div', {
              style: {
                width: 420, maxHeight: '70vh', overflow: 'auto', padding: 14, borderRadius: 12,
                border: `1px solid ${token.border}`, background: token.cardBg,
                boxShadow: '0 24px 64px rgba(0, 0, 0, 0.28)',
                display: 'flex', flexDirection: 'column', gap: 8,
              },
            }, [
              React.createElement('div', { key: 'bar', style: { display: 'flex', justifyContent: 'space-between', alignItems: 'center' } }, [
                React.createElement('span', { key: 'title', style: { fontSize: 13, fontWeight: 600 } }, t('columnsTitle')),
                React.createElement('button', {
                  key: 'close', type: 'button', 'aria-label': t('close'), title: t('close'),
                  onClick: () => setConfigOpen(false),
                  style: { ...smallButtonStyle, border: 'none', fontSize: 16, height: 24, padding: 0, width: 24 },
                }, '×'),
              ]),
              React.createElement('div', { key: 'hint', style: { fontSize: 11, color: token.tertiary } }, t('columnsHint')),
              React.createElement('div', { key: 'freeze', style: { display: 'flex', alignItems: 'center', gap: 8, fontSize: 12 } }, [
                React.createElement('span', { key: 'label', style: { color: token.secondary, minWidth: 60 } }, t('freezeUntil')),
                React.createElement('select', {
                  key: 'select',
                  value: columns.freezeUntil,
                  style: { ...fieldStyle, flex: '1 1 auto', height: 28 },
                  onChange: event => setColumns(current => ({ ...current, freezeUntil: event.target.value })),
                }, [
                  React.createElement('option', { key: '__none', value: '' }, t('freezeNone')),
                  ...columns.order
                    .filter(key => !PINNED_KEYS.includes(key))
                    .map(key => React.createElement('option', { key, value: key }, t(columnByKey.get(key)?.label ?? key))),
                ]),
              ]),
              React.createElement('div', { key: 'sortrow', style: { display: 'flex', alignItems: 'center', gap: 8, fontSize: 12 } }, [
                React.createElement('span', { key: 'label', style: { color: token.secondary, minWidth: 60 } }, t('sortBy')),
                React.createElement('select', {
                  key: 'select',
                  value: columns.sortKey,
                  style: { ...fieldStyle, flex: '1 1 auto', height: 28 },
                  onChange: event => setColumns(current => ({
                    ...current,
                    sortKey: event.target.value,
                    sortDir: current.sortDir === 'desc' ? 'desc' : 'asc',
                  })),
                }, [
                  React.createElement('option', { key: 'none', value: '' }, t('sortNone')),
                  ...COLUMNS
                    .filter(column => column.sortKey !== undefined)
                    .map(column => React.createElement('option', { key: column.key, value: column.sortKey }, t(column.label))),
                ]),
                React.createElement('button', {
                  key: 'dir', type: 'button', style: { ...smallButtonStyle, height: 26 },
                  onClick: () => setColumns(current => ({ ...current, sortDir: current.sortDir === 'desc' ? 'asc' : 'desc' })),
                }, columns.sortDir === 'desc' ? '\u2193' : '\u2191'),
              ]),
              React.createElement('label', {
                key: 'sortturns',
                style: { display: 'flex', alignItems: 'center', gap: 8, fontSize: 12, color: token.secondary },
                title: t('sortTurnsHint'),
              }, [
                React.createElement('input', {
                  key: 'box', type: 'checkbox', checked: columns.sortTurns === true,
                  onChange: event => setColumns(current => ({ ...current, sortTurns: event.target.checked })),
                }),
                React.createElement('span', { key: 'text' }, t('sortTurns')),
              ]),
              ...columns.order.map((key, index) => {
                const column = columnByKey.get(key)
                if (column === undefined) return null
                const pinnedColumn = PINNED_KEYS.includes(key)
                return React.createElement('div', {
                  key,
                  draggable: !pinnedColumn,
                  onDragStart: event => {
                    event.dataTransfer?.setData('text/plain', key)
                  },
                  onDragOver: event => event.preventDefault(),
                  onDrop: event => {
                    event.preventDefault()
                    const source = event.dataTransfer?.getData('text/plain')
                    if (typeof source === 'string' && source !== '') dropColumn(source, key)
                  },
                  style: {
                    display: 'flex', alignItems: 'center', gap: 8, fontSize: 12, color: token.label,
                    padding: '3px 6px', borderRadius: 6, background: token.fieldBg,
                    cursor: pinnedColumn ? 'default' : 'grab',
                  },
                }, [
                  React.createElement('span', { key: 'handle', style: { color: token.tertiary, width: 10 } }, pinnedColumn ? '' : '⋮⋮'),
                  React.createElement('input', {
                    key: 'box', type: 'checkbox', checked: !columns.hidden.includes(key),
                    disabled: pinnedColumn, onChange: () => toggleColumn(key),
                  }),
                  React.createElement('span', { key: 'name', style: { flex: '1 1 auto' } }, t(column.label)),
                  React.createElement('button', {
                    key: 'up', type: 'button', style: { ...smallButtonStyle, height: 22, padding: '0 6px' },
                    disabled: pinnedColumn || index <= PINNED_KEYS.length, onClick: () => moveColumn(key, -1),
                  }, '\u2191'),
                  React.createElement('button', {
                    key: 'down', type: 'button', style: { ...smallButtonStyle, height: 22, padding: '0 6px' },
                    disabled: pinnedColumn || index === columns.order.length - 1, onClick: () => moveColumn(key, 1),
                  }, '\u2193'),
                ])
              }),
              React.createElement('button', {
                key: 'reset', type: 'button', style: { ...smallButtonStyle, alignSelf: 'flex-start' },
                onClick: () => setColumns(defaultColumnState()),
              }, t('resetColumns')),
            ]))
          : null

        const contextMenu = menu === null ? null : React.createElement('div', {
          key: 'menu',
          ref: menuRef,
          style: {
            position: 'fixed', left: menu.x, top: menu.y, zIndex: 80, minWidth: 168,
            maxWidth: 'calc(100vw - 16px)', maxHeight: 'calc(100vh - 16px)', overflowY: 'auto',
            padding: 4, borderRadius: 8, border: `1px solid ${token.border}`, background: token.cardBg,
            boxShadow: '0 12px 28px rgba(0, 0, 0, 0.24)', display: 'flex', flexDirection: 'column',
          },
          onMouseDown: event => event.stopPropagation(),
          onMouseLeave: () => setMenuHover(''),
        }, [
          ['menuAll', () => { toggleVisible(); setMenu(null) }, false],
          ['menuInvert', () => { invertVisible(); setMenu(null) }, false],
          ['menuExpand', () => { expandSelectedOrAll(); setMenu(null) }, visibleRows.length === 0],
          ['menuCollapse', () => { collapseSelectedOrAll(); setMenu(null) }, expanded.length === 0],
          ['menuCollapseOthers', () => { collapseOthers(); setMenu(null) }, selected.length === 0],
          ['menuClearAll', () => { clearSelection(); setMenu(null) }, selected.length === 0 && turnSelected.length === 0],
          ['menuCopy', () => { void copySelected(); setMenu(null) }, selected.length === 0],
          ['menuCopyTurns', () => { void copyTurns(); setMenu(null) }, turnSelected.length === 0 && turnRows.length === 0],
          ['menuCopyText', () => { void copySelection(); setMenu(null) }, selectionText() === ''],
          ['menuRefresh', () => { setMenu(null); void refreshSelected() }, selected.length === 0],
          ['menuRefreshAll', () => { setMenu(null); void loadRows(workspaceKey, { quiet: true }) }, false],
          ['menuChartRows', () => { setChartMode('rows'); setMenu(null) }, visibleRows.length === 0],
          ['menuChartDetails', () => { setChartMode('details'); setMenu(null) }, turnSelected.length === 0],
          ['menuExport', () => { void onExport(); setMenu(null) }, !canExport],
          ['menuColumns', () => { setConfigOpen(true); setMenu(null) }, false],
        ].map(([label, action, disabled]) => {
          const hovered = disabled !== true && menuHover === label
          return React.createElement('button', {
            key: label,
            type: 'button',
            disabled,
            onClick: action,
            onMouseEnter: () => {
              if (disabled !== true) setMenuHover(label)
            },
            onMouseLeave: () => setMenuHover(current => (current === label ? '' : current)),
            style: {
              ...smallButtonStyle, border: 'none', textAlign: 'left', height: 28, borderRadius: 6,
              background: hovered ? token.hover : 'transparent',
              color: disabled ? token.tertiary : (hovered ? token.primary : token.label),
              cursor: disabled ? 'default' : 'pointer', opacity: disabled ? 0.55 : 1,
              transition: 'background-color 120ms ease, color 120ms ease',
            },
          }, t(label))
        }))

        // 工作空间 (the directory path) is the only workspace picker; the
        // session list follows whichever workspace maps to that path.
        const selectorRow = React.createElement('div', { style: { ...rowStyle, flexWrap: 'nowrap', gap: 8 } }, [
          React.createElement('span', { key: 'clabel', style: FORM_LABEL }, t('scopeLabel')),
          React.createElement('select', {
            key: 'scope',
            value: scope,
            'aria-label': t('scopeHint'),
            title: t('scopeHint'),
            style: { ...fieldStyle, flex: '0 0 128px', minWidth: 128 },
            onChange: event => setScope(event.target.value),
          }, [t('scopeAll'), t('scopeActive'), t('scopeArchived')].map((label, index) =>
            React.createElement('option', { key: label, value: ['all', 'active', 'archived'][index] }, label))),
          React.createElement('span', { key: 'plabel', style: FORM_LABEL }, t('path')),
          React.createElement('select', {
            key: 'path',
            value: pathKey,
            'aria-label': t('path'),
            title: pathKey === '' ? t('allPaths') : pathKey,
            style: { ...fieldStyle, flex: '1 1 320px', minWidth: 0 },
            onChange: event => {
              const next = event.target.value
              setPathKey(next)
              if (next === '') {
                setWorkspaceKey('all')
              } else {
                const first = workspaces.find(item => item.cwd === next)
                if (first !== undefined) setWorkspaceKey(first.key)
              }
            },
          }, [
            React.createElement('option', { key: 'all-paths', value: '', title: '' }, t('allPaths')),
            ...(pathOptions.length === 0
              ? [React.createElement('option', { key: 'none', value: '', disabled: true }, phase === 'loading' ? t('loadingIndex') : t('noWorkspace'))]
              : pathOptions.map(item => React.createElement('option', { key: item, value: item, title: item }, item))),
          ]),
        ])

        // One compact row: the session window gates whole sessions, the
        // conversation window gates the turns inside them.
        const filterRow = React.createElement('div', {
          style: { ...rowStyle, flexWrap: 'wrap', alignItems: 'center' },
        }, [
          React.createElement('span', { key: 'slabel', style: FORM_LABEL }, t('sessionRange')),
          React.createElement(DateRangeField, {
            key: 'session',
            width: 320,
            t,
            from: start,
            to: end,
            onChange: onSessionRange,
          }),
          React.createElement('span', {
            key: 'clabel', style: { ...FORM_LABEL, marginLeft: 8 },
          }, t('contentRange')),
          React.createElement(DateRangeField, {
            key: 'content',
            width: 320,
            t,
            from: contentStart,
            to: contentEnd,
            onChange: onContentRange,
          }),
          format === 'bundle'
            ? React.createElement('span', { key: 'bundlehint', style: { fontSize: 11, color: token.tertiary } }, t('formatBundle'))
            : React.createElement('span', {
                key: 'rangehint', style: { fontSize: 11, color: token.tertiary, whiteSpace: 'nowrap' },
              }, t('contentRangeHint')),
        ])

        const nameRow = React.createElement('div', { style: { ...rowStyle, flexWrap: 'wrap' } }, [
          React.createElement('span', { key: 'flabel', style: FORM_LABEL }, t('filename')),
          React.createElement('span', {
            key: 'namewrap',
            style: { position: 'relative', display: 'inline-flex', flex: '1 1 280px', minWidth: 0 },
          }, [
            React.createElement('input', {
              key: 'name', value: filename, placeholder: t('filename'),
              style: { ...fieldStyle, width: '100%', paddingRight: 26 },
              onChange: event => {
                setFilename(event.target.value)
                setFilenameDirty(true)
              },
            }),
            filename !== ''
              ? React.createElement('span', {
                  key: 'clear',
                  role: 'button',
                  title: t('clear'),
                  'aria-label': t('clear'),
                  onClick: () => { setFilename(''); setFilenameDirty(true) },
                  style: {
                    position: 'absolute', right: 6, top: '50%', transform: 'translateY(-50%)',
                    display: 'inline-flex', alignItems: 'center', justifyContent: 'center',
                    width: 16, height: 16, borderRadius: 999, cursor: 'pointer',
                    color: token.tertiary, fontSize: 13, lineHeight: 1,
                  },
                }, '\u00d7')
              : null,
          ]),
          React.createElement('select', {
            key: 'format',
            value: format,
            style: { ...fieldStyle, flex: '0 1 220px' },
            onChange: event => setFormat(event.target.value),
          }, [
            React.createElement('option', { key: 'xlsx', value: 'xlsx' }, t('formatXlsx')),
            React.createElement('option', { key: 'md', value: 'md' }, t('formatMd')),
            React.createElement('option', { key: 'json', value: 'json' }, t('formatJson')),
            React.createElement('option', { key: 'bundle', value: 'bundle' }, t('formatBundle')),
          ]),
          React.createElement('button', {
            key: 'export',
            type: 'button',
            disabled: !canExport,
            onClick: onExport,
            style: {
              height: 32, padding: '0 22px', borderRadius: 8, border: 'none',
              background: canExport ? token.primary : token.hover,
              color: canExport ? token.primaryFg : token.tertiary,
              fontSize: 13, cursor: canExport ? 'pointer' : 'default', fontFamily: 'inherit',
            },
          }, exporting ? t('exporting') : t('export')),
          React.createElement('button', {
            key: 'fields',
            type: 'button',
            title: t('fieldsTitle'),
            'aria-label': t('fieldsTitle'),
            onClick: () => setFieldsOpen(true),
            style: { ...fieldBtnStyle, width: 32, height: 32, padding: 0, display: 'inline-flex', alignItems: 'center', justifyContent: 'center' },
          }, React.createElement('svg', {
            key: 'gear', width: 16, height: 16, viewBox: '0 0 24 24', fill: 'none',
            stroke: 'currentColor', strokeWidth: 1.8, strokeLinecap: 'round', strokeLinejoin: 'round',
            'aria-hidden': 'true',
          }, [
            React.createElement('circle', { key: 'c', cx: 12, cy: 12, r: 3.2 }),
            React.createElement('path', {
              key: 'p',
              d: 'M19.4 15a1.7 1.7 0 0 0 .34 1.87l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06A1.7 1.7 0 0 0 15 19.4a1.7 1.7 0 0 0-1 1.55V21a2 2 0 1 1-4 0v-.09A1.7 1.7 0 0 0 9 19.4a1.7 1.7 0 0 0-1.87.34l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06A1.7 1.7 0 0 0 4.6 15a1.7 1.7 0 0 0-1.55-1H3a2 2 0 1 1 0-4h.09A1.7 1.7 0 0 0 4.6 9a1.7 1.7 0 0 0-.34-1.87l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06A1.7 1.7 0 0 0 9 4.6a1.7 1.7 0 0 0 1-1.55V3a2 2 0 1 1 4 0v.09A1.7 1.7 0 0 0 15 4.6a1.7 1.7 0 0 0 1.87-.34l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06A1.7 1.7 0 0 0 19.4 9c.14.63.7 1.09 1.35 1.09H21a2 2 0 1 1 0 4h-.09a1.7 1.7 0 0 0-1.51 1Z',
            }),
          ])),
          selected.length === 0
            ? React.createElement('span', { key: 'none', style: { fontSize: 12, color: token.tertiary } }, t('noSelection'))
            : null,
          selected.length > 0 && format === 'xlsx' && rangeInvalid
            ? React.createElement('span', { key: 'invalid', style: { fontSize: 12, color: token.error } }, t('badRange'))
            : null,
        ])

        const toolsRow = React.createElement('div', { style: { ...rowStyle, flexWrap: 'wrap' } }, [
          React.createElement('span', { key: 'qlabel', style: FORM_LABEL }, t('keyword')),
          React.createElement('span', {
            key: 'qwrap',
            style: { position: 'relative', display: 'inline-flex', flex: '1 1 220px', minWidth: 0 },
          }, [
            React.createElement('input', {
              key: 'q', value: query, placeholder: t('searchPlaceholder'),
              style: { ...fieldStyle, width: '100%', paddingRight: 26 },
              onChange: event => setQuery(event.target.value),
            }),
            query !== ''
              ? React.createElement('span', {
                  key: 'clear',
                  role: 'button',
                  title: t('clear'),
                  'aria-label': t('clear'),
                  onClick: () => setQuery(''),
                  style: {
                    position: 'absolute', right: 6, top: '50%', transform: 'translateY(-50%)',
                    display: 'inline-flex', alignItems: 'center', justifyContent: 'center',
                    width: 16, height: 16, borderRadius: 999, cursor: 'pointer',
                    color: token.tertiary, fontSize: 13, lineHeight: 1,
                  },
                }, '\u00d7')
              : null,
          ]),
          React.createElement('label', { key: 'content', style: { display: 'flex', alignItems: 'center', gap: 6, ...FORM_LABEL, whiteSpace: 'normal' } }, [
            React.createElement('input', {
              key: 'box', type: 'checkbox', checked: searchContent,
              onChange: event => setSearchContent(event.target.checked),
            }),
            React.createElement('span', { key: 'text' }, t('searchContent')),
          ]),
          React.createElement('label', { key: 'empty', style: { display: 'flex', alignItems: 'center', gap: 6, ...FORM_LABEL, whiteSpace: 'normal' } }, [
            React.createElement('input', {
              key: 'box', type: 'checkbox', checked: showEmpty,
              onChange: event => setShowEmpty(event.target.checked),
            }),
            React.createElement('span', { key: 'text' }, t('showEmpty')),
          ]),
          React.createElement('button', {
            key: 'listfold', type: 'button', style: smallButtonStyle,
            title: t('foldListHint'),
            disabled: expanded.length === 0,
            onClick: () => setExpanded([]),
          }, t('foldList')),
          React.createElement('button', {
            key: 'chart', type: 'button', style: smallButtonStyle,
            disabled: visibleRows.length === 0,
            onClick: () => setChartMode('rows'),
          }, t('menuChart')),
          React.createElement('button', {
            key: 'columns', type: 'button', style: smallButtonStyle, onClick: () => setConfigOpen(true),
          }, t('columns')),
          React.createElement('button', {
            key: 'refresh', type: 'button', style: smallButtonStyle,
            onClick: () => void refreshSelected(),
          }, t('refresh')),
          React.createElement('span', { key: 'count', style: { fontSize: 12, color: token.tertiary } },
            `${t('selectedCount')} ${selected.length} / ${visibleRows.length}`
            + (turnSelected.length > 0 ? ` · ${t('turnSelectedCount')} ${turnSelected.length}` : '')),
          emptyKeys.length > 0
            ? React.createElement('span', { key: 'hidden', style: { fontSize: 12, color: token.tertiary } },
                `${t('hiddenEmpty')} ${emptyKeys.length}`)
            : null,
          searchState.phase === 'searching'
            ? React.createElement('span', { key: 'searching', style: { fontSize: 12, color: token.tertiary } }, t('searching'))
            : null,
          searchState.partial
            ? React.createElement('span', { key: 'partial', style: { fontSize: 12, color: token.error } }, t('searchPartial'))
            : null,
        ])

        const infoLine = pickedRows.length === 0
          ? null
          : React.createElement('div', {
              style: {
                display: 'flex', flexWrap: 'wrap', gap: 18,
                padding: '8px 12px', borderRadius: 10,
                background: token.cardBg, border: `1px solid ${token.border}`,
                fontSize: 12, color: token.secondary, fontWeight: 500,
              },
            }, [
              React.createElement('span', { key: 'span' }, [
                `${t('sessionRange')}：`,
                React.createElement('span', { key: 'range', style: { color: token.error } },
                  `${start || '不限'} ～ ${end || '不限'}`),
              ]),
              React.createElement('span', { key: 'turns' }, `${t('colTurns')}：${formatCount(turnsTotal)}`),
              React.createElement('span', { key: 'duration' }, `${t('colDuration')}：${durationLabel}`),
              React.createElement('span', { key: 'calls' }, `${t('colCalls')}：${formatCount(callsTotal)}`),
              React.createElement('span', { key: 'input' }, `${t('colInput')}：${compactTokens(inputTotal)}`),
              React.createElement('span', { key: 'cacheRead' }, `${t('colCacheRead')}：${compactTokens(cacheReadTotal)}`),
              cacheWriteTotal > 0
                ? React.createElement('span', { key: 'cacheWrite' }, `${t('colCacheWrite')}：${compactTokens(cacheWriteTotal)}`)
                : null,
              React.createElement('span', { key: 'output' }, `${t('colOutput')}：${compactTokens(outputTotal)}`),
              React.createElement('span', { key: 'total', style: { color: token.label } }, `${t('colTotal')}：${compactTokens(tokensTotal)}`),
              React.createElement('span', { key: 'cost', style: { color: token.label } }, `${t('estimated')}：${moneyCnyShort(cnyTotal)} / ${moneyUsdShort(costTotal)}`),
            ])

        return React.createElement('div', {
          style: {
            position: 'relative',
            display: 'flex', flexDirection: 'column', gap: 8, padding: '10px 16px 14px',
            minWidth: 0, minHeight: 0, flex: '1 1 auto', color: token.label,
          },
        }, [
          collapsed ? null : selectorRow,
          collapsed ? null : filterRow,
          nameRow,
          toolsRow,
          table,
          React.createElement('div', { key: 'foot', style: { ...rowStyle, justifyContent: 'space-between' } }, [
            React.createElement('span', { key: 'hint', style: { fontSize: 11, color: token.tertiary } }, t('rowHint')),
            infoLine,
          ]),
          columnDialog,
          fieldsOpen === true
            ? React.createElement(FieldSettingsDialog, {
                key: 'fields',
                layout: fieldLayout,
                onChange: setFieldLayout,
                enabled: sheetEnabled,
                onEnabled: setSheetEnabled,
                onClose: () => setFieldsOpen(false),
                t,
              })
            : null,
          contextMenu,
          chartMode !== null
            ? React.createElement(ChartDialog, {
                key: `chart-${chartMode}`,
                mode: chartMode,
                rows: chartMode === 'details'
                  ? detailRows
                  : (pickedRows.length > 0 ? pickedRows : visibleRows.slice(0, 12)),
                range: { from: contentStart, to: contentEnd },
                turnsByKey: chartMode === 'details' ? detailTurnsByKey : undefined,
                t,
                onClose: () => setChartMode(null),
              })
            : null,
        ])
      }
    }

    // Which fields each sheet exports, and in which order. The keys match
    // lib/report.js; changing one means changing both files.
    const FIELD_SHEETS = [
      {
        id: 'summary', name: '会话汇总',
        fields: [
          ['index', '序号'], ['workspace', '工作区'], ['status', '状态'], ['sessionId', '会话 ID'],
          ['session', '会话'], ['created', '创建时间'], ['start', '开始时间'], ['end', '结束时间'],
          ['turns', '轮数'], ['calls', 'API 调用'], ['input', '输入toks'], ['output', '输出toks'],
          ['cacheRead', '缓存命中toks'], ['hitRate', '缓存命中率'], ['total', '合计 toks'],
          ['costCny', '费用 CNY'], ['costUsd', '费用 USD'],
        ],
      },
      {
        id: 'turn', name: '每轮汇总',
        fields: [
          ['index', '序号'], ['workspace', '工作区'], ['session', '会话'], ['turn', '轮次'],
          ['prompt', '用户请求(摘要)'], ['answer', '本轮回答', false], ['start', '开始时间'], ['end', '结束时间'], ['duration', '时长'],
          ['provider', '供应商'], ['model', '模型'], ['input', '输入toks'], ['output', '输出toks'],
          ['cacheRead', '缓存命中toks'], ['hitRate', '缓存命中率'], ['total', '合计 toks'],
          ['costCny', '费用 CNY'], ['costUsd', '费用 USD'], ['peak', '峰时'], ['priced', '已定价'],
        ],
      },
      {
        id: 'daily', name: '按日汇总',
        fields: [
          ['index', '序号'], ['date', '日期'], ['turns', '轮数'], ['calls', 'API调用'],
          ['input', '输入toks'], ['output', '输出toks'], ['cacheRead', '缓存命中toks'],
          ['hitRate', '缓存命中率'], ['total', '总toks'], ['costUsd', '费用(USD)'],
          ['costCny', '费用(CNY)'], ['peak', '其中峰时调用'],
        ],
      },
      {
        id: 'call', name: '调用明细',
        fields: [
          ['index', '序号'], ['workspace', '工作区'], ['session', '会话'], ['time', '时间'],
          ['step', '步骤'], ['prompt', '用户请求(摘要)'], ['turn', '轮次'], ['tools', '工具调用'],
          ['provider', '供应商'], ['model', '模型'], ['input', '输入 toks'], ['output', '输出 toks'],
          ['cacheRead', '缓存命中'], ['hitRate', '缓存命中率'], ['total', '合计 toks'],
          ['costCny', '费用 CNY'], ['costUsd', '费用 USD'], ['peak', '峰时'], ['priced', '已定价'],
        ],
      },
    ]
    const FIELDS_KEY = 'dsh-data-export.fields.v1'
    const SHEETS_KEY = 'dsh-data-export.sheets.v1'
    const defaultSheetEnabled = () => Object.fromEntries(FIELD_SHEETS.map(sheet => [sheet.id, true]))
    const normaliseSheetEnabled = value => {
      const enabled = defaultSheetEnabled()
      if (value === null || typeof value !== 'object' || Array.isArray(value)) return enabled
      let any = false
      for (const sheet of FIELD_SHEETS) {
        if (typeof value[sheet.id] === 'boolean') {
          enabled[sheet.id] = value[sheet.id]
          if (value[sheet.id]) any = true
        }
      }
      // Never persist an all-off layout: the workbook needs a worksheet.
      return any ? enabled : defaultSheetEnabled()
    }
    // The third tuple entry marks fields that stay off until the user ticks
    // them (for example「本轮回答」, which is long and costs export time).
    // Every field keeps a slot: `on: false` only means the column is left out of
    // the workbook. Unticking a box must not shuffle the remaining columns.
    const defaultSheetFields = sheet => sheet.fields
      .map(([key, label, def]) => ({ key, label, on: def !== false }))
    const defaultFieldLayout = () => Object.fromEntries(
      FIELD_SHEETS.map(sheet => [sheet.id, defaultSheetFields(sheet)]),
    )
    const normaliseFieldLayout = value => {
      const layout = defaultFieldLayout()
      if (value === null || typeof value !== 'object' || Array.isArray(value)) return layout
      for (const sheet of FIELD_SHEETS) {
        const stored = value[sheet.id]
        if (!Array.isArray(stored)) continue
        const meta = new Map(sheet.fields.map(([key, label, def]) => [key, { label, on: def !== false }]))
        // A layout saved before the on-flag existed lists only the ticked
        // fields: everything missing was off, so keep that selection.
        const legacy = !stored.some(entry => entry !== null && typeof entry === 'object' && typeof entry.on === 'boolean')
        const kept = []
        for (const entry of stored) {
          const key = typeof entry === 'string'
            ? entry
            : (entry !== null && typeof entry === 'object' ? entry.key : undefined)
          if (typeof key !== 'string' || !meta.has(key) || kept.some(item => item.key === key)) continue
          const label = entry !== null && typeof entry === 'object' && typeof entry.label === 'string'
            ? entry.label
            : meta.get(key).label
          // Layouts written before the on-flag existed only list the ticked
          // fields, so a missing flag means "on".
          const on = entry !== null && typeof entry === 'object' && typeof entry.on === 'boolean'
            ? entry.on
            : meta.get(key).on
          kept.push({ key, label, on })
        }
        // Fields added by a newer build join the end of the saved order.
        for (const [key, metaEntry] of meta) {
          if (!kept.some(item => item.key === key)) kept.push({ key, label: metaEntry.label, on: legacy ? false : metaEntry.on })
        }
        // Never restore a layout with every field unticked.
        if (!kept.some(item => item.on !== false)) for (const item of kept) item.on = meta.get(item.key).on
        layout[sheet.id] = kept
      }
      return layout
    }

    function FieldSettingsDialog({ layout, onChange, enabled, onEnabled, onClose, t }) {
      const [active, setActive] = React.useState(FIELD_SHEETS[0].id)
      const dragKey = React.useRef('')
      const sheet = FIELD_SHEETS.find(item => item.id === active) ?? FIELD_SHEETS[0]
      // Unticking a box only flips `on`; the row stays where it is, so the
      // exported column order never changes because of a checkbox.
      const list = Array.isArray(layout[sheet.id]) && layout[sheet.id].length > 0
        ? layout[sheet.id]
        : defaultSheetFields(sheet)
      const onCount = list.filter(item => item.on !== false).length
      const ranks = new Map()
      let rank = 0
      for (const item of list) if (item.on !== false) ranks.set(item.key, ++rank)
      const setList = next => onChange({ ...layout, [sheet.id]: next })
      const rename = (key, label) => setList(list.map(item => (item.key === key ? { ...item, label } : item)))
      const move = (key, delta) => {
        const at = list.findIndex(item => item.key === key)
        const to = at + delta
        if (at < 0 || to < 0 || to >= list.length) return
        const next = list.slice()
        const held = next[at]
        next[at] = next[to]
        next[to] = held
        setList(next)
      }
      const reorderTo = (fromKey, toKey) => {
        const from = list.findIndex(item => item.key === fromKey)
        const to = list.findIndex(item => item.key === toKey)
        if (from < 0 || to < 0 || from === to) return
        const next = list.slice()
        const [held] = next.splice(from, 1)
        next.splice(to, 0, held)
        setList(next)
      }
      const toggle = (key, on) => {
        const target = list.find(item => item.key === key)
        if (target === undefined) return
        // Keep at least one exported column per sheet.
        if (on === false && target.on !== false && onCount <= 1) return
        setList(list.map(item => (item.key === key ? { ...item, on: on === true } : item)))
      }
      const row = (entry, on, position, index) => React.createElement('div', {
        key: entry.key,
        draggable: true,
        onDragStart: event => {
          if (!on) return
          dragKey.current = entry.key
          if (event?.dataTransfer) {
            event.dataTransfer.effectAllowed = 'move'
            try { event.dataTransfer.setData('text/plain', entry.key) } catch { /* ignore */ }
          }
        },
        onDragOver: event => {
          if (!on || dragKey.current === '' || dragKey.current === entry.key) return
          if (event?.preventDefault) event.preventDefault()
          if (event) event.dataTransfer.dropEffect = 'move'
          reorderTo(dragKey.current, entry.key)
        },
        onDragEnd: () => { dragKey.current = '' },
        onDrop: event => {
          if (event?.preventDefault) event.preventDefault()
          dragKey.current = ''
        },
        style: {
          display: 'flex', alignItems: 'center', gap: 6, padding: '5px 8px',
          borderBottom: `1px solid ${token.border}`, fontSize: 12,
          color: on ? token.label : token.tertiary,
          background: on ? 'transparent' : token.fieldBg,
          cursor: on ? 'grab' : 'default',
        },
      }, [
        React.createElement('span', {
          key: 'grip', title: t('fieldsDrag'), 'aria-hidden': 'true',
          style: { color: token.tertiary, fontSize: 11, letterSpacing: -1, opacity: 1, userSelect: 'none' },
        }, '\u22ee\u22ee'),
        React.createElement('input', {
          key: 'check', type: 'checkbox', checked: on,
          onChange: event => toggle(entry.key, event.target.checked),
          style: { margin: 0, cursor: 'pointer' },
        }),
        React.createElement('input', {
          key: 'label', value: entry.label, disabled: !on,
          title: t('fieldsRename'),
          onChange: event => rename(entry.key, event.target.value),
          style: {
            flex: '1 1 auto', minWidth: 0, height: 24, padding: '0 6px',
            borderRadius: 6, border: `1px solid ${on ? token.borderStrong : 'transparent'}`,
            background: on ? token.cardBg : 'transparent', color: on ? token.label : token.tertiary,
            fontSize: 12, fontFamily: 'inherit', outline: 'none',
          },
        }),
        React.createElement('span', { key: 'pos', style: { fontSize: 11, color: token.tertiary, minWidth: 30, textAlign: 'right' } },
          on && position > 0 ? `${position}` : ''),
        React.createElement('button', {
          key: 'up', type: 'button', title: t('fieldsUp'), disabled: index <= 0,
          onClick: () => move(entry.key, -1),
          style: { ...fieldBtnStyle, opacity: index > 0 ? 1 : 0.35 },
        }, '\u2191'),
        React.createElement('button', {
          key: 'down', type: 'button', title: t('fieldsDown'), disabled: index >= list.length - 1,
          onClick: () => move(entry.key, 1),
          style: { ...fieldBtnStyle, opacity: index < list.length - 1 ? 1 : 0.35 },
        }, '\u2193'),
      ])
      return React.createElement('div', {
        style: {
          position: 'fixed', inset: 0, zIndex: 2147483100, display: 'flex',
          alignItems: 'center', justifyContent: 'center',
          background: 'rgba(15, 18, 24, 0.45)',
        },
        onMouseDown: event => { if (event.target === event.currentTarget) onClose() },
      }, [
        React.createElement('div', {
          key: 'panel',
          style: {
            width: 600, maxWidth: 'calc(100vw - 32px)', maxHeight: 'calc(100vh - 64px)',
            display: 'flex', flexDirection: 'column', borderRadius: 12,
            background: token.cardBg, border: `1px solid ${token.border}`,
            boxShadow: '0 16px 48px rgba(0,0,0,0.28)', overflow: 'hidden',
          },
        }, [
          React.createElement('div', {
            key: 'bar',
            style: {
              display: 'flex', alignItems: 'center', gap: 8, padding: '10px 14px',
              borderBottom: `1px solid ${token.border}`, background: token.cardBg,
            },
          }, [
            React.createElement('span', { key: 'title', style: { fontSize: 13, fontWeight: 600, color: token.label, flex: '1 1 auto' } }, t('fieldsTitle')),
            React.createElement('button', {
              key: 'close', type: 'button', title: t('close'), onClick: onClose,
              style: { border: 'none', background: 'transparent', color: token.secondary, cursor: 'pointer', fontSize: 15, lineHeight: 1, padding: '4px 6px' },
            }, '\u00d7'),
          ]),
          React.createElement('div', {
            key: 'tabs',
            style: { display: 'flex', gap: 4, padding: '8px 12px', borderBottom: `1px solid ${token.border}`, flexWrap: 'wrap' },
          }, FIELD_SHEETS.map(item => React.createElement('button', {
            key: item.id, type: 'button',
            onClick: () => setActive(item.id),
            style: {
              border: 'none', borderRadius: 6, padding: '5px 10px', fontSize: 12, cursor: 'pointer',
              fontFamily: 'inherit',
              background: item.id === active ? token.primary : 'transparent',
              color: item.id === active ? token.primaryFg : token.secondary,
            },
          }, t(`sheet_${item.id}`)))),
          React.createElement('div', {
            key: 'sheetToggle',
            style: { display: 'flex', alignItems: 'center', gap: 8, padding: '8px 14px 0', fontSize: 12, color: token.label },
          }, [
            React.createElement('input', {
              key: 'on', type: 'checkbox', checked: enabled[sheet.id] === true,
              onChange: event => {
                const next = { ...enabled, [sheet.id]: event.target.checked }
                const kept = FIELD_SHEETS.some(item => next[item.id] === true)
                if (!kept) return
                onEnabled(next)
              },
              style: { margin: 0, cursor: 'pointer' },
            }),
            React.createElement('span', { key: 'label' }, t('sheetExport')),
            React.createElement('span', { key: 'hint', style: { fontSize: 11, color: token.tertiary } }, t('sheetExportHint')),
          ]),
          React.createElement('div', { key: 'hint', style: { padding: '6px 14px 0', fontSize: 11, color: token.tertiary } }, t('fieldsHint')),
          React.createElement('div', {
            key: 'list',
            style: {
              flex: '1 1 auto', overflowY: 'auto', padding: '6px 12px 10px',
              opacity: enabled[sheet.id] === true ? 1 : 0.45,
              pointerEvents: enabled[sheet.id] === true ? 'auto' : 'none',
            },
          }, [
            ...list.map((entry, index) => row(entry, entry.on !== false, ranks.get(entry.key) ?? 0, index)),
          ]),
          React.createElement('div', {
            key: 'foot',
            style: { display: 'flex', justifyContent: 'flex-end', gap: 8, padding: '10px 14px', borderTop: `1px solid ${token.border}` },
          }, [
            React.createElement('button', {
              key: 'reset', type: 'button', onClick: () => onChange(defaultFieldLayout()),
              style: { ...fieldBtnStyle, padding: '6px 12px' },
            }, t('fieldsReset')),
            React.createElement('button', {
              key: 'ok', type: 'button', onClick: onClose,
              style: { ...fieldBtnStyle, padding: '6px 14px', background: token.primary, color: token.primaryFg, border: 'none' },
            }, t('close')),
          ]),
        ]),
      ])
    }

    // ── Sidebar trigger + overlay dialog ──────────────────────────────────

    /** Shared open flag: the DOM trigger writes it, the overlay entry reads it. */
    const panel = { open: false, listeners: new Set() }

    function setPanelOpen(open) {
      if (panel.open === open) return
      panel.open = open
      for (const listener of Array.from(panel.listeners)) {
        try {
          listener()
        } catch {
          // One stale subscriber must not starve the rest.
        }
      }
    }

    function usePanelOpen() {
      if (typeof React.useSyncExternalStore === 'function') {
        return React.useSyncExternalStore(
          listener => {
            panel.listeners.add(listener)
            return () => {
              panel.listeners.delete(listener)
            }
          },
          () => panel.open,
          () => false,
        )
      }
      const [open, setOpen] = React.useState(panel.open)
      React.useEffect(() => {
        panel.listeners.add(setOpen)
        return () => {
          panel.listeners.delete(setOpen)
        }
      }, [])
      return open
    }

    /**
     * The session menu is only another entry point: it opens the same panel
     * with the same state as the sidebar trigger, nothing else.
     */
    function requestSessionExport() {
      setPanelOpen(true)
    }

    // ── Shortcut setting ─────────────────────────────────────────────────

    const SHORTCUT_KEY = 'dsh-data-export.shortcut.v1'
    const SHORTCUT_DEFAULT = 'Ctrl+E'
    const SHORTCUT_MODS = ['Ctrl', 'Alt', 'Shift', 'Meta']
    const SHORTCUT_MODIFIER_KEYS = new Set(['Control', 'Alt', 'Shift', 'Meta', 'OS'])
    const SHORTCUT_MODIFIER_NAMES = {
      ctrl: 'Ctrl', control: 'Ctrl',
      alt: 'Alt', option: 'Alt',
      shift: 'Shift',
      meta: 'Meta', cmd: 'Meta', command: 'Meta', win: 'Meta', super: 'Meta',
    }

    function canonicalKeyName(value) {
      const lower = String(value).toLowerCase()
      if (lower === ' ' || lower === 'space' || lower === 'spacebar') return 'Space'
      if (lower === 'esc') return 'Escape'
      if (lower === 'plus' || lower === 'add') return 'Plus'
      if (lower === 'arrowup') return 'ArrowUp'
      if (lower === 'arrowdown') return 'ArrowDown'
      if (lower === 'arrowleft') return 'ArrowLeft'
      if (lower === 'arrowright') return 'ArrowRight'
      if (lower.length === 1) return lower.toUpperCase()
      return lower.charAt(0).toUpperCase() + lower.slice(1)
    }

    /** Canonical form such as `Ctrl+Shift+E`, or `''` when disabled. */
    function normaliseShortcut(value) {
      if (typeof value !== 'string') return ''
      const text = value.trim()
      if (text === '') return ''
      const mods = new Set()
      let key = ''
      for (const part of text.split('+').map(item => item.trim()).filter(Boolean)) {
        const lower = part.toLowerCase()
        if (SHORTCUT_MODIFIER_NAMES[lower] !== undefined) {
          mods.add(SHORTCUT_MODIFIER_NAMES[lower])
        } else if (key === '') {
          key = canonicalKeyName(part)
        } else {
          return ''
        }
      }
      if (key === '') return ''
      if (mods.size === 0 && !/^F([1-9]|1[0-2])$/.test(key)) return ''
      return [...SHORTCUT_MODS.filter(name => mods.has(name)), key].join('+')
    }

    function shortcutFromEvent(event) {
      if (SHORTCUT_MODIFIER_KEYS.has(event.key)) return null
      if (event.key === 'Dead' || event.key === 'Unidentified' || event.key === 'Process') return null
      const parts = []
      if (event.ctrlKey) parts.push('Ctrl')
      if (event.altKey) parts.push('Alt')
      if (event.shiftKey) parts.push('Shift')
      if (event.metaKey) parts.push('Meta')
      parts.push(canonicalKeyName(event.key))
      return normaliseShortcut(parts.join('+')) || null
    }

    function shortcutMatches(event, value) {
      const text = normaliseShortcut(value)
      if (text === '') return false
      const parts = text.split('+')
      const key = parts.pop().toLowerCase()
      const mods = new Set(parts)
      const wantsCtrl = mods.has('Ctrl')
      const wantsMeta = mods.has('Meta')
      if (wantsMeta && !event.metaKey) return false
      if (wantsCtrl && !event.ctrlKey && !event.metaKey) return false
      if (!wantsCtrl && !wantsMeta && (event.ctrlKey || event.metaKey)) return false
      if (Boolean(event.altKey) !== mods.has('Alt')) return false
      if (Boolean(event.shiftKey) !== mods.has('Shift')) return false
      return canonicalKeyName(event.key).toLowerCase() === key
    }

    const storedShortcut = loadStored(SHORTCUT_KEY, SHORTCUT_DEFAULT)
    const initialShortcut = typeof storedShortcut === 'string'
      ? (storedShortcut.trim() === '' ? '' : (normaliseShortcut(storedShortcut) || SHORTCUT_DEFAULT))
      : SHORTCUT_DEFAULT
    const shortcutStore = {
      value: initialShortcut,
      listeners: new Set(),
      subscribe(listener) {
        this.listeners.add(listener)
        return () => this.listeners.delete(listener)
      },
    }

    function setShortcut(value) {
      const next = normaliseShortcut(value)
      if (next === shortcutStore.value) return
      shortcutStore.value = next
      saveStored(SHORTCUT_KEY, next)
      for (const listener of Array.from(shortcutStore.listeners)) {
        try {
          listener()
        } catch {
          // A stale listener must not stop the rest.
        }
      }
    }

    function useShortcut() {
      if (typeof React.useSyncExternalStore === 'function') {
        return React.useSyncExternalStore(
          listener => {
            shortcutStore.listeners.add(listener)
            return () => shortcutStore.listeners.delete(listener)
          },
          () => shortcutStore.value,
          () => SHORTCUT_DEFAULT,
        )
      }
      const [value, setValue] = React.useState(shortcutStore.value)
      React.useEffect(() => {
        shortcutStore.listeners.add(setValue)
        return () => shortcutStore.listeners.delete(setValue)
      }, [])
      return value
    }

    function ShortcutSettings({ t, onClose }) {
      const current = useShortcut()
      const [draft, setDraft] = React.useState(current)
      const [focused, setFocused] = React.useState(false)
      const [error, setError] = React.useState('')
      const fieldRef = React.useRef(null)

      React.useEffect(() => {
        fieldRef.current?.focus()
      }, [])

      const onKeyDown = event => {
        event.preventDefault()
        event.stopPropagation()
        if (event.key === 'Escape') {
          setDraft(current)
          setError('')
          return
        }
        if (event.key === 'Backspace' || event.key === 'Delete') {
          setDraft('')
          setError('')
          return
        }
        const next = shortcutFromEvent(event)
        if (next === null) {
          if (!SHORTCUT_MODIFIER_KEYS.has(event.key)) setError(t('shortcutInvalid'))
          return
        }
        setDraft(next)
        setError('')
      }

      const buttonStyle = (primary = false) => ({
        height: 30, padding: '0 12px', borderRadius: 7, cursor: 'pointer',
        border: `1px solid ${primary ? token.primary : token.border}`,
        background: primary ? token.primary : 'transparent',
        color: primary ? token.primaryFg : token.secondary,
        fontSize: 12, fontFamily: 'inherit',
      })

      return React.createElement('div', {
        key: 'shortcut-settings',
        'data-shortcut-capture': 'true',
        style: {
          position: 'absolute', inset: 0, zIndex: 20, display: 'flex',
          alignItems: 'center', justifyContent: 'center', padding: 16,
          background: 'rgba(0, 0, 0, 0.16)',
        },
        onMouseDown: event => {
          if (event.target === event.currentTarget) onClose()
        },
        onMouseUp: event => event.stopPropagation(),
      }, React.createElement('div', {
        role: 'dialog',
        'aria-modal': 'true',
        'aria-label': t('shortcutSettings'),
        style: {
          width: 380, maxWidth: '100%', boxSizing: 'border-box',
          background: token.cardBg, border: `1px solid ${token.borderStrong}`,
          borderRadius: 12, boxShadow: '0 18px 48px rgba(0, 0, 0, 0.28)',
          padding: 16, display: 'flex', flexDirection: 'column', gap: 10,
        },
        onMouseDown: event => event.stopPropagation(),
      }, [
        React.createElement('div', {
          key: 'head',
          style: { display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 12 },
        }, [
          React.createElement('span', { key: 'title', style: { fontSize: 14, fontWeight: 600, color: token.label } }, t('shortcutSettings')),
          React.createElement('button', {
            key: 'close',
            type: 'button',
            'aria-label': t('close'),
            title: t('close'),
            onClick: onClose,
            style: {
              width: 28, height: 26, borderRadius: 7, cursor: 'pointer',
              border: '1px solid transparent', background: 'transparent',
              color: token.secondary, fontSize: 18,
            },
          }, '\u00d7'),
        ]),
        React.createElement('div', {
          key: 'hint',
          style: { fontSize: 11, lineHeight: 1.6, color: token.tertiary },
        }, t('shortcutHint')),
        React.createElement('button', {
          key: 'field',
          ref: fieldRef,
          type: 'button',
          'data-shortcut-capture': 'true',
          'aria-label': t('shortcutSettings'),
          onClick: () => fieldRef.current?.focus(),
          onKeyDown,
          onFocus: () => setFocused(true),
          onBlur: () => setFocused(false),
          style: {
            width: '100%', height: 42, borderRadius: 8, cursor: 'text',
            border: `1px solid ${error !== '' ? token.error : (focused ? token.primary : token.border)}`,
            background: token.fieldBg,
            color: draft === '' ? token.tertiary : token.label,
            fontSize: 14, fontFamily: 'inherit',
          },
        }, draft === '' ? t('shortcutEmpty') : draft),
        error !== ''
          ? React.createElement('div', { key: 'error', style: { fontSize: 11, color: token.error } }, error)
          : null,
        React.createElement('div', {
          key: 'actions',
          style: { display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' },
        }, [
          React.createElement('button', {
            key: 'clear', type: 'button', onClick: () => { setDraft(''); setError('') }, style: buttonStyle(false),
          }, t('shortcutClear')),
          React.createElement('button', {
            key: 'reset', type: 'button', onClick: () => { setDraft(SHORTCUT_DEFAULT); setError('') }, style: buttonStyle(false),
          }, t('shortcutReset')),
          React.createElement('span', { key: 'spacer', style: { flex: '1 1 auto' } }),
          React.createElement('button', {
            key: 'cancel', type: 'button', onClick: onClose, style: buttonStyle(false),
          }, t('shortcutCancel')),
          React.createElement('button', {
            key: 'save',
            type: 'button',
            onClick: () => { setShortcut(draft); onClose() },
            style: buttonStyle(true),
          }, t('shortcutSave')),
        ]),
      ]))
    }

    const TRIGGER_ID = 'dsh-data-export-trigger'

    const EXPORT_ICON_D = 'M896 569.809455a34.909091 34.909091 0 0 1 34.909091 34.90909v260.654546c0 68.002909-55.319273 123.345455-123.345455 123.345454H169.890909a123.485091 123.485091 0 0 1-123.345454-123.345454V227.723636a123.485091 123.485091 0 0 1 123.345454-123.345454h353.745455a34.909091 34.909091 0 1 1 0 69.818182H169.890909a53.597091 53.597091 0 0 0-53.527273 53.527272v637.672728c0 29.509818 24.017455 53.527273 53.527273 53.527272h637.672727c29.509818 0 53.527273-24.017455 53.527273-53.527272v-260.654546a34.909091 34.909091 0 0 1 34.909091-34.909091z m80.896-293.934546c7.400727 6.4 12.194909 15.755636 12.194909 26.298182 0 10.565818-4.770909 19.898182-12.194909 26.344727L781.032727 524.334545a34.792727 34.792727 0 0 1-24.692363 10.216728 34.909091 34.909091 0 0 1-24.669091-59.578182l134.749091-134.818909C563.2 360.261818 442.181818 491.822545 442.181818 790.900364a34.909091 34.909091 0 1 1-69.818182 0c0-341.317818 150.574545-500.573091 499.618909-521.239273L731.694545 129.419636a34.909091 34.909091 0 1 1 49.338182-49.384727l195.863273 195.84z'

    const TRIGGER_ICON = '<svg width="16" height="16" viewBox="0 0 1024 1024" fill="currentColor" aria-hidden="true">'
      + '<path d="' + EXPORT_ICON_D + '"/>'
      + '</svg>'

    /** The same glyph as a React component, for the context-menu icon slot. */
    function ExportMenuIcon() {
      return React.createElement('svg', {
        viewBox: '0 0 1024 1024', width: 16, height: 16, fill: 'currentColor',
        'aria-hidden': 'true', focusable: 'false',
      }, React.createElement('path', { d: EXPORT_ICON_D }))
    }

    /**
     * Append the export button after the header's action cluster.
     *
     * The header declares no slot for extra actions, so the trigger is a real
     * DOM button that copies the add-workspace button's class name — the hashed
     * CSS module gives it the same size, hover and focus styles as its
     * neighbours. It is inserted as a sibling of the action cluster rather than
     * inside it: that cluster is `overflow: hidden` with a 60px max-width, so a
     * third child would never be visible.
     */
    function installTrigger(labelOf, shortcutOf) {
      if (typeof document === 'undefined') return () => {}
      const THROTTLE_MS = 250
      let timer = null
      let lastRun = 0

      const ensure = () => {
        const header = document.querySelector('[data-sidebar-workspace-header]')
        if (header === null) return
        const anchors = Array.from(header.querySelectorAll('button'))
        if (anchors.length < 2) return
        const anchor = anchors[anchors.length - 1]
        const label = labelOf()
        // aria-label stays exactly the command name; the tooltip names the plugin and the shortcut.
        const hint = `${label}(dsh-data-export), ${shortcutOf()}`
        const existing = document.getElementById(TRIGGER_ID)
        if (existing !== null && existing.parentElement === header) {
          if (existing.getAttribute('aria-label') !== label || existing.getAttribute('title') !== hint) {
            existing.setAttribute('aria-label', label)
            existing.setAttribute('title', hint)
          }
          return
        }
        const button = document.createElement('button')
        button.id = TRIGGER_ID
        button.type = 'button'
        button.className = anchor.className
        // Same box as the shipped icon buttons; the class supplies size and hover.
        button.style.flex = 'none'
        button.setAttribute('aria-label', label)
        button.setAttribute('title', hint)
        button.innerHTML = TRIGGER_ICON
        button.addEventListener('click', event => {
          event.preventDefault()
          event.stopPropagation()
          setPanelOpen(!panel.open)
        })
        const actions = header.querySelector('[class*="headerActions"]')
        if (actions !== null && actions.parentElement === header) header.insertBefore(button, actions.nextSibling)
        else header.appendChild(button)
        if (existing !== null) existing.remove()
      }

      // Streaming conversations mutate the DOM constantly; one header probe per
      // quarter second is enough to notice a sidebar re-render.
      const schedule = () => {
        if (timer !== null) return
        const wait = Math.max(0, THROTTLE_MS - (Date.now() - lastRun))
        timer = window.setTimeout(() => {
          timer = null
          lastRun = Date.now()
          ensure()
        }, wait)
      }

      const observer = new MutationObserver(schedule)
      observer.observe(document.body, { childList: true, subtree: true })
      const unsubscribeShortcut = shortcutStore.subscribe(schedule)
      ensure()
      return () => {
        unsubscribeShortcut()
        observer.disconnect()
        if (timer !== null) window.clearTimeout(timer)
        timer = null
        document.getElementById(TRIGGER_ID)?.remove()
      }
    }

    /** Resizable, maximisable modal hosting the export form. */
    function makeDialog(Form, t, ctx) {
      return function ExportDialog() {
        useLocaleRevision(ctx)
        const open = usePanelOpen()
        const formCollapsed = useFormFold()
        const [mounted, setMounted] = React.useState(open)
        const [maximized, setMaximized] = React.useState(false)
        const [offset, beginMove] = useWindowDrag()
        const [shortcutOpen, setShortcutOpen] = React.useState(false)
        const [paletteOpen, setPaletteOpen] = React.useState(false)
        const palette = usePalette()
        // The shell size is stored as a fraction of the viewport so the dialog
        // keeps growing with the window; dragging works in pixels and falls
        // back to the stored fraction once released.
        const [size, setSize] = React.useState(() => {
          const stored = loadStored(DIALOG_SIZE_KEY, null)
          const w = typeof stored?.w === 'number' ? stored.w : NaN
          const h = typeof stored?.h === 'number' ? stored.h : NaN
          return Number.isFinite(w) && Number.isFinite(h) && w > 0 && h > 0 ? { w, h } : null
        })
        const [dragSize, setDragSize] = React.useState(null)
        const [viewport, setViewport] = React.useState(() => ({
          w: typeof window === 'undefined' ? 1440 : window.innerWidth,
          h: typeof window === 'undefined' ? 900 : window.innerHeight,
        }))
        React.useEffect(() => {
          const onResize = () => setViewport({
            w: window.innerWidth || 1440,
            h: window.innerHeight || 900,
          })
          window.addEventListener('resize', onResize)
          return () => window.removeEventListener('resize', onResize)
        }, [])
        const clampSize = (w, h) => ({
          w: Math.round(Math.min(viewport.w - 16, Math.max(860, w))),
          h: Math.round(Math.min(viewport.h - 16, Math.max(480, h))),
        })
        const baseSize = dragSize ?? (size === null
          ? clampSize(Math.min(1560, viewport.w * 0.97), Math.min(1020, viewport.h * 0.88))
          : clampSize(size.w * viewport.w, size.h * viewport.h))
        const sizeRef = React.useRef(dragSize)
        sizeRef.current = dragSize
        React.useEffect(() => {
          if (size !== null) saveStored(DIALOG_SIZE_KEY, size)
        }, [size])
        const beginResize = (edge, event) => {
          event.preventDefault()
          event.stopPropagation()
          const start = baseSize
          const startX = event.clientX
          const startY = event.clientY
          const move = moveEvent => {
            setDragSize(clampSize(
              edge === 's' ? start.w : start.w + (moveEvent.clientX - startX),
              edge === 'e' ? start.h : start.h + (moveEvent.clientY - startY),
            ))
          }
          const up = () => {
            document.removeEventListener('mousemove', move)
            document.removeEventListener('mouseup', up)
            const rect = sizeRef.current
            setDragSize(null)
            if (rect !== null) {
              setSize({
                w: rect.w / (window.innerWidth || 1),
                h: rect.h / (window.innerHeight || 1),
              })
            }
          }
          document.addEventListener('mousemove', move)
          document.addEventListener('mouseup', up)
        }

        React.useEffect(() => {
          if (open) setMounted(true)
          else setShortcutOpen(false)
        }, [open])

        React.useEffect(() => {
          if (!open) return undefined
          const onKeyDown = event => {
            if (event.key !== 'Escape') return
            if (paletteOpen) {
              event.preventDefault()
              event.stopPropagation()
              setPaletteOpen(false)
              return
            }
            if (shortcutOpen) {
              event.preventDefault()
              event.stopPropagation()
              setShortcutOpen(false)
              return
            }
            setPanelOpen(false)
          }
          document.addEventListener('keydown', onKeyDown, true)
          return () => document.removeEventListener('keydown', onKeyDown, true)
        }, [open, shortcutOpen, paletteOpen])

        const style = maximized
          ? { width: '96vw', height: '92vh' }
          : { width: `${baseSize.w}px`, height: `${baseSize.h}px` }

        const dialog = React.createElement('div', {
          style: {
            position: 'fixed',
            inset: 0,
            zIndex: 2147483000,
            display: open ? 'flex' : 'none',
            alignItems: 'center',
            justifyContent: 'center',
            padding: 16,
            background: token.scrim,
          },
          onMouseDown: event => {
            if (event.target === event.currentTarget) setPanelOpen(false)
          },
        }, React.createElement('div', {
          role: 'dialog',
          'aria-modal': 'true',
          'aria-label': t('title'),
          className: 'dsxe-form',
          style: {
            ...style,
            position: 'relative',
            minWidth: 860,
            minHeight: 480,
            maxWidth: '98vw',
            maxHeight: '96vh',
            boxSizing: 'border-box',
            display: 'flex',
            flexDirection: 'column',
            overflow: 'hidden',
            background: token.cardBg,
            border: `1px solid ${token.borderStrong}`,
            borderRadius: 14,
            boxShadow: '0 24px 64px rgba(0, 0, 0, 0.28)',
            // Offsets use left/top rather than transform: a transform would make this
            // panel the containing block for fixed children and shift the context menu.
            left: maximized ? 0 : offset.x,
            top: maximized ? 0 : offset.y,
          },
        }, [
          React.createElement('div', {
            key: 'bar',
            style: {
              flex: 'none',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              gap: 12,
              padding: '10px 14px 0 18px',
              cursor: maximized ? 'default' : 'move',
            },
            onMouseDown: maximized ? undefined : beginMove,
          }, [
            React.createElement('div', { key: 'heading', style: { display: 'flex', alignItems: 'center', minWidth: 0 } }, [
              React.createElement('span', {
                key: 'title',
                style: { fontSize: 14, fontWeight: 600, color: token.label },
              }, t('title')),
              React.createElement(PanelStatusNote, { key: 'status', t }),
            ]),
            React.createElement('div', { key: 'tools', style: { display: 'flex', gap: 6, alignItems: 'center' } }, [
              React.createElement('button', {
                key: 'palette',
                type: 'button',
                'aria-label': t('paletteTitle'),
                title: t('paletteTitle'),
                onClick: () => setPaletteOpen(value => !value),
                style: {
                  width: 30, height: 30, borderRadius: 8, cursor: 'pointer', padding: 0,
                  border: `1px solid ${token.border}`, background: 'transparent',
                  color: paletteOpen ? token.primary : token.secondary,
                  display: 'flex', alignItems: 'center', justifyContent: 'center',
                },
              }, React.createElement('svg', {
                key: 'icon', width: 16, height: 16, viewBox: '0 0 24 24', fill: 'none',
                stroke: 'currentColor', strokeWidth: 2, strokeLinecap: 'round', strokeLinejoin: 'round',
                'aria-hidden': 'true',
              }, [
                React.createElement('path', {
                  key: 'p', d: 'M12 21a9 9 0 1 1 9-9c0 1.7-1.3 3-3 3h-2a2 2 0 0 0-1.6 3.2A1.8 1.8 0 0 1 12 21Z',
                }),
                React.createElement('circle', { key: 'c1', cx: 8.5, cy: 10.5, r: 1 }),
                React.createElement('circle', { key: 'c2', cx: 12, cy: 7.5, r: 1 }),
                React.createElement('circle', { key: 'c3', cx: 15.5, cy: 10.5, r: 1 }),
              ])),
              React.createElement('button', {
                key: 'foldform',
                type: 'button',
                'aria-expanded': formCollapsed !== true,
                'aria-label': formCollapsed ? t('unfoldForm') : t('foldForm'),
                title: formCollapsed ? t('unfoldForm') : t('foldForm'),
                onClick: () => formFold.set(!formCollapsed),
                style: {
                  width: 30, height: 30, borderRadius: 8, cursor: 'pointer', padding: 0,
                  border: `1px solid ${token.border}`, background: 'transparent',
                  color: token.secondary, display: 'flex', alignItems: 'center', justifyContent: 'center',
                },
              }, React.createElement('svg', {
                key: 'icon', width: 16, height: 16, viewBox: '0 0 24 24', fill: 'none',
                stroke: 'currentColor', strokeWidth: 2, strokeLinecap: 'round', strokeLinejoin: 'round',
                'aria-hidden': 'true',
              }, React.createElement('path', { d: formCollapsed ? 'M6 9l6 6 6-6' : 'M6 15l6-6 6 6' }))),
              React.createElement('button', {
                key: 'shortcut',
                type: 'button',
                'aria-label': t('shortcutSettings'),
                title: t('shortcutSettings'),
                onClick: () => setShortcutOpen(true),
                style: {
                  width: 34, height: 30, borderRadius: 8, cursor: 'pointer',
                  border: '1px solid transparent', background: 'transparent',
                  color: shortcutOpen ? token.primary : token.secondary, fontSize: 18,
                },
              }, '\u2699'),
              React.createElement('button', {
                key: 'max',
                type: 'button',
                'aria-label': maximized ? t('restore') : t('maximize'),
                title: maximized ? t('restore') : t('maximize'),
                onClick: () => setMaximized(value => !value),
                style: {
                  width: 34, height: 30, borderRadius: 8, cursor: 'pointer',
                  border: '1px solid transparent', background: 'transparent',
                  color: token.secondary, fontSize: 18,
                },
              }, maximized ? '\u2750' : '\u25a1'),
              React.createElement('button', {
                key: 'close',
                type: 'button',
                'aria-label': t('close'),
                title: t('close'),
                onClick: () => setPanelOpen(false),
                style: {
                  width: 34, height: 30, borderRadius: 8, cursor: 'pointer',
                  border: '1px solid transparent', background: 'transparent',
                  color: token.secondary, fontSize: 18,
                },
              }, '\u00d7'),
            ]),
          ]),
          paletteOpen
            ? React.createElement(PaletteDialog, {
              key: 'palette-dialog',
              value: palette,
              onChange: next => paletteStore.set(next),
              onClose: () => setPaletteOpen(false),
              t,
            })
            : null,
          mounted
            ? React.createElement('div', {
                key: 'content',
                style: { flex: '1 1 auto', minHeight: 0, display: 'flex', flexDirection: 'column', overflow: 'auto' },
              }, React.createElement(Form, { key: 'form', open: open }))
            : null,
          maximized
            ? null
            : React.createElement(React.Fragment, null, [
              React.createElement('span', {
                key: 'resize-s',
                onMouseDown: event => beginResize('s', event),
                style: {
                  position: 'absolute', left: 0, right: 0, bottom: 0, height: 6,
                  cursor: 'row-resize', zIndex: 6,
                },
              }),
              React.createElement('span', {
                key: 'resize-e',
                onMouseDown: event => beginResize('e', event),
                style: {
                  position: 'absolute', top: 0, bottom: 0, right: 0, width: 6,
                  cursor: 'col-resize', zIndex: 6,
                },
              }),
              React.createElement('span', {
                key: 'resize-se',
                onMouseDown: event => beginResize('se', event),
                style: {
                  position: 'absolute', right: 0, bottom: 0, width: 14, height: 14,
                  cursor: 'nwse-resize', zIndex: 7,
                  background: `linear-gradient(135deg, transparent 45%, ${token.borderStrong} 45%, ${token.borderStrong} 58%, transparent 58%, transparent 70%, ${token.borderStrong} 70%, ${token.borderStrong} 83%, transparent 83%)`,
                },
              }),
            ]),
          shortcutOpen
            ? React.createElement(ShortcutSettings, {
                key: 'shortcut-settings',
                t,
                onClose: () => setShortcutOpen(false),
              })
            : null,
        ]))
        return createPortal !== null ? createPortal(dialog, document.body) : dialog
      }
    }

    return {
      inject: ['slots', 'locale', 'contextMenus'],
      apply(ctx) {
        // `bind` is the only correct lookup: `resolveText(NS, key)` treats the
        // namespace as the text and always yields the package name.
        let bound = null
        try {
          if (typeof ctx.locale?.bind === 'function') bound = ctx.locale.bind(NS)
        } catch {
          bound = null
        }
        const describe = (text, params) => {
          if (typeof text !== 'string' || params === undefined || params === null) return text
          return text.replace(/\{(\w+)\}/g, (match, name) => (params[name] === undefined ? match : String(params[name])))
        }
        const translate = (key, params) => {
          if (bound !== null) {
            try {
              const text = bound(key, params)
              if (typeof text === 'string' && text !== '' && text !== key) return text
            } catch {
              // Fall through to the built-in Chinese bundle.
            }
          }
          return describe(zh[key] ?? key, params)
        }

        ctx.effect(() => ctx.locale.register(NS, { zh, en }))
        ctx.effect(() => {
          ensureFieldStyles()
          return () => {}
        }, 'dsh-data-export: field styles')

        const ExportForm = makeExportTab(translate, ctx)
        const ExportDialog = makeDialog(ExportForm, translate, ctx)

        ctx.effect(() => {
          const dispose = ctx.slots.inject('shell.overlay', () => ctx.slots.register(
            { name: 'shell.overlay', id: NS, order: 60 },
            ExportDialog,
          ))
          return () => {
            if (typeof dispose === 'function') dispose()
          }
        })

        ctx.effect(() => installTrigger(
          () => translate('entry'),
          () => (shortcutStore.value === ''
            ? translate('shortcutOff')
            : translate('shortcutOn', { shortcut: shortcutStore.value })),
        ))

        // Second entry point: an item in the session header's "more actions"
        // menu, right after the built-in "复制 Session ID" entry.
        const MENU_ICON_KEY = 'dsh-data-export.trigger'
        ctx.effect(() => {
          if (typeof ctx.slots?.inject !== 'function') return undefined
          const dispose = ctx.slots.inject('contextMenu.icon', function* () {
            yield ctx.slots.register({ name: 'contextMenu.icon', key: MENU_ICON_KEY }, ExportMenuIcon)
          })
          return () => {
            if (typeof dispose === 'function') dispose()
          }
        }, 'dsh-data-export: menu icon')

        ctx.effect(() => {
          if (typeof ctx.contextMenus?.register !== 'function') return undefined
          return ctx.contextMenus.register({
            id: 'dsh-data-export.session-export',
            target: 'sessionHeader',
            // The built-in download entry uses order 100, "复制 Session ID"
            // uses 200; 210 keeps ours right after it.
            order: 210,
            observe: () => [ctx.locale],
            resolve: ({ sessionId }) => [{
              id: 'export',
              label: translate('entry'),
              icon: { key: MENU_ICON_KEY },
              run: () => requestSessionExport(),
            }],
          })
        }, 'dsh-data-export: session header menu')

        // The shortcut is configurable; an empty value disables it.
        ctx.effect(() => {
          if (typeof document === 'undefined') return undefined
          const onKeyDown = event => {
            if (event.defaultPrevented || event.repeat || event.isComposing) return
            const target = event.target
            if (target !== null && typeof target.closest === 'function'
              && target.closest('input, textarea, select, [contenteditable="true"], [data-shortcut-capture]') !== null) return
            if (document.querySelector('[data-shortcut-capture]') !== null) return
            if (!shortcutMatches(event, shortcutStore.value)) return
            event.preventDefault()
            setPanelOpen(!panel.open)
          }
          document.addEventListener('keydown', onKeyDown, true)
          return () => document.removeEventListener('keydown', onKeyDown, true)
        })
      },
    }
  },
})
