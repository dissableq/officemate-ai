import type { OfficeAction, OfficeAppType } from '../types';

export interface InstantActionItem {
  id: string;
  label: string;
  desc: string;
  keywords: string;
  actions: OfficeAction[];
}

export interface QuickPromptItem {
  title: string;
  desc: string;
  prompt: string;
}

export interface WebQuickPillItem {
  label: string;
  prompt: string;
}

export const INSTANT_ACTIONS: Record<OfficeAppType, InstantActionItem[]> = {
  excel: [
    {
      id: 'excel-format',
      label: '商务美化整表',
      desc: '免等待 AI，直接统一字体、深蓝表头、斑马纹、边框、冻结首行与自动列宽（可撤销）',
      keywords: 'excel format sheet beautify 排版 美化',
      actions: [
        {
          type: 'excel.format_sheet',
          title: '商务美化整表',
          params: { range: 'USED_RANGE', style: 'business', freezeHeader: true, autoFilter: true, autoFit: true },
        },
      ],
    },
    {
      id: 'excel-print',
      label: '横向一页宽打印',
      desc: '免等待 AI，直接配置横向纸张、所有列适应一页宽、窄边距与打印表头',
      keywords: 'excel print landscape page setup 打印 横向',
      actions: [
        {
          type: 'excel.page_setup',
          title: '横向一页宽打印排版',
          params: {
            orientation: 'landscape',
            fitToPagesWide: 1,
            fitToPagesTall: 0,
            margins: 'narrow',
            centerHorizontally: true,
            printGridlines: true,
            printTitleRows: '$1:$1',
          },
        },
      ],
    },
    {
      id: 'excel-dedup',
      label: '智能去重',
      desc: '按当前已用数据区域快速清除完全重复的数据行（可撤销）',
      keywords: 'excel deduplicate clean 去重',
      actions: [
        {
          type: 'excel.clean_data',
          title: '整表去重',
          params: { range: 'USED_RANGE', operations: ['deduplicate'] },
        },
      ],
    },
    {
      id: 'excel-diag',
      label: '公式报错诊断',
      desc: '扫描整张工作表中的 #REF! / #DIV/0! / #N/A / #VALUE! 等错误并定位公式',
      keywords: 'excel diagnose formula error 诊断 报错',
      actions: [{ type: 'excel.diagnose_formulas', title: '公式报错诊断', params: {} }],
    },
  ],
  word: [
    {
      id: 'word-biz',
      label: '商务一键排版',
      desc: '免等待 AI，直接按商务规范统一标题层级、正文行距、页边距、页码与表格样式（可撤销）',
      keywords: 'word typeset business 排版 商务',
      actions: [
        {
          type: 'word.auto_typeset',
          title: '商务一键排版',
          params: { preset: 'business', addPageNumbers: true, formatTables: true },
        },
      ],
    },
    {
      id: 'word-academic',
      label: '公文/学术排版',
      desc: '免等待 AI，按宋体小四、1.5 倍行距、首行缩进 2 字符与两端对齐规范排版（可撤销）',
      keywords: 'word typeset academic official 学术 公文 排版',
      actions: [
        {
          type: 'word.auto_typeset',
          title: '公文/学术规范排版',
          params: { preset: 'academic', addPageNumbers: true, formatTables: true },
        },
      ],
    },
    {
      id: 'word-tables',
      label: '美化全文表格',
      desc: '统一美化文档中所有表格为深色表头 + 斑马纹并自适应窗口列宽',
      keywords: 'word table format 表格 美化',
      actions: [
        {
          type: 'word.format_tables',
          title: '美化全文表格',
          params: {
            style: 'business',
            headerFillColor: '#1E3A8A',
            headerFontColor: '#FFFFFF',
            zebraFillColor: '#F8FAFC',
            fontName: '微软雅黑',
            fontSize: 10,
            autoFit: true,
          },
        },
      ],
    },
    {
      id: 'word-table-crosspage',
      label: '跨页断行+表头重复',
      desc: '允许全文表格跨页断行并开启首行表头跨页自动重复（避免下一页大片留白）',
      keywords: 'word table break page repeat header 跨页 断行 表头 重复',
      actions: [
        {
          type: 'word.format_tables',
          title: '开启表格跨页断行与表头重复',
          params: {
            allowBreakAcrossPages: true,
            repeatHeaderRow: true,
            headerRows: 1,
          },
        },
      ],
    },
    {
      id: 'word-track',
      label: '开启修订模式',
      desc: '开启 Word 修订留痕（Track Changes），方便修改合同/公文时逐条核对',
      keywords: 'word track changes revisions 修订',
      actions: [{ type: 'word.set_track_changes', title: '开启修订留痕', params: { enabled: true } }],
    },
    {
      id: 'word-comments',
      label: '汇总全文批注',
      desc: '提取并完整展示文档内所有审阅批注',
      keywords: 'word export comments 批注 导出 汇总',
      actions: [{ type: 'word.export_comments', title: '提取全文批注', params: {} }],
    },
  ],
  ppt: [
    {
      id: 'ppt-typeset',
      label: '全套商务蓝排版',
      desc: '免等待 AI，统一全部幻灯片背景、标题与正文字体字号及行距（可撤销）',
      keywords: 'ppt typeset theme 排版',
      actions: [{ type: 'ppt.auto_typeset', title: '全套商务蓝排版', params: { theme: 'corporate_blue' } }],
    },
    {
      id: 'ppt-audit',
      label: '一致性体检',
      desc: '扫描全套 PPT 的字体种类、过小字号(<12pt)与空白页',
      keywords: 'ppt audit consistency 体检 检查',
      actions: [{ type: 'ppt.audit_consistency', title: 'PPT 一致性体检', params: {} }],
    },
    {
      id: 'ppt-notes',
      label: '汇总演讲备注',
      desc: '提取并完整展示全套 PPT 演讲者备注',
      keywords: 'ppt export notes 备注 演讲稿',
      actions: [{ type: 'ppt.export_notes', title: '提取演讲者备注', params: {} }],
    },
  ],
  none: [],
};

export const QUICK_PROMPTS: Record<OfficeAppType, QuickPromptItem[]> = {
  excel: [
    {
      title: '整表一键排版美化',
      desc: '统一字体、深色表头、斑马纹、细边框、冻结首行与自动列宽',
      prompt: '请使用 excel.format_sheet 对当前整张工作表（USED_RANGE）进行专业商务排版美化：统一微软雅黑字体、深蓝表头白字、斑马纹底色、细边框、冻结首行并自动调整列宽与筛选。',
    },
    {
      title: '设置打印排版（横向适应一页宽）',
      desc: '配置横向纸张、所有列缩放到一页、打印表头行与页码',
      prompt: '请帮我通过 excel.page_setup 配置当前工作表的打印排版：横向纸张、所有列适应一页宽、窄边距、水平居中、打印网格线、重复首行表头并添加页码。',
    },
    {
      title: '自动生成合计公式并生成柱状图',
      desc: '添加动态 SUM 合计行列，并在空白处生成原生图表',
      prompt: '请根据当前工作表数据，自动生成动态 SUM 合计公式，并在表格旁创建一个标题清晰的原生 Excel 柱状对比图。',
    },
    {
      title: '整表清洗去重并按数值排序',
      desc: '清理空格换行、统一日期、去重并降序排列',
      prompt: '请帮我清洗整张工作表的数据：去除多余空格与换行、统一日期格式、删除重复行，并按最后一列数值降序排列。',
    },
    {
      title: '低于平均值自动高亮标红',
      desc: '自动识别数值列中的薄弱项并高亮标记',
      prompt: '请将当前数据区域中低于平均值的数值单元格高亮标红加粗，方便快速定位薄弱项。',
    },
    {
      title: '跨文档提炼一页 PPT 汇报',
      desc: '把当前表格核心结论直接生成 PowerPoint 总结页',
      prompt: '请根据当前工作表数据提炼关键结论与亮点，通过 ppt.add_slide 在 PowerPoint 中生成一页结构化汇报幻灯片并附演讲备注。',
    },
  ],
  word: [
    {
      title: '全文一键智能排版（商务风）',
      desc: '统一标题层级、正文微软雅黑/行距、页边距、页码与表格美化',
      prompt: '请使用 word.auto_typeset 对整篇 Word 文档执行商务风格的一键智能排版（preset: "business"），统一标题层级、正文字体行距、页边距、添加页码并自动美化全文表格。',
    },
    {
      title: '公文/学术规范排版',
      desc: '按中文规范设置宋体/仿宋、1.5倍行距、首行缩进2字符',
      prompt: '请对整篇 Word 文档执行学术规范排版（word.auto_typeset，preset: "academic"），正文宋体小四、1.5倍行距、首行缩进2字符、两端对齐并添加页码。',
    },
    {
      title: '重构并润色整篇文档主体',
      desc: '优化全文逻辑结构、提炼小标题并直接更新文档主体',
      prompt: '请阅读整篇 Word 文档内容，帮我优化逻辑结构、提炼清晰的各级标题与精炼表达，并通过 word.replace_document 或分段更新直接优化文档主体。',
    },
    {
      title: '统一美化全文所有表格',
      desc: '自适应窗口列宽、表头底纹加粗与斑马纹样式',
      prompt: '请使用 word.format_tables 统一美化当前文档中的所有表格，启用窗口自适应列宽、深色表头与浅灰斑马纹。',
    },
    {
      title: '光标处精准断行 / 拆分单元格',
      desc: '在表格光标位置插入软换行，或将当前单元格一分为二',
      prompt: '请检查我当前 Word 光标所在单元格和 │ 位置，先在光标处用 word.insert_break 插入软换行（如我希望拆成两格，请改用 word.edit_table_structure 的 split_cell + splitAtCursor: true）。',
    },
    {
      title: '重构表格行列与单元格数量',
      desc: '增删行列、调整表格尺寸、合并/拆分单元格或拆表',
      prompt: '请根据文档表格结构预览，使用 word.edit_table_structure 帮我调整当前表格的行列数量或合并/拆分单元格，并用 word.update_table_cells 补齐内容。',
    },
    {
      title: '学术三线表与页面分栏设置',
      desc: '设为三线表、表头跨页重复、允许跨页断行或调整纸张/分栏',
      prompt: '请使用 word.format_tables 将当前表格设置为标准三线表（borderStyle: "three_line"）、垂直居中、允许跨页断行并重复表头；如需分栏或换纸张请同时调用 word.page_setup。',
    },
    {
      title: '润色选中段落或添加审阅批注',
      desc: '针对当前选中段落进行专业表达优化',
      prompt: '请帮我润色并精简当前选中的 Word 段落，使语气更专业流畅，并用替换选区直接写回。',
    },
  ],
  ppt: [
    {
      title: '全套 PPT 一键统一排版',
      desc: '统一全部幻灯片背景色、标题/正文字体字号与行距',
      prompt: '请使用 ppt.auto_typeset 对全套 PowerPoint 演示文稿执行一键统一商务蓝排版（theme: "corporate_blue"），统一所有页面的背景、标题与正文字体字号及行距。',
    },
    {
      title: '提炼优化当前页文案结构',
      desc: '精简为适合演示的高冲击力要点并直接更新',
      prompt: '请把当前幻灯片正文精炼成条理清晰的演示要点（每条不超过 15 字），并直接更新到文本框。',
    },
    {
      title: '基于全文大纲新建总结页',
      desc: '结合整套 PPT 大纲在末尾生成结构化总结幻灯片',
      prompt: '请结合全套演示文稿的大纲内容，在末尾新建一页结构化的核心总结幻灯片，并附带约 120 字的演讲者备注。',
    },
    {
      title: '插入结构化数据对比表格',
      desc: '在当前页插入带深色表头的原生 PPT 表格',
      prompt: '请将当前幻灯片的核心对比信息整理成清晰的表格，使用 ppt.add_table 直接插入到幻灯片中。',
    },
  ],
  none: [
    {
      title: '了解全文操控与智能排版能力',
      desc: '打开任意 Excel / Word / PowerPoint 文档即可直接操控',
      prompt: '请简洁介绍你可以帮我完成哪些 Excel、Word、PowerPoint 的文件主体操控与一键排版功能？',
    },
  ],
};

export const WEB_QUICK_PILLS: Record<OfficeAppType, WebQuickPillItem[]> = {
  excel: [
    { label: '整表一键排版', prompt: '使用 excel.format_sheet 对整张工作表进行商务美化排版（统一字体、深色表头、斑马纹、边框、冻结首行与自动列宽）' },
    { label: '横向打印排版', prompt: '使用 excel.page_setup 设置横向纸张、所有列适应一页宽、窄边距与打印网格线' },
    { label: '+ 合计公式', prompt: '在表格右侧或下方自动写入动态 SUM 合计公式并设置千分位格式' },
    { label: '清洗去重', prompt: '清洗整表数据：去除多余空格、统一日期并删除重复行' },
    { label: '生成柱状图', prompt: '基于表格数据在右侧空白处生成原生 Excel 柱状对比图' },
  ],
  word: [
    { label: '全文智能排版', prompt: '使用 word.auto_typeset 对整篇 Word 文档执行商务风格一键排版并添加页码、美化表格' },
    { label: '学术/公文排版', prompt: '使用 word.auto_typeset 对整篇文档执行学术规范排版（宋体小四、1.5倍行距、首行缩进2字符）' },
    { label: '光标处断行', prompt: '根据我当前 Word 光标位置（│），使用 word.insert_break（breakType: "line"）在选定位置插入软换行' },
    { label: '拆单元格/改行列', prompt: '使用 word.edit_table_structure 在光标处拆分单元格或调整当前表格行列数量' },
    { label: '跨页断行/三线表', prompt: '使用 word.format_tables 开启表格允许跨页断行与表头重复，或改为标准三线表（borderStyle: "three_line"）' },
    { label: '美化全文表格', prompt: '使用 word.format_tables 统一美化文档中的全部表格并自适应列宽' },
    { label: '重构润色全文', prompt: '优化整篇文档的逻辑结构与标题层级，并通过 word.replace_document 写回文档主体' },
  ],
  ppt: [
    { label: '全套统一排版', prompt: '使用 ppt.auto_typeset 对全套 PPT 执行统一商务蓝排版（统一背景、标题与正文字体字号及行距）' },
    { label: '提炼当前页要点', prompt: '把当前幻灯片正文精炼成条理清晰的汇报要点并更新文本框' },
    { label: '新建总结页', prompt: '结合全套 PPT 大纲在末尾新建总结幻灯片并写演讲备注' },
    { label: '插入数据表格', prompt: '将当前页信息整理成结构化表格并通过 ppt.add_table 插入幻灯片' },
  ],
  none: [
    { label: '生成操作方案', prompt: '帮我分析当前办公需求并生成标准化 Office 操作方案' },
  ],
};
