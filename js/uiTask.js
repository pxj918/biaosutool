/**
 * UITask —— 任务弹窗（进度 + 结果）公共组件（ES5，自包含，无依赖）
 * ============================================================
 * 全项目所有"点了要跑一会儿"的功能，统一用它报进度、报结果：
 *   处理中：转圈 + 标题 + 明细（x / y 单位：文件名）+ 不定/确定进度条 + 提示条
 *   结束态：✔ 成功 / ! 部分成功 / ✕ 失败；只有成功才读秒自动关
 *           **成功只显示标题**（"PDF 已插入完成"）——明细交给底部状态条，
 *           3 秒读不完的话等于没提示；部分成功 / 失败仍完整显示原因
 *
 * 为什么要它：项目里原本并存 9 份各自实现的弹窗（批量导出 3 份、批量插入 4 份、
 *   图片处理 1 份、表格处理 1 份）+ 3 套状态区组件，交互与样式已经漂移。
 *   现在只有这一份实现，"显示什么"交给下方 PROFILES 里各功能自己的档案。
 *
 * 用法（三步）：
 *   1) 面板 HTML 按相对路径引入本文件（ui/x/y.html 用 ../../../js/uiTask.js）：
 *        <script src="../../js/uiTask.js"></script>
 *   2) 点执行按钮时立刻开一个任务：
 *        var t = UITask.start('insert.word');
 *   3) 处理中更新、结束报结果（done / warn / error 三选一）：
 *        t.stage('正在解析第 2/5 个文件…');
 *        t.total(12);
 *        t.progress(3, 12, 'A合同.docx');   → "3 / 12 个文件：A合同.docx"
 *        t.done('共 12 个 Word 文件已插入到光标位置。');
 *
 * 简化写法（同步 + 一个结果就够的场景）：
 *        UITask.run('bjgn.headerFooter', function (t) {
 *          t.stage('正在删除页眉页脚…');
 *          var n = doWork();
 *          t.done('已删除 ' + n + ' 处页眉页脚');
 *        });
 *   run() 内部负责：立刻显示 → 让出一拍 → try/catch（异常自动转失败态）。
 *
 * 【停止】处理中右上角有一个 ✕，按 Esc 同效：
 *   用户点它的意思是"不想再改了" —— 遮罩当场消失，不弹任何结果、不回滚、
 *   已改的保留，正在改的改到哪算哪。业务侧只需要在循环的每个让出点加一句：
 *        if (TASK.cancelled()) { 调自己的收尾函数; return; }
 *   注意：什么清理都不做会留下三个"假死"后遗症（不是内容问题，是状态问题）——
 *   ScreenUpdating 还是 false（文档从此不重绘）、撤销记录没关、临时文件没删。
 *   这三件事各功能都已经写在它自己的 restore()/endSession() 里了，叫一次即可。
 *   逐块同步跑完、点了也来不及响应的功能（文转表、便捷功能那一批），
 *   用 start(id, { stoppable: false }) 把 ✕ 藏掉，别给假按钮。
 *   代码里也可以主动停：UITask.stop()（没有任务在跑时静默忽略）。
 *
 * 【重要约定】
 *   · 前置校验（未选文件 / 未打开文档 / 光标在表格内…）**不要**弹窗，
 *     沿用底部状态区 UIStatus 或按钮旁一行字 —— 弹窗只用于"真的跑起来了"。
 *   · 长循环必须分片让出（每处理一个单位 setTimeout 0），
 *     否则主线程被占住，弹窗里的数字和转圈都是静止的，等于没弹。
 *   · 结束报的文案必须带数字（成功几个、失败几个、失败原因第一条）。
 *   · 任何未预期异常都要走到 error()，同时在 finally 里恢复
 *     ScreenUpdating / 撤销记录 / 临时文件，不能让弹窗一直转圈。
 *
 * 关闭规则：**只有成功**才读秒（3 秒自动关）；部分成功与失败都不读秒，
 *   必须由用户点「关闭」（或按 Esc / 点遮罩）自己收起 —— 失败原因长，读秒关掉等于没提示。
 *   结果态点遮罩任意处、点按钮、按 Esc 都能立刻关。
 * ============================================================
 */
var UITask = (function () {
  var STYLE_ID = 'uiTaskStyle';

  /* 处理中固定提示（进度条下方一行，全项目统一一句）
     为什么不放在 PROFILES 里逐条配：同一个"别动文档"的约束，
     各功能原来写成了 5 种说法（请不要点击、请不要操作文档、请勿撤销…），
     用户每次看到的规则都不一样。统一成一句，改文案也只改这一处。
     结果态（✔ / ! / ✕）自动隐藏，弹窗回到原来的紧凑高度。 */
  var HINT_RUNNING = '处理过程中请勿滚动、编辑、切换文档';

  /* ============================================================
   * 一、功能档案：每个功能的提示文案（"显示什么"全在这里）
   * ------------------------------------------------------------
   * 字段：
   *   name    功能名（弹窗标题前缀，调试与 demo 用）
   *   unit    进度单位（个文件 / 张图片 / 页 / 张表格 / 处 / 段 / 项 / 条 …）
   *   running 处理中标题
   *   prep    初始明细（还没拿到总数时）
   *   ok      成功标题
   *   warn    部分成功标题
   *   fail    失败标题
   *   tip     历史字段：处理中提示文案。**已不展示**——弹窗统一显示
   *           HINT_RUNNING（处理过程中请勿滚动、编辑、切换文档），
   *           避免同一约束几十种说法。个别功能要临时换一句，用
   *           start(id, { hint: '...' }) 覆盖；传 '' 表示这一轮不要提示条。
   * 新增功能：在这里加一条，调用 UITask.start 时传这个 id 即可。
   * 调用点可用 start(id, {...}) 覆盖任意字段（例如同一按钮有不同的成功措辞）。
   * ============================================================ */
  var PROFILES = {
    /* ---------- 批量插入 ---------- */
    'insert.word': {
      name: '批量插入 · Word 文件', unit: '个文件',
      running: '正在插入 Word 文件…', prep: '正在准备文件…',
      ok: 'Word 文件已插入完成', warn: '插入完成（有失败项）', fail: '插入失败',
      tip: '插入过程中请不要点击、滚动或编辑文档'
    },
    'insert.pdf': {
      name: '批量插入 · PDF 文件', unit: '页',
      running: '正在插入 PDF…', prep: '正在准备…',
      ok: 'PDF 已插入完成', warn: '插入完成（有失败项）', fail: '插入失败',
      tip: '正在逐页转成图片，请不要操作文档'
    },
    'insert.img': {
      name: '批量插入 · 文件夹图片', unit: '张图片',
      running: '正在插入文件夹图片…', prep: '正在读取图片文件…',
      ok: '文件夹图片已插入完成', warn: '插入完成（有失败项）', fail: '插入失败',
      tip: '插入过程中请不要点击、滚动或编辑文档'
    },
    'insert.grid': {
      name: '批量插入 · 图片多列多行', unit: '张图片',
      running: '正在插入图片…', prep: '正在读取图片文件…',
      ok: '图片已插入完成', warn: '插入完成（有失败项）', fail: '插入失败',
      tip: '正在排版表格，请不要操作文档'
    },

    /* ---------- 批量导出 ---------- */
    'export.page': {
      name: '批量导出 · 导出选中页', unit: '个文件',
      running: '正在导出选中页…', prep: '正在准备内容…',
      ok: '导出完成', warn: '已导出（有提示）', fail: '导出失败',
      tip: '导出过程中请不要修改或切换文档'
    },
    'export.split': {
      name: '批量导出 · 拆分文档', unit: '个文档',
      running: '正在拆分文档…', prep: '正在识别标题…',
      ok: '拆分完成', warn: '拆分完成（有未成功的）', fail: '拆分失败',
      tip: '拆分过程中请不要修改或切换文档'
    },
    'export.pdf': {
      name: '批量导出 · 导出 PDF', unit: '个 PDF',
      running: '正在导出 PDF…', prep: '正在准备…',
      ok: '导出完成', warn: '已导出（有提示）', fail: '导出失败',
      tip: '导出过程中请不要修改或切换文档'
    },

    /* ---------- 图片处理 ---------- */
    'img.size': {
      name: '图片处理 · 外观调整', unit: '张图片',
      running: '正在调整图片外观…', prep: '正在收集图片…',
      ok: '外观调整完成', warn: '处理完成（有提示）', fail: '处理未完成',
      tip: '处理过程中请不要编辑文档，否则会中断'
    },
    'img.zip': {
      name: '图片处理 · 图片压缩', unit: '张图片',
      running: '正在压缩图片…', prep: '正在准备压缩…',
      ok: '图片压缩完成', warn: '压缩完成（有提示）', fail: '压缩未完成',
      tip: '压缩过程中请不要编辑文档，否则会中断'
    },
    /* 「统计图片 · 估算三档效果」：只读分析，不动文档。
       结果写回卡片里的三档对比，弹窗只负责报"分析到第几张"的进度。 */
    'img.scan': {
      name: '图片处理 · 图片分析', unit: '张图片',
      running: '正在分析图片…', prep: '正在读取文档…',
      ok: '图片分析完成', warn: '分析完成（有提示）', fail: '图片分析未完成',
      tip: '分析过程中请不要编辑文档，否则会中断'
    },

    /* ---------- 表格处理 ---------- */
    'table.run': {
      name: '表格处理', unit: '张表格',
      running: '正在批量处理表格…', prep: '正在收集表格…',
      ok: '表格处理完成', warn: '处理完成（有提示）', fail: '表格处理失败',
      tip: '处理过程中请不要编辑表格，否则会中断'
    },

    /* ---------- 图表处理 ---------- */
    'chart.block': {
      name: '图表处理 · 插入空白行列', unit: '行',
      running: '正在插入空白行列…', prep: '正在读取光标位置…',
      ok: '空白行列已插入', warn: '已插入（有提示）', fail: '插入失败',
      tip: '请把光标停在目标单元格内再执行'
    },
    'chart.fill': {
      name: '图表处理 · 图片铺满单元格', unit: '张表格',
      running: '正在让图片铺满单元格…', prep: '正在扫描表格…',
      ok: '图片已铺满单元格', warn: '处理完成（有提示）', fail: '处理未完成',
      tip: '处理过程中请不要编辑文档，否则会中断'
    },
    'chart.size': {
      name: '图表处理 · 图片统一尺寸', unit: '张图片',
      running: '正在统一图片尺寸…', prep: '正在读取第一张图片…',
      ok: '图片尺寸已统一', warn: '处理完成（有提示）', fail: '处理未完成',
      tip: '仅处理选中区域内的图片'
    },
    'chart.bhy': {
      name: '图表处理 · 表格合一', unit: '行',
      running: '正在把表中表合并进外层表格…', prep: '正在读取选中的表中表…',
      ok: '表格已合并', warn: '合并完成（有提示）', fail: '合并未完成',
      tip: '只处理你选中的那一张表中表'
    },

    /* ---------- 序号处理 ---------- */
    'num.clearSel': {
      name: '序号处理 · 清除选中序号', unit: '处',
      running: '正在清除选中序号…', prep: '正在读取选中内容…',
      ok: '选中序号已清除', warn: '已清除（有提示）', fail: '清除失败',
      tip: '只处理选中范围内的序号'
    },
    'num.clearTitle': {
      name: '序号处理 · 清除标题序号', unit: '处',
      running: '正在清除标题序号…', prep: '正在扫描标题…',
      ok: '标题序号已清除', warn: '已清除（有提示）', fail: '清除失败',
      tip: '处理过程中请不要编辑文档'
    },
    'num.auto': {
      name: '序号处理 · 自动序号转手动', unit: '段',
      running: '正在把自动序号转成手动…', prep: '正在扫描段落…',
      ok: '序号已转为手动', warn: '转换完成（有提示）', fail: '转换失败',
      tip: '转换后可用 Ctrl+Z 整体撤销'
    },
    'num.table': {
      name: '序号处理 · 表格加序号', unit: '行',
      running: '正在给表格加序号…', prep: '正在读取表格…',
      ok: '表格序号已生成', warn: '生成完成（有提示）', fail: '生成失败',
      tip: '处理过程中请不要编辑表格'
    },
    'num.add': {
      name: '序号处理 · 添加序号', unit: '段',
      running: '正在添加序号…', prep: '正在扫描段落…',
      ok: '序号已添加', warn: '添加完成（有提示）', fail: '添加失败',
      tip: '请勿在处理过程中撤销'
    },
    'num.head': {
      name: '序号处理 · 批量添加标题编号', unit: '个标题',
      running: '正在添加标题编号…', prep: '正在扫描标题…',
      ok: '标题编号已添加', warn: '添加完成（有提示）', fail: '添加失败',
      tip: '请勿在处理过程中撤销'
    },
    /* 同一功能的「读取」阶段单独一条档案：只读扫描，不改文档。
       不共用 num.head 是因为它的 running 是"正在添加标题编号…"，
       用户只是读取却看到"正在添加"会以为文档已经被改；进度单位也不同
       （扫描以"段"推进，写入以"个标题"推进）。 */
    'num.headRead': {
      name: '序号处理 · 读取标题', unit: '段',
      running: '正在读取文档标题…', prep: '正在读取段落…',
      ok: '标题读取完成', warn: '读取完成（有提示）', fail: '读取失败',
      tip: '读取过程中请勿编辑文档'
    },

    /* ---------- 文转表 ---------- */
    'wtz.a': {
      name: '文转表 · A 排版', unit: '段',
      running: '正在按 A 排版转换…', prep: '正在读取选中内容…',
      ok: 'A 排版转换完成', warn: '转换完成（有提示）', fail: '转换失败',
      tip: '转换过程中请不要编辑文档'
    },
    'wtz.b': {
      name: '文转表 · B 排版', unit: '段',
      running: '正在按 B 排版转换…', prep: '正在读取选中内容…',
      ok: 'B 排版转换完成', warn: '转换完成（有提示）', fail: '转换失败',
      tip: '转换过程中请不要编辑文档'
    },

    /* ---------- Ai 格式转换 ---------- */
    'md.convert': {
      name: 'Ai 格式转换 · Markdown 转 Word', unit: '段',
      running: '正在把 Markdown 转成 Word…', prep: '正在解析 Markdown…',
      ok: 'Markdown 已转成 Word 并插入光标处', warn: '转换完成（有提示）', fail: '转换失败',
      tip: '转换过程中请不要移动光标'
    },

    /* ---------- 清理格式 ---------- */
    'clean.blank': {
      name: '清理格式 · 空白内容', unit: '处',
      running: '正在清理空白内容…', prep: '正在扫描空白…',
      ok: '空白内容已清理', warn: '清理完成（有提示）', fail: '清理失败',
      tip: '清理后可用 Ctrl+Z 撤销'
    },
    'clean.sep': {
      name: '清理格式 · 分隔符', unit: '处',
      running: '正在清理分隔符…', prep: '正在扫描分隔符…',
      ok: '分隔符已清理', warn: '清理完成（有提示）', fail: '清理失败',
      tip: '清理后可用 Ctrl+Z 撤销'
    },
    'clean.text': {
      name: '清理格式 · 文字格式', unit: '处',
      running: '正在清理文字格式…', prep: '正在扫描文字格式…',
      ok: '文字格式已清理', warn: '清理完成（有提示）', fail: '清理失败',
      tip: '清理后可用 Ctrl+Z 撤销'
    },
    'clean.obj': {
      name: '清理格式 · 对象', unit: '处',
      running: '正在清理对象…', prep: '正在扫描对象…',
      ok: '对象已清理', warn: '清理完成（有提示）', fail: '清理失败',
      tip: '清理后可用 Ctrl+Z 撤销'
    },
    'clean.unify': {
      name: '清理格式 · 统一格式', unit: '处',
      running: '正在统一格式…', prep: '正在读取取样格式…',
      ok: '格式已统一', warn: '统一完成（有提示）', fail: '统一失败',
      tip: '以选中内容第一段为基准'
    },

    /* ---------- 便捷功能 ---------- */
    'bjgn.tocImg': {
      name: '便捷功能 · 清除目录上的图片', unit: '处',
      running: '正在清除目录上的图片…', prep: '正在定位目录…',
      ok: '目录图片已清除', warn: '已清除（有提示）', fail: '清除失败',
      tip: '只处理目录区域内的图片'
    },
    'bjgn.tocBlank': {
      name: '便捷功能 · 清除目录导航空白', unit: '处',
      running: '正在清除目录导航空白…', prep: '正在读取目录…',
      ok: '目录空白已清除', warn: '已清除（有提示）', fail: '清除失败',
      tip: '处理后导航窗格会更干净'
    },
    'bjgn.headerFooter': {
      name: '便捷功能 · 批量删除页眉页脚', unit: '处',
      running: '正在删除页眉页脚…', prep: '正在读取节…',
      ok: '页眉页脚已删除', warn: '已删除（有提示）', fail: '删除失败',
      tip: '删除后可用 Ctrl+Z 撤销'
    },
    'bjgn.punct': {
      name: '便捷功能 · 英文标点转中文', unit: '处',
      running: '正在转换标点…', prep: '正在扫描标点…',
      ok: '标点已转换', warn: '转换完成（有提示）', fail: '转换失败',
      tip: '只转换正文中的英文标点'
    },
    'bjgn.money': {
      name: '便捷功能 · 金额转大写', unit: '个',
      running: '正在转换金额…', prep: '正在扫描选中内容…',
      ok: '金额已转换', warn: '转换完成（有提示）', fail: '转换失败',
      tip: '先选中包含金额的内容再执行；替换后可用 Ctrl+Z 撤销'
    },
    'bjgn.styleSlim': {
      name: '便捷功能 · 删除多余样式', unit: '个样式',
      running: '正在清理多余样式…', prep: '正在读取样式表…',
      ok: '多余样式已清理', warn: '清理完成（有提示）', fail: '清理失败',
      tip: '会先导出新文档，原文档不受影响'
    },
    'bjgn.color': {
      name: '便捷功能 · 以色换色', unit: '处',
      running: '正在批量替换颜色…', prep: '正在读取替换规则…',
      ok: '颜色已替换', warn: '替换完成（有提示）', fail: '替换失败',
      tip: '替换后可用 Ctrl+Z 撤销'
    },
    'bjgn.clip': {
      name: '便捷功能 · 剪切板信息录入', unit: '条',
      running: '正在插入信息…', prep: '正在读取待插入信息…',
      ok: '信息已插入', warn: '已插入（有提示）', fail: '插入失败',
      tip: '插入位置为你点按钮时的光标处'
    },
    'bjgn.landscape': {
      name: '便捷功能 · 插入横向页', unit: '页',
      running: '正在插入横向页…', prep: '正在读取页面设置…',
      ok: '横向页已插入', warn: '已插入（有提示）', fail: '插入失败',
      tip: '插入后可用 Ctrl+Z 撤销'
    },
    'bjgn.sme': {
      name: '便捷功能 · 中小企业声明函', unit: '项',
      running: '正在填写声明函…', prep: '正在读取填写内容…',
      ok: '声明函已填写', warn: '填写完成（有提示）', fail: '填写失败',
      tip: '填写后请核对金额与项目名称'
    },
    'bjgn.bgcp': {
      name: '便捷功能 · 本国产品声明函', unit: '条',
      running: '正在填写声明函…', prep: '正在读取产品信息…',
      ok: '声明函已填写', warn: '填写完成（有提示）', fail: '填写失败',
      tip: '填写后请核对产品名称与生产厂信息'
    },
    'bjgn.qzghz': {
      name: '便捷功能 · 签字盖章汇总', unit: '段',
      running: '正在扫描全文…', prep: '正在读取文档…',
      ok: '扫描完成', warn: '扫描完成（有提示）', fail: '扫描失败',
      tip: '长文档按段落推进，可随时停止'
    },

    /* 标题及大纲处理：三张卡各自独立，一条功能一条档案 */
    'bjgn.titleOutline.conv': {
      name: '便捷功能 · 标题大纲互转', unit: '段',
      running: '正在互转标题与大纲…', prep: '正在读取标题结构…',
      ok: '标题大纲已互转', warn: '转换完成（有提示）', fail: '转换失败',
      tip: '转换后可用 Ctrl+Z 撤销'
    },
    'bjgn.titleOutline.body': {
      name: '便捷功能 · 去除标题 / 大纲级别', unit: '段',
      running: '正在设为正文…', prep: '正在读取标题结构…',
      ok: '已设为正文', warn: '处理完成（有提示）', fail: '处理失败',
      tip: '只把标题改回正文，保留原有格式'
    },
    'bjgn.titleOutline.level': {
      name: '便捷功能 · 升级 / 降级标题', unit: '段',
      running: '正在升降标题级别…', prep: '正在读取标题结构…',
      ok: '标题级别已调整', warn: '调整完成（有提示）', fail: '调整失败',
      tip: '按导航大纲级别判级；标题1 不升级、标题9 不降级'
    },
    'bjgn.generic': {
      name: '便捷功能', unit: '项',
      running: '正在处理…', prep: '正在准备…',
      ok: '处理完成', warn: '处理完成（有提示）', fail: '执行失败',
      tip: '处理过程中请不要操作文档'
    },
    'bjgn.index': {
      name: '便捷功能 · 评分索引表', unit: '条',
      running: '正在写入索引页码…', prep: '正在读取索引表…',
      ok: '索引已写入', warn: '写入完成（有提示）', fail: '写入失败',
      tip: '页码取自当前文档的实际分页'
    }
  };

  /* 缺省档案：调用点写了没登记的 id 也不至于报错，文案退化为通用说法 */
  var DEFAULT_PROFILE = {
    name: '处理任务', unit: '项',
    running: '正在处理…', prep: '正在准备…',
    ok: '处理完成', warn: '处理完成（有提示）', fail: '处理失败',
    tip: '处理过程中请不要操作文档'
  };

  /* ============================================================
   * 二、样式（全部 uit- 前缀，只注入一次，不写任何全局标签选择器）
   * ============================================================ */
  var CSS =
    '.uit-mask{position:fixed;left:0;top:0;right:0;bottom:0;z-index:999;' +
      'background:rgba(22,32,48,.46);display:none;padding:18px;' +
      '-webkit-align-items:center;align-items:center;-webkit-justify-content:center;justify-content:center;}' +
    '.uit-mask.show{display:-webkit-flex;display:flex;}' +
    '.uit-box{width:100%;max-width:300px;background:#fff;border-radius:10px;padding:16px 16px 13px;' +
      'box-shadow:0 8px 26px rgba(16,28,48,.28);text-align:center;position:relative;' +
      'font-family:"Microsoft YaHei","PingFang SC",sans-serif;}' +
    /* 转圈 */
    '.uit-spin{width:26px;height:26px;margin:2px auto 10px;border-radius:50%;' +
      'border:3px solid #dbe3ee;border-top-color:#1f4e9c;' +
      '-webkit-animation:uitSpin .8s linear infinite;animation:uitSpin .8s linear infinite;}' +
    '@-webkit-keyframes uitSpin{to{-webkit-transform:rotate(360deg);}}' +
    '@keyframes uitSpin{to{transform:rotate(360deg);}}' +
    /* 结果圆标 */
    '.uit-ic{width:26px;height:26px;margin:2px auto 8px;border-radius:50%;display:none;' +
      '-webkit-align-items:center;align-items:center;-webkit-justify-content:center;justify-content:center;' +
      'font-size:15px;font-weight:700;line-height:1;}' +
    '.uit-ic.ok{display:-webkit-flex;display:flex;background:#e8f7ee;color:#2e7d32;border:1px solid #b7e3c6;}' +
    '.uit-ic.warn{display:-webkit-flex;display:flex;background:#fff7e6;color:#9a6700;border:1px solid #f0d9a8;}' +
    '.uit-ic.error{display:-webkit-flex;display:flex;background:#fdecea;color:#b53b34;border:1px solid #f0b9b5;}' +
    /* 标题 / 明细 / 提示条 */
    '.uit-title{font-size:13px;font-weight:600;color:#20242b;margin-bottom:4px;}' +
    '.uit-sub{font-size:12px;color:#5a6474;line-height:1.6;word-break:break-all;white-space:pre-line;}' +
    /* 处理中提示条：浅黄底 + 橙字，与面板底部"提示：…"同一套视觉语言 */
    '.uit-tip{font-size:11px;color:#9a6700;background:#fff7e6;border:1px solid #f0d9a8;border-radius:5px;' +
      'padding:5px 7px;margin-top:10px;line-height:1.5;text-align:center;}' +
    /* 进度条 */
    '.uit-bar{height:5px;background:#eef1f5;border-radius:3px;overflow:hidden;margin-top:10px;}' +
    '.uit-bar i{display:block;height:100%;width:0;background:#2c6bd1;border-radius:3px;' +
      'transition:width .18s linear;}' +
    '.uit-bar.indet i{width:38%;-webkit-animation:uitSlide 1.1s ease-in-out infinite;' +
      'animation:uitSlide 1.1s ease-in-out infinite;}' +
    '@-webkit-keyframes uitSlide{0%{-webkit-transform:translateX(-100%);}100%{-webkit-transform:translateX(263%);}}' +
    '@keyframes uitSlide{0%{transform:translateX(-100%);}100%{transform:translateX(263%);}}' +
    /* 关闭按钮 */
    '.uit-btn{margin-top:11px;width:100%;padding:7px 0;font:inherit;font-size:12px;' +
      'border:1px solid #c9d2de;border-radius:6px;background:#f7f9fc;color:#37475c;' +
      'cursor:pointer;display:none;}' +
    '.uit-btn:hover{background:#eef1f5;}' +
    /* 右上角「停止」：只在处理中出现（结果态隐藏，那里有「关闭」）。
       用户点它就是"不想再改了"——立刻收手，已改的保留，不弹任何结果。 */
    '.uit-x{position:absolute;top:4px;right:5px;width:20px;height:20px;margin:0;padding:0;' +
      'border:0;background:transparent;color:#a8b1bd;font:inherit;font-size:14px;line-height:20px;' +
      'text-align:center;cursor:pointer;border-radius:4px;display:none;}' +
    '.uit-x:hover{background:#fdecea;color:#b53b34;}';

  function head() {
    return document.getElementsByTagName('head')[0] || document.documentElement;
  }

  function ensureStyle() {
    if (document.getElementById(STYLE_ID)) { return; }
    var style = document.createElement('style');
    style.id = STYLE_ID;
    style.type = 'text/css';
    try { style.appendChild(document.createTextNode(CSS)); } catch (e) { style.textContent = CSS; }
    try { head().appendChild(style); } catch (e) {}
  }

  /* ============================================================
   * 三、DOM（组件自建，面板不用写任何标签）
   * ============================================================ */
  var el = null;   // { mask, box, spin, ic, title, sub, tip, barWrap, bar, btn, x }

  function build() {
    if (el) { return el; }
    ensureStyle();
    var mask = document.createElement('div');
    mask.className = 'uit-mask';
    var box = document.createElement('div');
    box.className = 'uit-box';

    var spin = document.createElement('div'); spin.className = 'uit-spin';
    var ic = document.createElement('div'); ic.className = 'uit-ic';
    var title = document.createElement('div'); title.className = 'uit-title';
    var sub = document.createElement('div'); sub.className = 'uit-sub';
    var tip = document.createElement('div'); tip.className = 'uit-tip';
    var barWrap = document.createElement('div'); barWrap.className = 'uit-bar indet';
    var bar = document.createElement('i');
    var btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'uit-btn';
    btn.textContent = '关闭';

    /* 右上角停止按钮（✕）：处理中才显示。点它 / 按 Esc 都是同一个动作 */
    var x = document.createElement('button');
    x.type = 'button';
    x.className = 'uit-x';
    x.textContent = '✕';
    x.title = '停止处理（Esc）';

    barWrap.appendChild(bar);
    box.appendChild(spin);
    box.appendChild(ic);
    box.appendChild(title);
    box.appendChild(sub);
    box.appendChild(barWrap);
    /* 提示条放在进度条之后：阅读顺序 = 在做什么 → 到哪了 → 期间别乱动 */
    box.appendChild(tip);
    box.appendChild(btn);
    box.appendChild(x);
    mask.appendChild(box);
    try { (document.body || document.documentElement).appendChild(mask); } catch (e) {}

    el = { mask: mask, box: box, spin: spin, ic: ic, title: title, sub: sub,
           tip: tip, barWrap: barWrap, bar: bar, btn: btn, x: x };

    /* 状态同时写到 DOM 上（data-state）：
       兜底关闭逻辑只认 DOM，不依赖内部变量 —— 万一变量被异常路径弄乱，
       用户点一下照样能关掉，不会出现"弹窗关不掉"。 */
    mask.setAttribute('data-state', '');

    /* 结果态点遮罩 / 点按钮关闭；
       处理中点遮罩仍然没反应（防误触），唯一出口是右上角 ✕（见 stop()）。
       ✕ 的点击正常由下面 document 捕获阶段的处理器直接吃掉并处理，
       这里的 onclick 只是"捕获处理器没装上"时的兜底（老内核 / 例外分支）。 */
    mask.onclick = function () { if (isResultShown()) { close(); } };
    btn.onclick = function () { if (isResultShown()) { close(); } };
    x.onclick = function () { stop(); };

    /* ★ 兜底：整页捕获阶段的点击 / 键盘。
       为什么要它：真机（WPS 的 CEF）里实测过「固定定位的遮罩收不到点击」和
       「点击穿透到遮罩背后的面板按钮」两种情况 —— 表现就是弹窗点关闭没反应。
       在 document 捕获阶段处理，能把这两种情况都兜住：
         · 结果态 → 关掉弹窗，并把这次点击吃掉，防止穿透后又触发一次执行；
         · 处理中 → 只吃点击（相当于一个可靠的遮罩），不做别的。 */
    try {
      document.addEventListener('click', function (e) {
        var st = mask.getAttribute('data-state');
        if (st !== 'result' && st !== 'running') { return; }
        /* ★ 右上角 ✕ 必须特别处理：本处理器在 document 捕获阶段，
           下面的 stopPropagation 会让事件根本到不了按钮本身（CEF 里实测过）。
           所以先认人：点的是 ✕ → 这里直接把停止做完，并且**把这次点击吃掉**。
           为什么不放它继续走到 mask.onclick —— 同步块跑完的那种功能，用户点 ✕
           时活儿其实已经干完了（点击要排队到块结束才被处理）。这时停止是空操作，
           若还让点击冒泡到遮罩，就会把"转换完成"的结果弹窗顺手关掉，
           用户以为停住了、其实已经改完。吃掉它，结果就留在屏幕上。 */
        if (x && e && (e.target === x || (x.contains && x.contains(e.target)))) {
          try { if (e.stopPropagation) { e.stopPropagation(); } } catch (eX1) {}
          try { if (e.preventDefault) { e.preventDefault(); } } catch (eX2) {}
          stop();
          return;
        }
        try { if (e && e.stopPropagation) { e.stopPropagation(); } } catch (e1) {}
        try { if (e && e.preventDefault) { e.preventDefault(); } } catch (e2) {}
        if (st === 'result') { close(); }
      }, true);
    } catch (e3) {}

    /* 键盘兜底：Esc / Enter / Space 关结果态（有些机器上鼠标事件不灵） */
    try {
      document.addEventListener('keydown', function (e) {
        var k = e && (e.key || e.keyCode);
        var isEsc = (k === 'Escape' || k === 27);
        var isOk = (k === 'Enter' || k === 13 || k === ' ' || k === 32);
        /* 处理中按 Esc = 停止（要的"随时能停"）；Esc 在结果态仍然是关闭 */
        if (isEsc && mask.getAttribute('data-state') === 'running') {
          try { if (e.preventDefault) { e.preventDefault(); } } catch (e6) {}
          stop();
          return;
        }
        if ((isEsc || isOk) && isResultShown()) {
          try { if (e.preventDefault) { e.preventDefault(); } } catch (e4) {}
          close();
        }
      }, true);
    } catch (e5) {}
    return el;
  }

  /** 当前是否显示着"结果态"（只认 DOM 上的 data-state，不依赖 cur） */
  function isResultShown() {
    if (!el || !el.mask) { return false; }
    if (el.mask.getAttribute('data-state') !== 'result') { return false; }
    return (' ' + el.mask.className + ' ').indexOf(' show ') >= 0;
  }

  /* ============================================================
   * 四、状态机：idle → running → result → closed
   * ============================================================ */
  var cur = null;   // 当前任务：{ id, prof, state, timer, left, total }

  function clearTimer(t) {
    if (t && t.timer) { try { clearInterval(t.timer); } catch (e) {} t.timer = 0; }
  }

  function num(n) { var v = Number(n); return isFinite(v) ? v : 0; }

  /** 文字统一走 textContent（用户文件名可能含 < > &，绝不能拼 innerHTML） */
  function setText(node, text) {
    if (node) { node.textContent = (text === undefined || text === null) ? '' : String(text); }
  }

  /** 标签过长会撑变形，截到 26 字 */
  function clipLabel(s) {
    var t = String(s || '');
    return t.length > 26 ? (t.substring(0, 26) + '…') : t;
  }

  function start(id, overrides) {
    var prof = PROFILES[id] || DEFAULT_PROFILE;
    var o = overrides || {};
    var p = {};
    for (var k in prof) { if (Object.prototype.hasOwnProperty.call(prof, k)) { p[k] = prof[k]; } }
    for (var k2 in o) { if (Object.prototype.hasOwnProperty.call(o, k2)) { p[k2] = o[k2]; } }

    /* 同一时刻只允许一个任务弹窗：旧任务先关掉（否则两层遮罩叠着） */
    if (cur && cur.state !== 'closed') { close(); }

    var d = build();
    /* cancelled / startedAt 供「停止」用：startedAt 用于忽略任务刚起来那一瞬的
       迟到点击（挡住同步块的那次点击，会在任务换新之后才被处理）。 */
    var t = { id: id, prof: p, state: 'running', timer: 0, left: 0, total: 0,
              cancelled: false, startedAt: (new Date()).getTime() };

    t.state = 'running';
    d.mask.className = 'uit-mask show';
    try { d.mask.setAttribute('data-state', 'running'); } catch (eS) {}
    try { d.mask.setAttribute('data-feature', String(id || '')); } catch (e) {}
    d.spin.style.display = '';
    d.ic.className = 'uit-ic';
    setText(d.ic, '');
    setText(d.title, o.title || p.running);
    setText(d.sub, o.stage || p.prep);
    /* 上一轮若是成功态，sub 被隐藏过；新一轮必须复位，否则进度文字不显示 */
    d.sub.style.display = '';
    d.title.style.marginBottom = '';
    /* 处理中固定提示条：全项目统一一句（见 HINT_RUNNING），结果态由 finish() 隐藏。
       PROFILES 里的 tip 字段不再进弹窗 —— 文案已统一，避免同义多写。
       需要临时改这一行文案的调用点，可以 start(id, { hint: '...' }) 覆盖。 */
    d.tip.style.display = '';
    setText(d.tip, (o.hint === undefined || o.hint === null) ? HINT_RUNNING : o.hint);
    if (o.hint === '') { d.tip.style.display = 'none'; }
    d.barWrap.className = 'uit-bar indet';
    d.barWrap.style.display = '';
    d.bar.style.width = '';
    d.btn.style.display = 'none';
    /* 右上角 ✕：默认给（处理中随时能停）。整块同步跑完、点了也来不及响应的
       功能，调用点传 { stoppable: false } 把它藏起来，比给个假按钮诚实。 */
    d.x.style.display = (o.stoppable === false) ? 'none' : 'block';
    setText(d.btn, '关闭');

    cur = t;
    return makeHandle(t);
  }

  /** 拿到总数：进度条从"不定态"切成"确定态" */
  function total(t, n) {
    if (!alive(t)) { return; }
    t.total = num(n);
    var d = el;
    d.barWrap.className = 'uit-bar';
    d.barWrap.style.display = '';
    d.bar.style.width = '2%';
    setText(d.sub, '0 / ' + t.total + ' ' + (t.prof.unit || ''));
  }

  /** 更新阶段文字（没有确定比例的步骤用它） */
  function stage(t, text) {
    if (!alive(t)) { return; }
    setText(el.sub, text);
  }

  /** 数字进度：d / total 单位：标签 */
  function progress(t, done, totalNum, label) {
    if (!alive(t)) { return; }
    var tt = num(totalNum) || t.total || 0;
    var dd = num(done);
    var u = t.prof.unit || '';
    var lab = clipLabel(label);
    setText(el.sub, dd + ' / ' + tt + (u ? ' ' + u : '') + (lab ? '：' + lab : ''));
    el.barWrap.className = 'uit-bar';
    if (tt > 0) {
      var pct = Math.max(2, Math.round(dd * 100 / tt));
      el.bar.style.width = (pct > 100 ? 100 : pct) + '%';
    }
  }

  /** 纯文字进度（带自己的单位，如 PDF 的"3 / 12 页：第 1/2 个文件 · x.pdf"）
   *  文字里出现 "3 / 10" 这种数字时顺带推进度条 —— 老面板的文案本来就是
   *  "正在处理 3 / 10 个表格"这种写法，不用为了进度条再单独算一遍。 */
  function progressText(t, text) {
    if (!alive(t)) { return; }
    var s = (text === undefined || text === null) ? '' : String(text);
    setText(el.sub, s);
    el.barWrap.className = 'uit-bar';
    var m = /(\d+)\s*\/\s*(\d+)/.exec(s);
    if (m) {
      var d = parseInt(m[1], 10), n = parseInt(m[2], 10);
      if (n > 0) {
        var pct = Math.max(2, Math.round(d * 100 / n));
        el.bar.style.width = (pct > 100 ? 100 : pct) + '%';
      }
    }
  }

  function alive(t) {
    if (!t || cur !== t || !el) { return false; }
    if (t.state !== 'running') { return false; }
    return true;
  }

  /**
   * 结果态：kind = ok | warn | error
   * titleOverride：可选。有些 warn 其实是"压根没执行"（没选中内容、文档里没有目标），
   *   用档案里的"完成（有提示）"会误导，调用点可以传一个更贴切的标题（如「未执行」）。
   */
  function finish(t, kind, msg, titleOverride) {
    if (!t || cur !== t || !el) { return; }
    /* 'cancelled' 必须一起挡：用户点了停止之后，业务侧那句 done/warn/error
       晚到一步也不能再把弹窗弹出来（停止就该是"停了，什么都不说"） */
    if (t.state === 'result' || t.state === 'closed' || t.state === 'cancelled') { return; }
    t.state = 'result';
    clearTimer(t);
    try { if (el && el.mask) { el.mask.setAttribute('data-state', 'result'); } } catch (eR) {}

    var d = el;
    var p = t.prof;
    var title = titleOverride;
    if (!title) {
      title = (kind === 'ok') ? (p.ok || '处理完成')
            : (kind === 'warn' ? (p.warn || '处理完成（有提示）') : (p.fail || '处理失败'));
    }
    d.spin.style.display = 'none';
    if (d.x) { d.x.style.display = 'none'; }   // 结果态不再给「停止」，只留「关闭」
    d.ic.className = 'uit-ic ' + kind;
    setText(d.ic, kind === 'ok' ? '✔' : (kind === 'warn' ? '!' : '✕'));
    setText(d.title, title);
    /* 成功态只说"成了"：标题已经说清做什么完成了（"PDF 已插入完成"），
       再补一段"共 N 个、M 页、含标题 K 个、列表已清空…"用户 3 秒内读不完，
       而且这段明细底部状态条（UIStatus）本来就会写，弹窗里等于重复一遍。
       明细仍写进 sub 节点（不丢信息），只是不显示 —— 以后想恢复只需去掉 hide。
       部分成功 / 失败不适用：它们不读秒、需要用户看清原因，完整保留。 */
    setText(d.sub, msg);
    d.sub.style.display = (kind === 'ok') ? 'none' : '';
    /* 副行隐藏后标题会多出 4px 下边距，收掉让"✔ + 标题 + 进度条"更紧凑 */
    d.title.style.marginBottom = (kind === 'ok') ? '0' : '';
    d.tip.style.display = 'none';
    d.barWrap.className = 'uit-bar';
    /* 失败不显示"满格"，免得看成已完成 */
    d.barWrap.style.display = (kind === 'error') ? 'none' : '';
    d.bar.style.width = kind === 'error' ? '0' : '100%';

    /* 自动关闭：**只有成功**才读秒（3 秒）；
       提示（warn）与失败（error）一律不读秒，必须由用户自己点关闭 ——
       失败原因往往较长，读秒关掉等于没提示；提示类也需要用户看清楚再继续。 */
    var sec = (kind === 'ok') ? 3 : 0;
    d.btn.style.display = 'block';
    if (sec > 0) {
      t.left = sec;
      setText(d.btn, '关闭（' + t.left + '）');
      t.timer = setInterval(function () {
        if (cur !== t || t.state !== 'result') { clearTimer(t); return; }
        t.left--;
        if (t.left <= 0) { close(); return; }
        setText(el && el.btn, '关闭（' + t.left + '）');
      }, 1000);
    } else {
      setText(d.btn, '关闭');
    }
  }

  function close() {
    var t = cur;
    if (t) { clearTimer(t); t.state = 'closed'; }
    cur = null;
    if (el && el.mask) {
      el.mask.className = 'uit-mask';
      try { el.mask.setAttribute('data-state', ''); } catch (eC) {}
    }
    if (el && el.x) { el.x.style.display = 'none'; }
  }

  /**
   * 停止（右上角 ✕ / Esc）—— 用户的意思是"不想再改了"，所以：
   *   不做任何回滚、不等业务侧收尾、不弹任何结果，遮罩当场消失；
   *   业务侧在下一个让出点自查 cancelled()，自己停下即可。
   *
   * 为什么 state 置成 'cancelled' 而不是 'closed'，这是整套的关键：
   *   · alive() 只认 'running' → 停止之后所有迟到的 stage/progress 自动静默；
   *   · finish() 对 'cancelled' 直接 return → 业务侧晚到的 done/warn/error
   *     不会把弹窗重新弹出来（否则会出现"停完又跳个完成提示"）；
   *   · cur 仍指向这个任务 → 下一次 start() 会照常把它关干净。
   */
  function stop() {
    var t = cur;
    if (!t || t.state !== 'running') { return; }                    // 幂等：连点 / Esc+点击只生效一次
    if ((new Date()).getTime() - t.startedAt < 250) { return; }     // 忽略任务刚起来那一瞬的迟到点击
    t.cancelled = true;
    t.state = 'cancelled';
    clearTimer(t);
    if (el && el.mask) {
      el.mask.className = 'uit-mask';                               // 立刻消失，不等业务侧收尾
      try { el.mask.setAttribute('data-state', ''); } catch (eS) {}
    }
    if (el && el.x) { el.x.style.display = 'none'; }
  }

  /**
   * 句柄：所有方法都带"归属校验"——
   * 上一轮任务晚到的回调不会写坏下一轮任务的弹窗。
   */
  function makeHandle(t) {
    return {
      id: t.id,
      stage: function (text) { stage(t, text); },
      total: function (n) { total(t, n); },
      progress: function (done, all, label) { progress(t, done, all, label); },
      progressText: function (text) { progressText(t, text); },
      done: function (msg, title) { finish(t, 'ok', msg, title); },
      warn: function (msg, title) { finish(t, 'warn', msg, title); },
      error: function (msg, title) { finish(t, 'error', msg, title); },
      close: function () { if (cur === t) { close(); } },
      /** 本轮是否已被用户停止 —— 业务侧在循环的每个让出点查它 */
      cancelled: function () { return t.cancelled === true; },
      isRunning: function () { return t.state === 'running'; }
    };
  }

  /**
   * 简化入口：开任务 → 让出一拍 → 执行 worker(t) → 异常自动转失败态。
   * worker 里必须自己调 t.done / t.warn / t.error 之一。
   */
  function run(id, worker, overrides) {
    if (typeof worker !== 'function') { return null; }
    var t = start(id, overrides);
    setTimeout(function () {
      try {
        worker(t);
      } catch (e) {
        t.error('处理失败：' + ((e && e.message) ? e.message : e));
      }
    }, 30);
    return t;
  }

  /* ------------------------------------------------------------
   * 快捷方法：直接作用于"当前任务"，没有任务在跑时静默忽略。
   * 适合这样的老代码：原来到处写 UIStatus.busy(...)，只想先把它换成弹窗，
   * 不想为每个调用点都传一个句柄：
   *     UIStatus.busy('正在处理 3/10')  →  UITask.progressText('正在处理 3/10')
   *     UIStatus.done('完成 10 项')     →  UITask.done('完成 10 项')
   * 注意：只有"当前正在跑的任务"会响应；上一轮任务晚到的回调不会污染新任务
   *       （严格归属请用 start() 返回的句柄）。
   * ------------------------------------------------------------ */
  function delegate(fn) {
    return function () {
      if (!cur || cur.state !== 'running') { return; }
      var args = [cur];
      for (var i = 0; i < arguments.length; i++) { args.push(arguments[i]); }
      fn.apply(null, args);
    };
  }

  /**
   * 空句柄：所有方法都是空操作。
   * 给"句柄变量在点击时才赋值"的老代码当初始值用（var TASK = UITask.noop()），
   * 这样任何在任务开始前/结束后迟到的调用都不会报 null 错误。
   */
  function noopHandle() {
    var noop = function () {};
    return { id: '', stage: noop, total: noop, progress: noop, progressText: noop,
             done: noop, warn: noop, error: noop, close: noop,
             cancelled: function () { return false; },
             isRunning: function () { return false; } };
  }

  return {
    /* 主 API */
    start: start,
    run: run,
    close: close,
    stop: stop,
    noop: noopHandle,
    isRunning: function () { return !!(cur && cur.state === 'running'); },
    /** 当前任务是否已被用户停止。
     *  给"拿不到句柄"的公共引擎用（清理格式的 runChunked、图片处理的 runPicChunks
     *  这类被多个功能共用的分片器，它们只认当前任务，不传句柄进来）。
     *  有句柄的地方仍然用 t.cancelled()，那个带归属校验，不会被下一轮任务干扰。 */
    isCancelled: function () { return !!(cur && cur.cancelled === true); },
    /* 当前任务快捷方法（无任务时静默忽略） */
    stage: delegate(stage),
    total: delegate(total),
    progress: delegate(progress),
    progressText: delegate(progressText),
    done: delegate(function (t, msg, title) { finish(t, 'ok', msg, title); }),
    warn: delegate(function (t, msg, title) { finish(t, 'warn', msg, title); }),
    error: delegate(function (t, msg, title) { finish(t, 'error', msg, title); }),
    /* 只读：给 demo / 调试用 */
    profile: function (id) { return PROFILES[id] || DEFAULT_PROFILE; },
    ids: function () { var a = []; for (var k in PROFILES) { if (Object.prototype.hasOwnProperty.call(PROFILES, k)) { a.push(k); } } return a; }
  };
})();
