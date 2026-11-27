#!/usr/bin/env node
/**
 * Builds docs/使用说明书.docx via officecli (atomic batch) and converts to docs/使用说明书.pdf
 * via LibreOffice if installed.
 *
 * Usage: pnpm docs:build
 */
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';

const root = path.resolve(import.meta.dirname, '..');
const pkg = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8'));
const version = pkg.version;

const docxPath = path.join(root, 'docs', '使用说明书.docx');
const pdfPath = path.join(root, 'docs', '使用说明书.pdf');

if (fs.existsSync(docxPath)) {
  try {
    execFileSync('officecli', ['close', docxPath], { stdio: 'ignore' });
  } catch {
    // ignore if not open in resident
  }
  fs.unlinkSync(docxPath);
}

execFileSync('officecli', ['create', docxPath], { stdio: 'inherit' });

const ops = [];
let tableCount = 0;

ops.push({
  command: 'set',
  path: '/',
  props: {
    'docDefaults.font': 'Microsoft YaHei',
    'docDefaults.fontSize': '10pt',
  },
});

const addPara = (text, props = {}) => {
  ops.push({
    command: 'add',
    parent: '/body',
    type: 'paragraph',
    props: {
      text,
      font: 'Microsoft YaHei',
      size: '10pt',
      color: '1E293B',
      lineSpacing: '1.25x',
      spaceAfter: '3.5pt',
      ...props,
    },
  });
};

const addH1 = (text) => {
  ops.push({
    command: 'add',
    parent: '/body',
    type: 'paragraph',
    props: {
      text,
      font: 'Microsoft YaHei',
      size: '13.5pt',
      bold: 'true',
      color: '0F172A',
      spaceBefore: '12pt',
      spaceAfter: '5pt',
      shading: 'F1F5F9',
      keepNext: 'true',
    },
  });
};

const addH2 = (text, accent = '059669') => {
  ops.push({
    command: 'add',
    parent: '/body',
    type: 'paragraph',
    props: {
      text,
      font: 'Microsoft YaHei',
      size: '11pt',
      bold: 'true',
      color: accent,
      spaceBefore: '8pt',
      spaceAfter: '2.5pt',
      keepNext: 'true',
    },
  });
};

const addCallout = (title, lines, fill = 'ECFDF5', titleColor = '065F46', bodyColor = '1E293B') => {
  tableCount++;
  const tPath = `/body/tbl[${tableCount}]`;
  const cellPath = `${tPath}/tr[1]/tc[1]`;
  ops.push({
    command: 'add',
    parent: '/body',
    type: 'table',
    props: {
      rows: '1',
      cols: '1',
      colWidths: '9200',
      padding: '110',
      layout: 'fixed',
    },
  });
  ops.push({
    command: 'set',
    path: cellPath,
    props: {
      text: title,
      fill,
      color: titleColor,
      bold: 'true',
      font: 'Microsoft YaHei',
      size: '9.8pt',
      valign: 'center',
    },
  });
  for (const line of lines) {
    ops.push({
      command: 'add',
      parent: cellPath,
      type: 'paragraph',
      props: {
        text: line,
        font: 'Microsoft YaHei',
        size: '9.2pt',
        color: bodyColor,
        lineSpacing: '1.22x',
        spaceBefore: '2pt',
        spaceAfter: '1.5pt',
      },
    });
  }
  addPara('', { spaceAfter: '2pt' });
};

const addStyledTable = (headers, rows, colWidths, headerFill = '0F172A') => {
  tableCount++;
  const tPath = `/body/tbl[${tableCount}]`;
  ops.push({
    command: 'add',
    parent: '/body',
    type: 'table',
    props: {
      rows: String(rows.length + 1),
      cols: String(headers.length),
      colWidths,
      padding: '90',
      layout: 'fixed',
    },
  });

  headers.forEach((h, c) => {
    ops.push({
      command: 'set',
      path: `${tPath}/tr[1]/tc[${c + 1}]`,
      props: {
        text: h,
        fill: headerFill,
        color: 'FFFFFF',
        bold: 'true',
        font: 'Microsoft YaHei',
        size: '9.2pt',
        valign: 'center',
      },
    });
  });
  ops.push({
    command: 'set',
    path: `${tPath}/tr[1]`,
    props: { header: 'true', cantSplit: 'true' },
  });

  rows.forEach((row, r) => {
    const zebra = r % 2 === 1 ? 'F8FAFC' : 'FFFFFF';
    ops.push({
      command: 'set',
      path: `${tPath}/tr[${r + 2}]`,
      props: { cantSplit: 'true' },
    });
    row.forEach((cellText, c) => {
      ops.push({
        command: 'set',
        path: `${tPath}/tr[${r + 2}]/tc[${c + 1}]`,
        props: {
          text: cellText,
          fill: zebra,
          color: c === 0 ? '0F172A' : '334155',
          bold: c === 0 ? 'true' : 'false',
          font: 'Microsoft YaHei',
          size: '8.9pt',
          valign: 'center',
        },
      });
    });
  });

  addPara('', { spaceAfter: '2pt' });
};

// ── Cover Banner ──────────────────────────────────────────────────────────────
tableCount++;
{
  const tPath = `/body/tbl[${tableCount}]`;
  ops.push({
    command: 'add',
    parent: '/body',
    type: 'table',
    props: { rows: '2', cols: '1', colWidths: '9200', padding: '120', layout: 'fixed' },
  });
  ops.push({
    command: 'set',
    path: `${tPath}/tr[1]/tc[1]`,
    props: {
      text: `Office·WPS 名称书签助手（v${version}）— 使用说明书`,
      fill: '059669',
      color: 'FFFFFF',
      bold: 'true',
      font: 'Microsoft YaHei',
      size: '14pt',
      valign: 'center',
    },
  });
  ops.push({
    command: 'set',
    path: `${tPath}/tr[2]/tc[1]`,
    props: {
      text: '适用软件：Microsoft Office（Excel / Word）与 WPS Office（表格 / 文字）',
      fill: 'F8FAFC',
      color: '0F172A',
      bold: 'true',
      font: 'Microsoft YaHei',
      size: '9.3pt',
    },
  });
  ops.push({
    command: 'add',
    parent: `${tPath}/tr[2]/tc[1]`,
    type: 'paragraph',
    props: {
      text: '核心特点：100% 本地离线绿色便携 · 零安装 · 零数据上传 · 样式、图表与 VBA 宏原字节保护',
      font: 'Microsoft YaHei',
      size: '9pt',
      color: '334155',
      spaceBefore: '2pt',
      spaceAfter: '1.5pt',
    },
  });
  ops.push({
    command: 'add',
    parent: `${tPath}/tr[2]/tc[1]`,
    type: 'paragraph',
    props: {
      text: '开源项目与最新版下载：https://github.com/baozifei123/sheet-name-manager',
      font: 'Microsoft YaHei',
      size: '8.8pt',
      color: '059669',
      spaceBefore: '1pt',
      spaceAfter: '0pt',
    },
  });
}
addPara('', { spaceAfter: '2pt' });

addCallout(
  '【首次启动必看】双击弹出“Windows 已保护你的电脑”蓝色提醒框怎么办？',
  [
    '原因：本工具为免费开源绿色程序，未购买昂贵的商业代码签名证书，Windows 首次遇到新软件都会给出标准提示。',
    '放行只需 2 步：点击蓝框中的「更多信息」→ 再点击下方出现的「仍要运行」（仅首次需要，以后不再弹出）。',
    '零文件快速体验：打开软件后直接点首页「加载内置示例表格体验」或「加载示例 Word 文档」，30 秒体验全部功能。',
  ],
  'FFFBEB',
  '92400E',
  '78350F',
);

// ── Section 1: 3 Modes ────────────────────────────────────────────────────────
addH1('一、三大工作模式怎么选（看懂这张表就会用 80%）');
addStyledTable(
  ['模式名称', '什么时候选它？', '核心优势'],
  [
    [
      '实时联动',
      '表格或文档正在 WPS / Excel / Word 中开着，想边看边跳、边改边查',
      '无需关闭文件，自动连上当前窗口；点名称/书签直跳单元格或正文；改动仅在内存生效，满意再点保存，后悔直接关文档选“不保存”即可 100% 撤回。',
    ],
    [
      '单文件管理',
      '深度体检单个文件、根除外部链接弹窗、用 CSV 批量给 Word 模板填值',
      '全量反查图表、透视表、迷你图、控件、页眉页脚与多段复杂域；导出为 _cleaned 新文件，绝不静默覆盖原文件，样式与 VBA 宏原字节保留。',
    ],
    [
      '多文件批处理',
      '有一整个文件夹的财务底稿、报告或合同，需要集中大扫除',
      '一次拖入整个文件夹（表格和文档混放均可），统一展示健康分与问题统计，按规则一键批量清理并生成 Markdown / CSV 清理报告。',
    ],
  ],
  '1600,3200,4400',
);

addCallout(
  '【高手技巧】开着 WPS / Office 用「实时联动」时，记得开启「窗口置顶」',
  [
    '点一下软件右上角的「窗口置顶」按钮，管理器会悬浮在表格/文档窗口上方，点击「定位跳转」核对单元格或书签时不会被挡住！',
  ],
);

// ── Section 2: Spreadsheets ───────────────────────────────────────────────────
addH1('二、Excel / WPS 表格（定义名称）高频场景指南');

addH2('场景 1：彻底消灭每次打开弹窗“是否更新外部链接”');
addPara('跨表复制 Sheet 时，原表的隐藏外部链接会被悄悄带入，哪怕肉眼能看到的公式都删了，每次打开文件仍会弹“更新链接”框。');
addPara('1. 切到「单文件管理」，把 .xlsx / .xlsm 文件直接拖进窗口。');
addPara('2. 点顶部「一键体检清理」，勾选“报错 / 断链名称”和“外部工作簿链接名称”（预览确认无误，自动保护打印区域与仍在引用项）→ 点「移除命中项」。');
addPara('3. 点右上角绿色「导出新文件」，保持勾选「保存时自动根除孤立外部链接注册」保存。新文件打开后弹窗彻底消失！');

addH2('场景 2：删除已被公式引用的名称，避免满屏 #NAME? 报错');
addPara('1. 点击该名称右侧的删除图标（单文件与实时联动模式均支持）。');
addPara('2. 在高危确认框中，点击绿色推荐按钮「内联还原公式并删除（推荐）」。软件会自动把 SUM(Revenue) 还原为 SUM(\'利润表\'!$B$2:$B$10)（复合表达式自动加括号保运算优先级），再安全删除该名称。');

addH2('场景 3：修改名称作用域（工作簿级 ↔ 工作表级）与批量改名');
addPara('原生 Excel 和 WPS 均不能改已有名称的作用域。点击任意名称右侧「编辑」，在作用域下拉框直接切换工作簿或任意工作表，软件会自动给跨表公式补齐或剥离表名前缀。多选后点「批量重命名」支持前缀、后缀、查找替换与正则。');

addH2('场景 4：开着表格一键框选新建名称 & 点引用直跳单元格');
addPara('切到「实时联动 → 表格」：在 WPS/Excel 里鼠标框选一片单元格 → 回软件点「从当前选区新建」，区域地址已自动填好；点顶部「扫描实时引用」，右侧即显示全表引用明细，点击任意一条引用可直接跳到对应单元格。');

// ── Section 3: Documents ──────────────────────────────────────────────────────
addH1('三、Word / WPS 文字（文档书签）高频场景指南');

addH2('场景 1：一键清理粘贴垃圾书签，绝不破坏自动目录', '2563EB');
addPara('频繁复制粘贴段落或从 Excel 贴表会产生大量 _Hlk*、_GoBack、OLE_LINK* 僵尸书签。');
addPara('1. 拖入 .docx / .docm 文档进入「单文件管理」（或切到「实时联动 → 文档」）。');
addPara('2. 点击「一键体检清理」，软件自动保护目录书签（_Toc*）和交叉引用书签（_Ref* / _Hlt*），精准清除垃圾残留。');
addPara('3. 放心：删除书签仅移除隐形起止标记，正文里的文字一个字都不会少。');

addH2('场景 2：用 Excel / CSV 批量给报告或合同模板填值（效率翻倍）', '2563EB');
addPara('适合审计报告、立项报告、标准合同等需要按期替换客户全称、金额、签署日期的模板文档：');
addPara('1. 把模板 .docx 拖入「单文件管理」，点击顶部「导出 CSV」，得到含 Name（书签名）和 Text（正文）列的表格。');
addPara('2. 用 Excel / WPS 打开这份 CSV，只修改 Text 列填入最新一期数据并保存。');
addPara('3. 回到软件点「批量填值」导入该 CSV，核对预览后点「应用批量填值」→「导出新文件」。');
addPara('4. 新文档自动继承原书签位置的字体、字号、加粗和颜色，且继续保留书签包裹，下期还能反复填值！');

addH2('场景 3：揪出“错误!未找到引用源。”（悬空断链排查）', '2563EB');
addPara('点击右侧检查器的「悬空断链」标签页，自动列出正文、页眉页脚与脚注里指向不存在书签的 REF / PAGEREF 域和超链接。在「实时联动」下点一下断链条目，Word / WPS 直接滚动到出错那一行。');

addH2('场景 4：开着 Word / WPS 实时打书签与按页码跳转', '2563EB');
addPara('在文档里鼠标选中一段文字，切到「实时联动 → 文档」点击「在当前选区打书签」即可创建；列表直接显示每个书签所在的页码（如 P.12），点「定位跳转」瞬间滚动并高亮选中目标正文。');

// ── Section 4: Diagnostic Reference ───────────────────────────────────────────
addH1('四、诊断标签颜色速查表');
addStyledTable(
  ['诊断标签', '适用对象', '含义与建议操作'],
  [
    ['报错断链（红）', '表格', '公式含 #REF! / #NAME? 等错误或作用域越界 → 建议核对或清理'],
    ['外部链接（橙）', '表格', '指向外部文件 [xxx.xlsx] → 不需要时建议清理并勾选根除孤立外链'],
    ['垃圾残留（红）', '文档', '_Hlk* 粘贴高亮、_GoBack、OLE_LINK* 僵尸链接 → 可放心一键清理'],
    ['内置保护（蓝）', '表格 / 文档', '_xlnm.* / _xlfn.* / _Toc* / _Ref* 等系统保留项 → 默认受保护，勿误删'],
    ['隐藏名称 / 隐藏（紫）', '表格 / 文档', '原生管理器默认看不到的隐藏项 → 核对引用后决定取消隐藏或清理'],
    ['未被引用（灰）', '表格 / 文档', '全文件扫描未发现任何公式/图表/域引用它 → 确认非占位模板后可清理'],
    ['同名冲突（黄）', '表格', '工作簿级和工作表级存在同名项，易引起遮蔽歧义 → 建议规范命名'],
    ['跨结构（靛）', '文档', '书签跨越多个段落/表格/图片 → 离线自动锁定正文防损坏，支持改名和删锚点'],
  ],
  '2000,1400,5800',
);

// ── Section 5: Safety & FAQ ───────────────────────────────────────────────────
addH1('五、安全底线与常见问题（FAQ）');

addCallout(
  '【四重安全承诺】',
  [
    '1. 100% 本地离线运行：所有数据仅在你电脑本地处理，绝不上传任何服务器，断网照常使用。',
    '2. 永不静默覆写原文件：离线导出默认生成 _cleaned 新文件；实时联动仅改内存，不保存关闭即可撤回。',
    '3. 原字节保真：仅精准改写受影响的 XML，样式、排版、图表、透视表与 VBA 宏原字节保留。',
    '4. 撤销重做护航：单文件离线编辑支持 Ctrl + Z 撤销 / Ctrl + Y 重做，随时可恢复。',
  ],
);

addPara('Q1：文件正在 WPS / Excel / Word 里开着，拖进「单文件管理」能用吗？', {
  bold: 'true',
  spaceBefore: '5pt',
  spaceAfter: '1.5pt',
  keepNext: 'true',
});
addPara('能读！软件会自动绕过 Windows 文件锁读取上次按 Ctrl+S 保存的版本并给出黄条提示；但如果要把改动直接同步到当前开着的窗口，请切换到「实时联动」模式。');

addPara('Q2：老旧的 .xls、.xlsb 或 .doc 文件怎么处理？', {
  bold: 'true',
  spaceBefore: '5pt',
  spaceAfter: '1.5pt',
  keepNext: 'true',
});
addPara('离线模式专注标准 .xlsx/.xlsm/.docx/.docm 以保证 100% 无损；对于老旧 .xls/.xlsb/.doc，只要先用 WPS/Office 打开，就可以直接在「实时联动」模式中管理，或先另存为 .xlsx/.docx 后再做离线深度清理。');

addPara('Q3：如何把软件安全高效地分享给同事？', {
  bold: 'true',
  spaceBefore: '5pt',
  spaceAfter: '1.5pt',
  keepNext: 'true',
});
addPara('直接转发完整的「Windows便携版.zip」压缩包（内含带版本号的 .exe、本说明书和首次放行指引），微信/钉钉传输不会被拦截改名，同事解压双击即用。');

execFileSync('officecli', ['batch', docxPath, '--json'], {
  input: JSON.stringify(ops),
  stdio: ['pipe', 'inherit', 'inherit'],
});

execFileSync('officecli', ['validate', docxPath], { stdio: 'inherit' });
execFileSync('officecli', ['close', docxPath], { stdio: 'inherit' });
console.log(`\n✔ Built and validated ${docxPath}`);

try {
  execFileSync(
    'soffice',
    ['--headless', '--convert-to', 'pdf', '--outdir', path.join(root, 'docs'), docxPath],
    { stdio: 'inherit' },
  );
  if (fs.existsSync(pdfPath)) {
    const stat = fs.statSync(pdfPath);
    console.log(`✔ Exported ${pdfPath} (${(stat.size / 1024).toFixed(1)} KB)`);
  }
} catch (err) {
  console.warn('! LibreOffice PDF export skipped:', err instanceof Error ? err.message : String(err));
}
