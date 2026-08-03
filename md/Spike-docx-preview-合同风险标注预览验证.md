# Spike：docx-preview 合同风险标注预览验证

| 项 | 内容 |
|---|---|
| 文档类型 | 技术 Spike / POC 验证方案 |
| 状态 | 待执行 |
| 创建日期 | 2026-08-03 |
| 关联需求 | 合同「分析 / 编辑 / 标注 / 对比」— Tauri 客户端风险标注预览 + 导出 |
| 验证对象 | [docx-preview](https://github.com/VolodymyrBaydalka/docxjs)（npm: `docx-preview`） |
| 预计耗时 | 0.5 ~ 1 人日 |

---

## 1. 背景与目标

### 1.1 业务需求

在 Tauri 桌面客户端中：

1. 将 Word 合同交给 AI 分析，AI 输出「有风险的具体文案片段 + 风险等级 + 详情」。
2. 客户端**预览渲染这份 Word**，并在 AI 指出的风险文本处叠加**可点击的彩色高亮标注**。
3. 用户点击风险标注 → 查看详情。
4. 支持「原文 / 批注后」视图切换。
5. 能**导出标注后的 Word**（风险点写回 docx，收件人用 Word 打开可见）。
6. **必须支持中文。**

> 注：本需求是「预览 + 标注 + 导出」，**不是**在线协同编辑 Word（无需 OnlyOffice / Collabora 这类重型在线编辑器）。

### 1.2 为什么选 docx-preview 做 Spike

候选预览渲染库对比：

| 库 | 还原度 | 保留 OOXML run 结构 | 中文 | 现状 |
|---|---|---|---|---|
| **mammoth**（Alloomi 已用） | 低（丢样式，输出流式 HTML） | ❌ 故意丢弃 | 文本 OK / 字体弱 | 已是依赖 |
| **docx-preview**（本 Spike 对象） | 高（保页面/样式） | ⚠️ 待验证（架构关键） | 文本 OK / 字体待测 | 新增 |
| LibreOffice → PDF → PDF.js | 最高 | ❌ 坐标版面，与 OOXML 脱节 | OK | 已有 pdf.worker |
| OnlyOffice / Collabora | 完整 | — | OK | ❌ 太重，排除 |

**核心架构判断**：若 docx-preview 能稳定暴露「OOXML run → DOM 节点」的映射，则可构建**单一锚定引擎**（定位在 OOXML 层算一次，预览与导出共享同一锚点），实现预览 / 导出**位置完全一致**。这是选 docx-preview 而非 mammoth 的根本理由——mammoth 丢 run，无法做单一锚定，只能双引擎（预览 mark.js 独立定位 + 导出 OOXML 定位，必然有错位）。

### 1.3 Spike 要回答的核心问题

> **docx-preview 能否同时满足：①中文渲染达标 ②暴露 run 级映射 ③标注 overlay 可叠加 ④保真度够用？**
> 其中 ② 是架构成败关键，①③④ 是体验底线。

---

## 2. 关键验证点与判定标准

| 编号 | 验证点 | 判定标准 | 权重 |
|---|---|---|---|
| **V1** | **run 级 DOM 映射**（架构关键） | 能稳定拿到「段落 / run → DOM 节点」的对应关系，用于叠加标注 | 🔴 决定性 |
| **V2** | 中文文本与字体 | 中文不乱码（必须）；中文字体 eastAsia 是否还原（加分） | 🟠 必须 |
| **V3** | 风险标注 overlay 叠加 | 能在指定文本范围叠加彩色高亮块，跨节点文本可定位，支持点击回调 | 🟠 必须 |
| **V4** | 渲染保真度 | 页面视图（页眉 / 页脚 / 页码 / 页边距）、表格、标题、目录（TOC）接近 Word | 🟡 重要 |
| **V5** | 性能 | 50+ 页中文合同首次渲染 < 3s（体感可接受） | 🟡 重要 |

**决策规则**：
- V1 通过 + V2/V3 达标 → ✅ 采用 docx-preview，走**单一锚定引擎**架构。
- V1 不通过 + V2/V3/V4 达标 → ⚠️ 采用 docx-preview 但走**双引擎**架构（预览独立定位，接受预览/导出轻微错位），或评估自解析 OOXML。
- V2 不通过（中文乱码）→ ❌ 直接淘汰。

---

## 3. 测试材料准备

准备 3 份真实中文合同 `.docx`（覆盖不同复杂度）：

| 文件 | 特征 | 用于验证 |
|---|---|---|
| `simple.docx` | 纯文本 + 标题 + 列表，单一中文字体 | V2 基线、V3 标注叠加 |
| `complex.docx` | 含表格、页眉页脚、页码、目录、多字体（宋体+黑体+西文）、加粗/斜体混排 | V2 字体、V4 保真、V1 run 映射（混排最能暴露 run 边界） |
| `long.docx` | 50 页以上长合同 | V5 性能 |

> 测试文件建议从真实业务脱敏获取，确保覆盖 `w:eastAsia` 字体、复杂 run 拆分等真实情况。

---

## 4. 环境搭建（最小可运行 Demo）

> 建议在 Alloomi 主仓之外新建一个独立 spike 项目，避免污染依赖。

### 4.1 初始化

```bash
mkdir spike-docx-preview && cd spike-docx-preview
npm init -y
npm install docx-preview
# Optional: a minimal dev server
npm install -D serve
```

### 4.2 目录结构

```
spike-docx-preview/
├── index.html
├── main.js
├── styles.css
└── samples/        # put simple.docx / complex.docx / long.docx here
```

### 4.3 `index.html`

```html
<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8" />
  <title>docx-preview Spike</title>
  <link rel="stylesheet" href="styles.css" />
</head>
<body>
  <div class="toolbar">
    <!-- File picker for loading .docx samples -->
    <input type="file" id="file-input" accept=".docx" />
    <button id="btn-toggle-original">切换：原文 / 批注后</button>
    <button id="btn-dump-dom">打印 DOM 结构（探查 run 映射）</button>
    <button id="btn-add-annotation">模拟：在选中处加风险标注</button>
  </div>

  <!-- Rendered docx lands here -->
  <div id="docx-container"></div>

  <!-- Annotation detail popover (placeholder) -->
  <div id="annotation-detail" hidden></div>

  <script src="main.js"></script>
</body>
</html>
```

### 4.4 `main.js`

```js
import { renderAsync } from "docx-preview";

const container = document.getElementById("docx-container");
const fileInput = document.getElementById("file-input");

// ---- 1) Render a .docx file into the container ----
async function renderDocx(file) {
  const arrayBuffer = await file.arrayBuffer();
  container.innerHTML = "";

  const t0 = performance.now();
  await renderAsync(arrayBuffer, container, null, {
    className: "docx",        // class prefix for rendered elements
    inWrapper: true,          // wrap in .docx-wrapper (page-like look)
    ignoreWidth: false,
    ignoreHeight: false,
    ignoreFonts: false,
    breakPages: true,         // page breaks
    renderHeaders: true,      // V4: header rendering
    renderFooters: true,      // V4: footer / page number rendering
    renderFootnotes: true,
    experimental: true,       // enable experimental features for higher fidelity
    useBase64URL: true,       // inline images as base64
    trimXmlDeclaration: true,
  });
  const t1 = performance.now();
  console.log(`[render] ${file.name} took ${(t1 - t0).toFixed(0)} ms`);

  // V1 probe: inspect DOM structure for run-level mapping
  probeRunMapping();
}

fileInput.addEventListener("change", (e) => {
  const file = e.target.files?.[0];
  if (file) renderDocx(file);
});

// ---- 2) V1: probe whether run-level DOM mapping is obtainable ----
// This is THE architectural decision driver. See §6 for details.
function probeRunMapping() {
  const paragraphs = container.querySelectorAll("p, .docx-p");
  console.log(`[probe] paragraph count: ${paragraphs.length}`);

  // Inspect the first 3 paragraphs' inner structure
  paragraphs.slice(0, 3).forEach((p, i) => {
    console.group(`[probe] paragraph #${i}`);
    console.log("outerHTML (truncated):", p.outerHTML.slice(0, 300));
    console.log("children:", p.children.length, "| child tags:",
      Array.from(p.children).map((c) => c.tagName).join(","));
    // Does any element carry a run index / id / data-* that maps back to OOXML?
    console.log("data-* attrs on p:", p.dataset);
    console.groupEnd();
  });

  // Look for any docx-preview-specific markers across the whole tree
  const marked = container.querySelectorAll("[data-id], [data-run], [data-paragraph], [id]");
  console.log(`[probe] elements with id/data-* mapping attrs: ${marked.length}`);
}

// ---- 3) V3: overlay a clickable highlight on a target text snippet ----
// Simulates what the real annotation engine does: given a risk text snippet,
// locate it in the rendered DOM and wrap it with a highlight span.
function highlightText(snippet, level = "high") {
  // TreeWalker to walk text nodes and find the snippet across node boundaries
  const walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT);
  const fullText = [];
  const nodes = [];
  let node;
  while ((node = walker.nextNode())) {
    fullText.push(node.nodeValue);
    nodes.push(node);
  }
  const joined = fullText.join("");
  const start = joined.indexOf(snippet);

  const detail = document.getElementById("annotation-detail");
  if (start === -1) {
    console.warn(`[highlight] snippet not found: "${snippet.slice(0, 30)}..."`);
    return;
  }

  // Simple case: snippet fully inside one text node (cross-node NOT handled here;
  // real impl must use Range + mark.js acrossElements, see §7)
  let offset = 0;
  for (const n of nodes) {
    const len = n.nodeValue.length;
    if (start >= offset && start + snippet.length <= offset + len) {
      const span = document.createElement("span");
      span.className = `risk risk-${level}`;
      span.textContent = snippet;
      span.dataset.riskId = `R-${Date.now() % 100000}`;
      span.addEventListener("click", () => {
        detail.textContent = `点击了风险点 ${span.dataset.riskId}（${level}）`;
        detail.hidden = false;
      });
      n.splitText(start - offset);
      n.nextSibling.splitText(snippet.length);
      n.parentNode.insertBefore(span, n.nextSibling);
      n.parentNode.removeChild(n.nextSibling);
      return;
    }
    offset += len;
  }
}

document.getElementById("btn-add-annotation").addEventListener("click", () => {
  // Replace with a real snippet from your sample doc
  const snippet = prompt("输入要标注的原文片段（须与文档原文一致）：", "验收");
  if (snippet) highlightText(snippet, "high");
});

// ---- 4) V4: toggle original / annotated view ----
let showAnnotation = true;
document.getElementById("btn-toggle-original").addEventListener("click", () => {
  showAnnotation = !showAnnotation;
  container.classList.toggle("hide-annotations", !showAnnotation);
});

// ---- 5) dump DOM for deeper inspection ----
document.getElementById("btn-dump-dom").addEventListener("click", () => {
  console.log(container.outerHTML.slice(0, 5000));
});
```

### 4.5 `styles.css`

```css
/* Page-like wrapper to mimic Word page view */
.docx-wrapper {
  background: #f0f0f0;
  padding: 24px;
}
/* Risk annotation overlays (V3) */
.risk {
  cursor: pointer;
  border-radius: 3px;
  padding: 0 2px;
}
.risk-high   { background: rgba(255, 159, 67, 0.28); border-left: 3px solid #ff9f43; }
.risk-medium { background: rgba(255, 116, 165, 0.28); border-left: 3px solid #ff74a5; }
.risk-low    { background: rgba(116, 200, 255, 0.28); border-left: 3px solid #74c8ff; }

/* Original view: hide all annotation highlights */
.hide-annotations .risk {
  background: transparent !important;
  border-left: none !important;
}
```

### 4.6 运行

```bash
npx serve .
# open http://localhost:3000, load a sample .docx
```

---

## 5. 逐项验证步骤

### V2 — 中文文本与字体

1. 用 `complex.docx`（含宋体 + 黑体 + 西文混排）渲染。
2. **判定 A（必须）**：中文是否正常显示，无方块 / 乱码。
3. **判定 B（加分）**：打开浏览器 DevTools，检查中文文本节点的 `font-family` 计算值——是否为文档指定的中文字体（如「宋体」），还是 fallback 到浏览器默认。
4. 若 fallback：在 OOXML 源里确认该 run 有 `w:rFonts w:eastAsia="宋体"`，说明 docx-preview 未处理 eastAsia 属性（已知共性风险）。

### V1 — run 级 DOM 映射（🔴 架构关键，见 §6 专项）

1. 渲染 `complex.docx` 后点击「打印 DOM 结构」。
2. 检查渲染出的 DOM：段落 / run 是否带有可回溯到 OOXML 的标识（`data-*`、`id`、稳定结构顺序）。
3. 记录结论到 §6。

### V3 — 风险标注 overlay

1. 点击「模拟：在选中处加风险标注」，输入文档中真实存在的一句中文（如「服务上线即视为验收完成」）。
2. **判定**：该句是否被彩色背景包裹、可点击、弹出详情。
3. 重复用一句**跨加粗边界**的文本（如「甲方应**支付**全部费用」，「支付」是加粗 run），验证跨节点定位（本 demo 的简化版未处理跨节点；真实实现须用 `mark.js` `acrossElements`，见 §7）。

### V4 — 保真度

对照 Word 原文，检查：页眉 / 页脚 / 页码 / 页边距 / 表格边框 / 标题字号 / 列表编号 / 目录（TOC）是否还原。拍照记录差异。

### V5 — 性能

用 `long.docx`，记录控制台 `[render]` 耗时。

---

## 6. run 级映射探查（🔴 架构决策点）

**这是整个 Spike 最重要的一步**，直接决定后续架构（单一锚定引擎 vs 双引擎）。

### 6.1 为什么要探查

目标架构（单一锚定引擎）要求：

```
定位在 OOXML run 层算一次 → 权威锚点（段落 + run 范围）
                                ├─→ 导出：直接写 OOXML 批注/高亮（100% 精确）
                                └─→ 预览：锚点 → DOM 映射 → 高亮
```

**只有当 docx-preview 能把「OOXML 第 N 个 run」映射到「具体 DOM 节点」时，预览侧才能消费同一个锚点**，从而保证预览 / 导出位置完全一致。mammoth 做不到（丢 run），所以本 Spike 必须确认 docx-preview 行不行。

### 6.2 探查方法（由浅入深）

**方法 A — 检查渲染后 DOM 是否自带映射标识**
- 渲染后遍历 DOM，查看段落 / span 是否带 `data-*`、`id` 或可稳定推算的顺序索引。
- 若自带 → ✅ 直接可用。

**方法 B — 源码审查**
- 读 `node_modules/docx-preview` 的渲染逻辑，确认它解析 OOXML 时是否保留了 run 的顺序 / 索引信息，并是否写入 DOM。
- 重点看 `parse` 与 `render` 阶段是否丢掉 run 元数据。

**方法 C — Fork 注入标记**
- 若 A/B 均不满足但渲染结构稳定，fork docx-preview，在渲染时为每个 run 加 `data-run-index` / 段落加 `data-paragraph-index`。
- 代价：维护一个 fork（注意 docx-preview 仅 `renderAsync` 对外稳定，内部实现「随时可能变」，fork 有跟进成本）。

**方法 D — 退化到自解析**
- 若 docx-preview 完全不保留 run 元数据且结构不稳定 → 放弃 docx-preview 的「预览+映射」二合一，改为**自己用 JSZip 解析 OOXML**（`skills/docx` 的 unpack 思路在浏览器端复刻），生成带 run id 的结构化模型，预览和导出共用该模型。工作量最大但一致性最高。

### 6.3 记录结论（执行后填写）

| 探查项 | 结论 | 可用方法 |
|---|---|---|
| DOM 是否自带 run 映射标识 | ☐ 是 ☐ 否 | A |
| 源码是否保留 run 顺序/索引 | ☐ 是 ☐ 否 | B |
| 是否需要 fork 注入标记 | ☐ 是 ☐ 否 | C |
| 是否退化为自解析 | ☐ 是 ☐ 否 | D |

---

## 7. 标注定位的真实实现（Spike 之后）

本 Spike 的 demo 用简化版 `indexOf` 定位。**真实实现**应采用前序讨论确定的方案：

- **跨节点匹配**：用 [mark.js](https://mark.js/) 的 `acrossElements: true`，解决一段文本跨多个 `<span>`/`<b>` 的定位（OOXML run 拆分导致）。
- **引用偏差兜底**：AI 给的风险文本可能与原文有细微差异（标点 / 空格 / 轻微改写），用 `diff-match-patch`（Alloomi 已装）做模糊匹配，设相似度阈值。
- **双重锚定**：AI 输出 `{ clause（条款号，粗锚点）, riskText（原文片段，精锚点）, level, detail }`。先按 clause 缩小到段落，再在段内匹配 riskText；失败则模糊匹配；再失败回退整段高亮 + 待人工确认。
- **若 V1 通过（单一锚定引擎）**：定位在 OOXML run 层算一次，预览消费映射、导出直接写回，位置天然一致，上述 HTML 侧匹配仅作为预览的「呈现手段」而非「定位真源」。

---

## 8. 决策矩阵（Spike 结果 → 架构走向）

| V1 run 映射 | V2 中文 | V3 标注 | V4 保真 | 结论 |
|---|---|---|---|---|
| ✅ | ✅ | ✅ | ✅/🟡 | **采用 docx-preview + 单一锚定引擎**（最优，预览/导出一致） |
| ❌ | ✅ | ✅ | ✅ | 采用 docx-preview + 双引擎（预览 mark.js 独立定位，接受轻微错位） |
| ❌ | ✅ | ✅ | 🟡 | 评估 mammoth 双引擎（更轻，反正都双引擎）或自解析 |
| — | ❌ | — | — | **淘汰 docx-preview**，转 LibreOffice→PDF 或自解析 |

---

## 9. 中文支持说明

- **文本显示**：docx-preview 基于 JSZip 解析 OOXML，Unicode 中文正常显示，**不会乱码**。
- **中文字体**：OOXML 中文字体靠 `w:rFonts w:eastAsia` 指定；多数 JS 渲染器（docx-preview 大概率在内）只读 `ascii`/`hAnsi` 忽略 `eastAsia`，导致中文 fallback 到默认字体。**这是共性风险，非 docx-preview 独有，需本 Spike V2 实测确认。**
- **对本场景影响**：标注功能（高亮 / 点击）与字体无关，不受影响。即使字体 fallback，中文仍可读。可在预览端用 CSS 固定中文字体栈兜底：
  ```css
  .docx-wrapper { font-family: "Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", sans-serif; }
  ```
- **与导出的一致性**：导出走 OOXML 写回（真中文字体），预览若 fallback 会字体不一致，但**位置一致**（单一锚定引擎保证），用户无感。

---

## 10. 风险与回退方案

| 风险 | 说明 | 回退 |
|---|---|---|
| 内部 API 不稳定 | docx-preview 仅 `renderAsync` 对外稳定，内部解析/渲染实现「随时可能变」 | 不依赖内部 API；若需 fork，锁定版本 |
| run 映射拿不到 | V1 失败 | 双引擎架构 或 自解析 OOXML |
| 中文乱码（极端） | V2 失败 | 转 LibreOffice→PDF.js 预览（已有 pdf.worker），但标注叠加需坐标定位 |
| 保真度不足 | V4 差 | LibreOffice→PDF 路线（最高保真） |
| 备选库 | — | [@js-preview/docx](https://www.npmjs.com/package/@js-preview/docx)（多格式）、mammoth（已有，双引擎） |

---

## 11. 交付物

执行完本 Spike，应产出：

- [ ] 一份可运行的 `spike-docx-preview` demo（含 3 份中文样本的渲染截图）。
- [ ] §6.3 run 映射探查结论表（填写）。
- [ ] V1–V5 验证结果与截图记录。
- [ ] §8 决策矩阵的勾选结论，明确下一步架构走向（单一锚定引擎 / 双引擎 / 自解析 / 换库）。
- [ ] 一句话结论：**docx-preview 是否可作为合同风险标注的预览渲染层。**

---

## 附录 A：相关库速查

| 库 | 用途 | 本方案角色 |
|---|---|---|
| `docx-preview` | docx → 高保真 HTML 渲染 | 预览渲染（本 Spike 验证对象） |
| `mammoth` | docx → 语义 HTML / Markdown | 备选（Alloomi 已用，双引擎场景） |
| `mark.js` | 给定文本 → DOM 跨节点高亮 | 标注 overlay（V1 失败时的双引擎定位） |
| `diff-match-patch` | 字符级模糊匹配 | 引用偏差兜底（Alloomi 已装） |
| `skills/docx`（Python） | OOXML unpack/pack/comment/validate | 导出标注 Word（写回批注/高亮） |
| `@js-preview/docx` | 多格式文档预览 | 备选预览库 |

## 附录 B：与导出（OOXML 写回）的关系

本 Spike 只验证**预览侧**。导出侧（把风险点写回 docx 成批注 / 高亮）走 `skills/docx` 工具链（unpack → 在 document.xml 定位 → 插 `<w:commentRangeStart/End>` + 写 comments.xml → pack → validate），独立于预览。两侧**共享标注数据 `{clause, riskText, level, detail}`**：

- **V1 通过**：两侧进一步共享「OOXML run 锚点」（单一锚定引擎），位置完全一致。
- **V1 失败**：两侧各做定位（双引擎），预览用 mark.js、导出用 OOXML 匹配，位置可能有轻微偏差。

> 导出侧的详细设计另文（OOXML 批注/高亮写回规格），不在本 Spike 范围。
