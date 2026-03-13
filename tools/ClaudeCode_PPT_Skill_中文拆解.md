# Claude Code 官方 `pptx` Skill 中文拆解

整理时间：2026-03-09  
整理目的：先看懂 Anthropic 官方公开的 `pptx` skill 是怎么搭的，再决定哪些思路值得迁移到我们自己的工作流里。

说明：

- 这不是官方文档的逐字翻译，而是基于公开资料做的中文整理版。
- 重点不是“翻成中文就结束”，而是把 skill 的结构、依赖、工作流、脚本职责讲清楚。
- 本文只使用公开官方资料，不混入社区二手转述。

---

## 0. 一句话先讲结论

Anthropic 官方公开的 `pptx` skill，**不是单押一个库**，而是一个混合工作流：

1. **从零新建 PPT**：走 `PptxGenJS`
2. **基于现有 PPT / 模板修改**：走 `OOXML 解包 -> 改 XML -> 再打包`
3. **抽取文本 / 理解内容**：走 `markitdown`
4. **做预览 / 质检**：走 `LibreOffice + pdftoppm`

这件事很重要，因为它说明官方自己也承认：

- “从零生成新 PPT”
- “高保真编辑一个复杂现有 PPT”

这其实是两类问题，通常不会靠同一个高层库一次性解决。

---

## 1. 官方 skill 放在哪，公开到了什么程度

Anthropic 官方帮助中心确认 Claude 有内置 skills，其中包含 PowerPoint。  
Anthropic 官方 GitHub 仓库 `anthropics/skills` 又说明：仓库里的这些 doc skills 是 Claude 文档能力的公开参考实现，但**线上真实行为可能和公开实现不完全一样**。

所以你要这样理解这份资料：

- 它足够真实，能看出官方思路
- 但不能把它当成“线上代码一比一镜像”

---

## 2. `pptx` skill 的目录结构大概长什么样

从官方仓库可以看出，`skills/pptx/` 里至少有这些关键文件：

```text
skills/pptx/
  SKILL.md
  editing.md
  pptxgenjs.md
  scripts/
    add_slide.py
    clean.py
    thumbnail.py
    office/
      unpack.py
      pack.py
      validate.py
      soffice.py
      ... 其他辅助脚本/校验资源
```

可以先把它理解成 3 层：

1. **总说明层**
   `SKILL.md`

2. **两条主工作流说明层**
   `pptxgenjs.md`、`editing.md`

3. **真正落地执行的脚本层**
   `scripts/`

这个组织方式很值得学，因为它不是把所有说明都堆进一个大文件里，而是：

- `SKILL.md` 负责告诉模型“什么时候走哪条路”
- 细分文档负责把具体工作法讲清楚
- 脚本负责把容易出错的步骤固化下来

---

## 3. `SKILL.md` 在说什么

`SKILL.md` 的作用，不是教人类看 PPT，而是教模型：

- 什么时候调用这个 skill
- 遇到不同任务走哪条分支
- 本 skill 依赖什么工具

### 3.1 它的任务分流非常清楚

官方文档里大致把 PPT 相关任务分成几类：

1. **读 / 分析现有 PPT**
   用 `markitdown` 先把 `.pptx` 里的内容抽出来理解。

2. **基于现有 PPT 或模板去改**
   去看 `editing.md`，也就是“解包 OOXML 再改”的路线。

3. **从零生成一个新 PPT**
   去看 `pptxgenjs.md`，也就是 `PptxGenJS` 路线。

4. **把 PDF 转成图再放进 PPT**
   这条是辅助路线，用 `pdf2image` 类能力把 PDF 页面图片化，再拼进 slides。

5. **生成后做验证**
   会要求再读一遍生成结果，或者出缩略图、预览图做 QA。

### 3.2 它列出的依赖很有代表性

`SKILL.md` 里明确列了几类依赖：

- `markitdown[pptx]`
- `Pillow`
- `pptxgenjs`
- `LibreOffice`
- `pdftoppm`

这几样拼在一起，其实就是一个完整链路：

- `markitdown`：读内容
- `pptxgenjs`：生新文件
- `LibreOffice / pdftoppm`：渲染预览
- `Pillow`：处理图片素材

一句话：**官方 skill 不是“只会写 PPT”，而是把读取、生成、预览、验证都绑在一起了。**

---

## 4. `pptxgenjs.md` 这条路线在干什么

这份文档对应的是：

- “从零创建一个新的 PPT”

它的思路非常典型，基本可以概括成：

1. 新建一个 `PptxGenJS` 演示对象
2. 设定页面尺寸、主题、页边距等基础参数
3. 一页一页加 slide
4. 往 slide 里放文本、图片、表格、图表
5. 最后导出为 `.pptx`

### 4.1 它为什么选 `PptxGenJS`

因为这个场景里，模型最适合写的是这种高层命令：

- 新增一页
- 放一个标题
- 放一张图
- 画一个表格
- 把元素摆到某个区域

而不是直接写：

- `[Content_Types].xml`
- `presentation.xml`
- `slide1.xml`
- `slide1.xml.rels`

换句话说：

- `PptxGenJS` 是“让模型用对象 API 写 PPT”
- OOXML 是“让模型手工拼压缩包里的工程文件”

前者更适合新建内容，后者更适合保真编辑。

### 4.2 这份文档强调了哪些实践点

从公开文档能看出，官方不是只教“怎么写代码”，还强调这些约束：

- 不要让一页堆太多文字
- 标题和正文要有清晰层级
- 位置、边距、色彩和对齐要有一致性
- 生成后要再做预览校验

这说明他们把 PPT 生成看成：

- 一半是文件生成问题
- 一半是版面质量问题

这和你现在的方向其实很接近。  
你关心的不是“能不能出一个文件”，而是“能不能出一个像样的文件”。

---

## 5. `editing.md` 这条路线在干什么

这份文档对应的是：

- “我已经有一个 PPT / 模板了，现在只想改其中一部分”

这里官方没有继续强推 `PptxGenJS`，而是改成了更底层的路线：

1. 先把 `.pptx` 解包
2. 定位到需要修改的 XML / 资源
3. 做有针对性的变更
4. 清理脏数据
5. 校验结构合法性
6. 再打包回 `.pptx`

### 5.1 为什么这里不直接用高层库

因为“现有 PPT 编辑”最难的不是写出新对象，而是：

- 不要把原模板搞坏
- 不要丢母版、版式、主题关系
- 不要让已有页码、占位符、备注、动画、关系表乱掉

如果一个库擅长“新建”，不代表它擅长“高保真修改已有复杂工程”。

Anthropic 官方 skill 这里直接回到底层，说明他们很清楚这个边界。

### 5.2 这条路线的真实含义

它本质上是在说：

- 如果目标是“快速生成一个新 deck”，走高层库
- 如果目标是“尽量保留现有 deck 的原貌”，走 OOXML

这也是你后面做“个人 PPT 模板自动化”时非常重要的分界线。

---

## 6. `scripts/` 目录大致在做什么

从文件名就能读出这套 skill 的工程思路。
这一节是结合官方公开文件名、目录结构和上层文档说明做的职责归纳，不是对每个脚本逐行翻译。

### 6.1 `office/unpack.py`

职责可以理解成：

- 把 `.pptx` 解压成一个可操作的目录结构
- 让后续脚本可以直接改 XML 和资源文件

### 6.2 `office/pack.py`

职责可以理解成：

- 把改完的目录重新打回 `.pptx`

### 6.3 `office/validate.py`

职责可以理解成：

- 对改完的 PPT 结构做校验
- 尽早发现关系缺失、XML 结构不合法、引用断裂之类的问题

### 6.4 `office/soffice.py`

名字已经很明显了：

- 借助 LibreOffice 做文件转换、渲染或辅助检查

### 6.5 `add_slide.py`

大概率对应：

- 在编辑现有 deck 时新增 slide
- 同时处理和 slide 相关的关系、编号、资源引用

这类动作如果手工做，很容易把 `presentation.xml`、`presentation.xml.rels`、`slides/_rels/` 一起搞乱，所以官方把它做成了脚本。

### 6.6 `clean.py`

可以理解成：

- 对编辑后的 XML / 目录做清理
- 去掉无效内容、修正不整洁结构、减少后续打包问题

### 6.7 `thumbnail.py`

作用很像：

- 生成缩略图或预览图
- 用于让模型或人快速检查页面有没有明显崩坏

这一步非常关键，因为 PPT 文件“结构合法”不等于“视觉正常”。

---

## 7. 如果把这份 skill 画成流程图，大概是这样

### 7.1 路线 A：读 / 分析 PPT

```text
现有 .pptx
  -> markitdown 抽文字/结构
  -> 模型理解内容
  -> 输出分析结果
```

### 7.2 路线 B：从零新建 PPT

```text
需求描述
  -> 模型写 PptxGenJS 脚本
  -> 导出 .pptx
  -> 渲染预览 / QA
  -> 交付
```

### 7.3 路线 C：基于模板改 PPT

```text
现有 .pptx / 模板
  -> unpack.py 解包
  -> 模型/脚本定位并修改 OOXML
  -> clean.py 清理
  -> validate.py 校验
  -> pack.py 打包
  -> 缩略图 / 渲染 QA
  -> 交付
```

从这个流程你能看到官方 skill 的一个核心思想：

**不要把“理解 PPT”“生成 PPT”“修改 PPT”“验证 PPT”混成一步。**

他们把每一步拆开了。

---

## 8. 这份 skill 最值得我们学的，不是某个库名，而是这些搭法

### 8.1 任务分流

它没有说“所有 PPT 问题都用同一把锤子敲”。

而是先分：

- 读
- 新建
- 编辑
- 验证

这比“统一一个库打天下”成熟得多。

### 8.2 文档分层

它不是一个巨长 prompt，而是：

- 总入口文档
- 分路线文档
- 脚本层

这非常适合协作，也方便后续替换某一层。

### 8.3 把容易错的步骤脚本化

比如：

- 解包
- 重新打包
- 校验
- 缩略图生成

这些动作不应该每次都靠模型临场发挥。  
官方 skill 把它们收进脚本，就是为了把不稳定部分降下来。

### 8.4 生成后一定做 QA

这是最容易被低估的一点。

PPT 不是代码文件那种“能跑就算成功”。  
PPT 真正的验收标准其实是：

- 文字有没有溢出
- 图片有没有变形
- 排版有没有崩
- 页面对齐有没有乱

所以官方 skill 明显是把“预览 / 缩略图 / 再检查”当成标配步骤。

---

## 9. 对我们当前工作的直接启发

如果把这套思路迁移到我们仓库里，我觉得最值得学的不是“照抄 Anthropic 的所有脚本”，而是先照抄它的分层思路：

1. **结构学习层**
   继续用我们现在的 OOXML demo，先让人看懂 `presentation.xml / slide.xml / .rels`

2. **新建层**
   选一个高层库，从零生成新 deck

3. **模板编辑层**
   针对固定版式和既有模板，走更高保真的编辑路线

4. **QA 层**
   生成预览图，检查页面有没有崩

也就是说，官方 skill 给我们的最大启发是：

**PPT 自动化不是一个“单库问题”，而是一个“工作流问题”。**

---

## 10. 我对这份官方 skill 的判断

如果只看工程成熟度，这份 skill 最强的地方在于：

- 它很清楚不同任务边界
- 它不迷信单一库
- 它把 QA 当成流程的一部分

如果只看实现难度，这份 skill 也说明了一件事：

- 想把 PPT 自动化做得像回事，最后大概率还是要碰到 OOXML

只是，**不是所有场景都该一上来就碰 OOXML**。

更合理的顺序应该是：

1. 先用高层库解决“能生成”
2. 再用模板 / OOXML 解决“更像原来的样子”
3. 最后用渲染 QA 解决“视觉稳定”

---

## 11. 后续如果继续深挖，最值得看的 3 个点

如果你准备继续研究这份 skill，我建议下一轮重点看这 3 个问题：

1. `PptxGenJS` 那条路线里，官方是怎么约束版面质量的？
2. `editing.md` 那条路线里，官方到底改了哪些 OOXML 部件？
3. `thumbnail.py + soffice.py` 这套 QA 流程，能不能迁移到我们自己的 PPT 生成链路里？

---

## 12. 官方资料链接

- Anthropic Help Center: `https://support.claude.com/en/articles/12512180-use-skills-in-claude`
- Anthropic Skills 仓库：`https://github.com/anthropics/skills`
- `skills/pptx/SKILL.md`：`https://github.com/anthropics/skills/blob/main/skills/pptx/SKILL.md`
- `skills/pptx/pptxgenjs.md`：`https://github.com/anthropics/skills/blob/main/skills/pptx/pptxgenjs.md`
- `skills/pptx/editing.md`：`https://github.com/anthropics/skills/blob/main/skills/pptx/editing.md`

如果你愿意，我下一步可以继续做两件事里的任意一件：

1. 把 `pptxgenjs.md` 单独拆成一份更细的中文笔记
2. 把 `editing.md` 里的 OOXML 工作流继续拆成“解包 -> 改什么 -> 怎么验证”的流程图
