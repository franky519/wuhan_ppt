# PPTX（OOXML）架构入门：按 demo 文件一步一步看懂一份 PPT

（本文件位于 `tools/`，用于和课程正文隔离。）

适用对象：完全小白，想先看懂“PPT 到底由哪些文件拼出来”。  
本文目标：不是背术语，而是让你能顺着仓库里的 demo 文件，亲手把一份 PPT 的主干结构看明白。

---

## 0. 先给一句最重要的结论

**`.pptx` 本质上就是一个 ZIP 压缩包。**

里面有两类东西：

- XML：告诉 PowerPoint 这一页有什么、摆在哪里、引用了什么
- 资源文件：图片、音频、图表数据等

你可以把它理解成：

- `presentation.xml`：整份 PPT 的总目录
- `slide1.xml`：第 1 页的施工图
- `slide1.xml.rels`：第 1 页的外链清单

真正难的地方不是“文件格式有多神秘”，而是 PPT 很像“手工摆盒子”，大量对象都靠绝对坐标控制。

---

## 1. 先说明：本仓库里的 `out/` 不是完整解压目录

先看这个目录：

- `tools/pptx_ooxml_demo/out/ooxml_demo.pptx`
- `tools/pptx_ooxml_demo/out/README.md`

这里有两层东西：

1. `ooxml_demo.pptx`
   这是真正的 PPT 文件。

2. 旁边那些 XML
   这是为了教学，从 `.pptx` 里抽出来的关键部件，不是完整解压后的所有文件。

为了方便你直接在仓库里点开看，文件名做了“拍平”处理：

- 压缩包内部原始路径：`ppt/slides/_rels/slide1.xml.rels`
- 在 `out/` 里的展示文件名：`ppt__slides___rels__slide1.xml.rels`

也就是说：

- **内容是真实的**
- **名字是为了教学改过的**

这一点很重要。之前 demo 最容易让人误解的地方，就是容易把 `out/` 当成完整的解压结构。现在已经把关键链路补齐了，但你还是要知道：它是“教学视图”，不是完整工程目录。

---

## 2. 先不要全看，先抓住 5 个最关键文件

你第一次看，只盯住下面 5 个文件就够了：

1. `tools/pptx_ooxml_demo/out/_rels__.rels`
2. `tools/pptx_ooxml_demo/out/ppt__presentation.xml`
3. `tools/pptx_ooxml_demo/out/ppt___rels__presentation.xml.rels`
4. `tools/pptx_ooxml_demo/out/ppt__slides__slide1.xml`
5. `tools/pptx_ooxml_demo/out/ppt__slides___rels__slide1.xml.rels`

它们分别像什么：

- `_rels__.rels`：整份压缩包的“总入口”
- `ppt__presentation.xml`：整份 PPT 的“目录页”
- `ppt___rels__presentation.xml.rels`：目录页里那些 `rId` 到底指向谁
- `ppt__slides__slide1.xml`：第 1 页本身长什么样
- `ppt__slides___rels__slide1.xml.rels`：第 1 页里用到的图片和版式从哪来

如果这 5 个你看懂了，后面的 `layout / master / theme` 只是往上再加一层公共规则。

---

## 3. 推荐阅读顺序：像追快递一样顺着“引用链”往下看

最推荐这样看：

1. 先看入口 `_rels__.rels`
2. 再看总目录 `presentation.xml`
3. 再看总目录的关系表 `presentation.xml.rels`
4. 再看第 1 页 `slide1.xml`
5. 最后看第 1 页的关系表 `slide1.xml.rels`

你可以把 `rId` 想成“快递单号”：

- XML 里只写 `rId2`
- `.rels` 文件才告诉你 `rId2` 对应的是哪一个真实文件

---

## 4. 第一步：看 `_rels__.rels`，找到整份 PPT 的入口

文件：

- `tools/pptx_ooxml_demo/out/_rels__.rels`

内容里最关键的是这句：

```xml
<Relationship Id="rId1"
  Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
  Target="ppt/presentation.xml"/>
```

大白话解释：

- `Target="ppt/presentation.xml"` 的意思是：真正的 PPT 主体在 `ppt/presentation.xml`
- 所以 PowerPoint 打开这个压缩包时，不是到处乱找，而是先从这里进

你可以把它理解成：

- `_rels__.rels` 是大楼门口的导览牌
- 它先告诉你：请先去 `presentation.xml`

---

## 5. 第二步：看 `presentation.xml`，知道这份 PPT 有哪些页

文件：

- `tools/pptx_ooxml_demo/out/ppt__presentation.xml`

最值得看的有两段。

第一段：

```xml
<p:sldIdLst>
  <p:sldId id="256" r:id="rId2"/>
</p:sldIdLst>
```

这表示：

- 这份 PPT 里挂着一个 slide
- 这个 slide 在这里只写成了 `rId2`
- 具体 `rId2` 是哪一页，要去它自己的关系表里查

第二段：

```xml
<p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>
```

这表示：

- 整份 PPT 的页面尺寸是 16:9
- `cx` 是宽，`cy` 是高
- 单位不是像素，而是 EMU

先不用死记 EMU。你只要知道一件事：

- **PPT 内部很喜欢用一套很大的整数来管位置和尺寸**
- **所以它本质上更像画板，不像网页**

---

## 6. 第三步：看 `presentation.xml.rels`，把 `rId2` 解开

文件：

- `tools/pptx_ooxml_demo/out/ppt___rels__presentation.xml.rels`

这里最关键的是：

```xml
<Relationship Id="rId2"
  Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
  Target="slides/slide1.xml"/>
```

现在你就能把前面两步连起来了：

1. `presentation.xml` 里说：我有一页，编号叫 `rId2`
2. `presentation.xml.rels` 里说：`rId2` 实际上就是 `slides/slide1.xml`

也就是说：

- `presentation.xml` 负责“登记”
- `presentation.xml.rels` 负责“翻译”

所以一份 10 页或 40 页的 PPT，本质也只是这里会有更多 `slide`：

- `slide1.xml`
- `slide2.xml`
- `slide3.xml`
- ...

原理不会变。

---

## 7. 第四步：看 `slide1.xml`，理解“这一页到底放了什么”

文件：

- `tools/pptx_ooxml_demo/out/ppt__slides__slide1.xml`

这份 demo 的第 1 页很简单，只有两样东西：

1. 一张铺满整页的图片
2. 一个放在上面的文本框

### 7.1 先看图片

在这个文件里你会看到：

```xml
<p:pic>
  ...
  <p:blipFill>
    <a:blip r:embed="rId2"/>
  </p:blipFill>
  <p:spPr>
    <a:xfrm>
      <a:off x="0" y="0"/>
      <a:ext cx="12192000" cy="6858000"/>
    </a:xfrm>
  </p:spPr>
</p:pic>
```

怎么理解：

- `<p:pic>`：这是一张图片对象
- `r:embed="rId2"`：这张图片的真实资源编号叫 `rId2`
- `<a:off x="0" y="0"/>`：左上角从页面原点开始
- `<a:ext cx="12192000" cy="6858000"/>`：宽高和整页一样大

所以这张图片是“铺满整页”的背景图。

### 7.2 再看文本框

同一个文件里还有这段：

```xml
<p:sp>
  ...
  <a:xfrm>
    <a:off x="914400" y="731520"/>
    <a:ext cx="9144000" cy="822960"/>
  </a:xfrm>
  ...
  <a:t>DEMO：这个文本框的位置/大小由 XML 的 x/y/cx/cy 控制</a:t>
</p:sp>
```

怎么理解：

- `<p:sp>`：这里是一块 shape，文本框通常也放在这里
- `x / y`：左上角坐标
- `cx / cy`：文本框宽高
- `<a:t>`：真正显示出来的文本内容

也就是说，你看到页面上一个文本框，其实背后就是：

- 一块盒子
- 一个坐标
- 一段文字

这也是代码生成 PPT 最常改的地方。

---

## 8. 第五步：看 `slide1.xml.rels`，把图片和版式解开

文件：

- `tools/pptx_ooxml_demo/out/ppt__slides___rels__slide1.xml.rels`

这里你会看到两条关系：

```xml
<Relationship Id="rId1"
  Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
  Target="../slideLayouts/slideLayout1.xml"/>

<Relationship Id="rId2"
  Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
  Target="../media/image1.png"/>
```

这两条关系非常关键。

第一条说明：

- `rId1` 指向版式 `slideLayout1.xml`
- 所以这页并不是完全脱离模板单独存在

第二条说明：

- `rId2` 指向图片 `image1.png`
- 所以前面 `slide1.xml` 里那个 `<a:blip r:embed="rId2"/>`，现在终于知道真实图片是谁了

把这两份文件合起来，你就能读懂一句完整的话：

1. `slide1.xml` 说：我这里放了一张图，编号 `rId2`
2. `slide1.xml.rels` 说：`rId2` 就是 `../media/image1.png`

这就是 OOXML 里最常见的套路：

- 正文 XML 只写编号
- `.rels` 文件负责解编号

---

## 9. 第六步：再往上一层，看 `layout / master / theme`

如果你继续往上看，还会遇到这几层：

- `tools/pptx_ooxml_demo/out/ppt__slideLayouts__slideLayout1.xml`
- `tools/pptx_ooxml_demo/out/ppt__slideMasters__slideMaster1.xml`
- `tools/pptx_ooxml_demo/out/ppt__theme__theme1.xml`

可以先这样理解：

- `slideLayout`：这一页默认用哪种版式
- `slideMaster`：整份 PPT 更公共的页面骨架
- `theme`：颜色、字体、线条这些风格变量

如果你把 PPT 想成装修：

- `theme` 像配色和字体规范
- `master` 像整套房子的硬装规则
- `layout` 像某个房间的常见摆法
- `slide` 才是这一页真正放进去的内容

对“AI 能不能按你习惯生成 PPT”这个问题，真正关键的，其实就是这 3 层。

---

## 10. 如果是 10 页、30 页、40 页的 PPT，大致结构会怎样

结构不会换一套新逻辑，只是“同样的模式重复很多次”。

完整一点的 PPT 大概会像这样：

```text
[Content_Types].xml
_rels/.rels
docProps/
  core.xml
  app.xml
ppt/
  presentation.xml
  _rels/presentation.xml.rels
  slides/
    slide1.xml
    slide2.xml
    slide3.xml
    ...
    slide40.xml
    _rels/
      slide1.xml.rels
      slide2.xml.rels
      ...
  slideLayouts/
  slideMasters/
  theme/
  media/
    image1.png
    image2.png
    image3.png
    ...
```

页数一多，变化主要体现在这几件事：

- `presentation.xml` 里会登记更多页
- `presentation.xml.rels` 里会有更多 slide 映射
- 每一页都有自己的 `slideN.xml`
- 每一页通常也有自己的 `slideN.xml.rels`
- 图片、图表、媒体会越来越多

也就是说：

- **页数变多，结构主要是重复**
- **复杂度真正上升的地方，通常是图表、表格、动画、备注页、媒体资源**

---

## 11. 这个 demo 证明了什么，没证明什么

### 它证明了什么

- `.pptx` 确实就是由一堆 XML 和资源文件组成
- 一页 PPT 的图片、文本框、坐标、引用关系都能直接用 XML 表达
- `rId` 和 `.rels` 是理解 OOXML 的关键

### 它没证明什么

- 它没有证明“复杂 PPT 可以轻松自动生成”
- 它没有覆盖图表、表格、动画、备注、批注这些更复杂对象
- 它没有证明“只会写 XML 就能稳定做出符合个人审美的 PPT”

所以这份 demo 的定位应该是：

- **适合学结构**
- **不适合直接拿来当完整生产方案**

---

## 12. AI 到底能不能生成“符合我习惯”的 PPT

先给最务实的结论：

**能做出一个可用初稿，但很难在“从 0 开始”时就自动长成你最习惯的样子。**

原因不是 AI 不聪明，而是 PPT 这件事有两个难点：

1. 内容组织
   AI 比较擅长。

2. 版面审美和个人习惯
   AI 没那么稳，因为很多习惯其实没有被你明确写出来。

比如这些偏好，你平时自己可能都没有完全说清楚：

- 标题喜欢顶左还是居中
- 一页最多放几条 bullet
- 图片偏满版还是留白
- 小标题和正文的字号差多少
- 哪些页用图，哪些页只用字

如果让 AI 从零“自由发挥”，常见结果是：

- 信息不少
- 结构也像回事
- 但不够像你

### 哪种情况下，AI 更容易做得像你

最稳的是这条路：

1. 你先准备 3 到 5 个固定版式
2. 每个版式明确标题区、正文区、图片区、字数上限
3. AI 只负责选版式和填内容
4. 最后你人工微调 5 到 10 分钟

这样 AI 做出来的 PPT，才更容易“像你的习惯”，而不是“像某种通用模板”。

一句话总结：

- **让 AI 从零做美观 PPT，不稳**
- **让 AI 往你的模板里填内容，稳很多**

---

## 13. 小白最推荐的学习路线

如果你现在还是第一次看 demo，最推荐按这个顺序学：

1. 先只看 `_rels__.rels`
   搞懂入口在哪里。

2. 再看 `presentation.xml` 和 `presentation.xml.rels`
   搞懂整份 PPT 怎么挂很多页。

3. 再看 `slide1.xml` 和 `slide1.xml.rels`
   搞懂“页面内容”和“资源引用”怎么配合。

4. 最后再看 `layout / master / theme`
   搞懂模板体系为什么决定了“像不像你的习惯”。

如果你愿意，下一步最适合做的不是继续看抽象概念，而是直接拿这份 demo 做两个小实验：

1. 改 `slide1.xml` 里的文本内容
2. 改文本框的 `x / y / cx / cy`

这样你会最快建立直觉：  
**原来 PPT 在底层，真的就是“盒子 + 坐标 + 引用关系”。**
