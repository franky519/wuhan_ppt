# PPTX（OOXML）架构小白入门：把 PPT 当成“压缩包里的工程文件”

（本文件位于 `tools/`，用于与课程内容文档隔离。）

适用对象：**完全小白**，想弄明白“代码生成 PPT 到底在改什么”。  
你会收获：能看懂 `.pptx` 里哪些文件管什么、`x/y/cx/cy` 是怎么控制位置的、为什么有一堆看似“链接”的 `http://schemas...`。

---

## 0. 一句话先讲明白

**`.pptx` 不是一个“神秘二进制文件”，它本质是一个 ZIP 压缩包**：  
里面放着很多 XML（描述“这一页有哪些东西、每个东西摆在哪”）+ 图片/音频等资源文件。  
PowerPoint 打开 `.pptx` 时，会按这些 XML 把页面“画出来”。

你可以把它类比成：

- 网页：`HTML(结构) + CSS(样式) + 浏览器(渲染引擎)`
- PPTX：`Slide XML(结构) + Theme/Master/Layout(样式/模板) + PowerPoint(渲染引擎)`

最大的差异：**PPT 更像“画板/海报/SVG”**，大量布局是“绝对坐标摆放”，不像网页那样默认是流式排版。

---

## 1. OOXML / OpenXML / PPTX：这些词到底是什么关系？

- **OOXML（Office Open XML）**：微软 Office 文档的开放标准之一（Word/Excel/PPT 都有对应的 XML 规范）。
- **PPTX**：PowerPoint 的 OOXML 文件格式（`.pptx`）。  
- 你看到的那些 `http://schemas.openxmlformats.org/...`：  
  **不是上网链接**，而是标准里用来“全局唯一命名”的标识符（类似“身份证号”），PowerPoint 用它来识别 XML 标签属于哪套语法、关系是什么类型。

---

## 2. PPTX 的“工程结构”总览（最重要的一张地图）

一个典型 `.pptx` 解压后大概长这样（简化版）：

```
[Content_Types].xml         # 清单：告诉 Office 每种文件/部件是什么类型
_rels/.rels                 # 总入口关系：指向 ppt/presentation.xml 等
docProps/
  core.xml                  # 标题、作者、创建时间等元数据
  app.xml                   # 应用信息、页数等
ppt/
  presentation.xml          # “这份演示文稿”本体：有哪些 slide、页面尺寸等
  _rels/presentation.xml.rels
                            # presentation 的关系表：指向 slide、master、theme...
  slides/
    slide1.xml              # 第 1 页：有哪些形状/文本框/图片，它们在哪里
    _rels/slide1.xml.rels    # 第 1 页的关系表：这页引用了哪些图片、版式等
  slideMasters/
    slideMaster1.xml        # 母版：统一的“骨架/全局规则”
    _rels/slideMaster1.xml.rels
  slideLayouts/
    slideLayout1.xml        # 版式：标题页/正文页/两栏页等占位符布局
    _rels/slideLayout1.xml.rels
  theme/
    theme1.xml              # 主题：颜色、字体等“设计系统”
  media/
    image1.png              # 图片资源
```

你可以记住三个“胶水”概念（非常关键）：

1) **`[Content_Types].xml` = 目录/清单**  
   没它，Office 可能不知道某个 XML 属于“slide”还是“theme”，文件就打不开或报错。

2) **`.rels` = 路由表/外键表**  
   PPT 的 XML 里经常只写 `rId2` 这种“引用号”，真正指向哪个文件在同目录的 `.rels` 里。

3) **`presentation.xml` = 主目录**  
   它列出“这份 PPT 有哪些 slide、尺寸多大、引用哪个 master”。

---

## 3. 关系（Relationship）怎么理解？——把 `rId` 当作“插线板插口”

PPTX 里最常见的套路是：

- 在页面 XML 里写：`r:embed="rId2"`
- 在 `slide1.xml.rels` 里写：`Id="rId2" Target="../media/image1.png"`

你可以把它想象成：

- `rId2` 是“插口编号”
- `.rels` 文件告诉你：这个插口连到哪条线（哪个资源文件）
- `Type=".../image"` 告诉你这条线的“类型”（图片/版式/主题……）

这样做的好处是：**页面内容和资源文件解耦**，引用关系统一管理。

---

## 4. 一页 Slide 的核心：元素树（spTree）+ 绝对坐标（x/y/cx/cy）

每一页 `ppt/slides/slideX.xml` 里，核心通常是：

- `p:spTree`：这页所有“图形对象”的树（可以理解成图层列表）
  - `p:sp`：shape（形状/文本框常在这里）
  - `p:pic`：picture（图片）
  - `p:graphicFrame`：图表、表格等复杂对象的框架

### 4.1 位置和大小：`a:xfrm` 里的四个值

最常见的定位写法在：

```xml
<a:xfrm>
  <a:off x="..." y="..."/>
  <a:ext cx="..." cy="..."/>
</a:xfrm>
```

含义是：

- `x/y`：左上角坐标
- `cx/cy`：宽/高（可以读作 *c* = “长”，*x* = 横向，*y* = 纵向）

单位是 **EMU**（English Metric Unit）：

- `1 inch = 914400 EMU`
- 16:9 宽屏常见页面尺寸（PowerPoint 内部）大概是：`cx=12192000, cy=6858000`

所以你会发现：PPT 更像“画板摆盒子”，而不是网页那种自动排版。

---

## 5. 文本框到底怎么存？（从“盒子”到“文字”）

一个文本框通常是 `p:sp`，并带 `p:txBody`：

- `p:spPr`：这个盒子的形状、位置、填充、边框……
- `p:txBody`：文字内容（段落 `a:p`、文字运行 `a:r`、具体文本 `a:t`）

文字样式常见在：

- `a:rPr`：字体大小 `sz`、加粗 `b`、颜色 `a:solidFill` 等

注意：**换行、自动缩放（autofit）、段落间距**这些细节都能写，但“看起来刚刚好”往往需要大量调参，这也是“AI 生成 PPT 容易不精致”的根源之一。

---

## 6. 为什么你会感觉“PPT 很开放、网页更规矩”？

你这个直觉非常准确，可以这样记：

### 网页：默认“流式排版”

- 你写 `HTML + CSS`，浏览器会帮你做很多默认布局：换行、重排、响应式……
- 你用 Tailwind/栅格系统时，基本等于把“留白、字号层级、对齐”做成了规则。

### PPT：默认“绝对坐标画板”

- 你要自己决定每个盒子摆哪、占多大、和别的盒子怎么对齐。
- PPT 也有“规矩化”的方式：**Theme + Master + Layout + Placeholder**  
  但一旦你绕开占位符，开始随意摆文本框/形状，就又回到“画板模式”了。

一句话：**网页的“规矩”来自布局引擎和 CSS 规则；PPT 的“规矩”来自模板体系，但很多人实际用法是手工摆放。**

---

## 7. Theme / Master / Layout：PPT 的“设计系统三件套”

如果你希望“代码生成 PPT 又稳又好看”，最推荐走这条路：

1) **Theme（主题）**：统一颜色、字体等“风格变量”
2) **Master（母版）**：统一页眉页脚、logo、背景、通用占位符
3) **Layout（版式）**：标题页/正文页/两栏页等具体占位符位置

然后代码只做一件事：**往占位符里填内容**（像填表），而不是从零画每个盒子。

这就是你说的“我就那几个固定模板”——这类场景非常适合让 AI/程序来做。

---

## 8. 用本仓库的 demo 快速对照（从 0 到看懂 XML）

我在仓库里放了一个最小 demo（用于学习结构，不追求美观）：

- 生成脚本：`tools/pptx_ooxml_demo/make_pptx_from_png.py`
- 生成产物：`tools/pptx_ooxml_demo/out/ooxml_demo.pptx`
- 解出来的关键 XML：`tools/pptx_ooxml_demo/out/ppt__slides__slide1.xml`

你可以在 `ppt__slides__slide1.xml` 里重点找两类东西：

1) **图片引用**
   - `a:blip r:embed="rId2"`：说明这张图的资源 id 是 `rId2`
   - 去看 `ppt__slides___rels__slide1.xml.rels`：`rId2` 指向 `../media/image1.png`

2) **位置/大小**
   - 搜 `<a:off` 和 `<a:ext`：就是每个对象的 `x/y/cx/cy`

---

## 9. 小白常见“坑”（你以后看起来更像专家）

- **字体不一致/丢字**：不同电脑没有同一款字体；PPT 可能回退字体导致版式变化。
- **自动换行不可控**：同一句话，字体/字号稍变就换行，版面就“崩”。
- **单位是 EMU**：肉眼看不出数值含义，建议先用“模板占位符”减少你算坐标的次数。
- **图层顺序（z-order）**：谁盖住谁取决于在 XML 里出现顺序/对象层级。
- **图表/表格更复杂**：会引入更多部件（chart、embedded workbook 等），初学先别碰。

---

## 10. 最推荐的“工程化路线”（给你的实操建议）

如果你目标是“让 AI 自动出一份看起来靠谱的 PPT”，不要从“写 XML”起步，最好走：

1) 先做出一个你满意的 `.pptx` 模板（母版/版式/占位符都整理好）
2) 程序只负责：按页选择 layout → 填标题/要点/图片
3) 最后人工做 5 分钟精修（校对、替换图片、微调字数）

这样成功率最高、成本最低，也最符合你说的“固定版式反复用”的场景。

---

## 11. 练习：不用 unzip，也能看 PPTX 里面有什么

如果你电脑没有 `unzip`，用 Python 也能快速查看：

```bash
python3 - <<'PY'
import zipfile
from pathlib import Path
pptx = Path("tools/pptx_ooxml_demo/out/ooxml_demo.pptx")
with zipfile.ZipFile(pptx) as zf:
    for name in sorted(zf.namelist())[:30]:
        print(name)
PY
```

---

如果你愿意，把你“常用的 3–5 个版式”截图/示例页发我（PNG 就行），我可以帮你把它们整理成“版式规格表”（每页字段、字数上限、占位符命名），这样你以后让 AI 生成内容 → 程序填模板，会非常稳。  
