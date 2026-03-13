# `tools/pptx_ooxml_demo/out/` 目录说明

这里存放 `ooxml_demo.pptx` 的教学版拆解结果。

- `ooxml_demo.pptx` 是最终可打开的 PPT 文件。
- 旁边这些 XML 不是“完整解压目录”，而是为了教学从 `.pptx` 里挑出来的关键部件。
- 文件名做了拍平处理，便于直接在仓库里点开看。

拍平规则很简单：

- 压缩包内部路径里的 `/` 会被替换成 `__`。
- 例如 `ppt/slides/_rels/slide1.xml.rels` 会变成 `ppt__slides___rels__slide1.xml.rels`。

本目录建议按下面顺序阅读：

1. `[Content_Types].xml` <- `[Content_Types].xml`：总清单：告诉 Office 每个部件是什么类型。
2. `_rels__.rels` <- `_rels/.rels`：压缩包总入口：先把 PowerPoint 引到 ppt/presentation.xml。
3. `ppt__presentation.xml` <- `ppt/presentation.xml`：整份 PPT 的总目录：有哪些页、页面尺寸多大。
4. `ppt___rels__presentation.xml.rels` <- `ppt/_rels/presentation.xml.rels`：presentation.xml 的关系表：把 rId 映射到具体 slide/master。
5. `ppt__slides__slide1.xml` <- `ppt/slides/slide1.xml`：第 1 页的内容：这一页有哪些对象、坐标是多少。
6. `ppt__slides___rels__slide1.xml.rels` <- `ppt/slides/_rels/slide1.xml.rels`：第 1 页的关系表：图片、版式等外部引用在这里解开。
7. `ppt__slideLayouts__slideLayout1.xml` <- `ppt/slideLayouts/slideLayout1.xml`：版式：这一页默认套用的页面骨架。
8. `ppt__slideLayouts___rels__slideLayout1.xml.rels` <- `ppt/slideLayouts/_rels/slideLayout1.xml.rels`：版式的关系表：继续连到 slide master。
9. `ppt__slideMasters__slideMaster1.xml` <- `ppt/slideMasters/slideMaster1.xml`：母版：整份 PPT 更上层的公共规则。
10. `ppt__slideMasters___rels__slideMaster1.xml.rels` <- `ppt/slideMasters/_rels/slideMaster1.xml.rels`：母版的关系表：继续连到 theme。
11. `ppt__theme__theme1.xml` <- `ppt/theme/theme1.xml`：主题：颜色、字体、线条等风格变量。

如果你想把它当成一份 PPT 工程来看，最关键的链路是：

- `_rels__.rels` -> `ppt__presentation.xml`
- `ppt__presentation.xml` -> `ppt___rels__presentation.xml.rels`
- `ppt___rels__presentation.xml.rels` -> `ppt__slides__slide1.xml`
- `ppt__slides__slide1.xml` -> `ppt__slides___rels__slide1.xml.rels`
- `ppt__slides___rels__slide1.xml.rels` -> 图片文件 / 版式文件
