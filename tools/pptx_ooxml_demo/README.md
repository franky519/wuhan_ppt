# `tools/pptx_ooxml_demo/` 目录说明

这里是 PPTX / OOXML 的演示实验目录。

- `make_pptx_from_png.py`：示例脚本，用于生成演示用 PPTX。
- `out/`：脚本跑出来的示例结果和教学版拆解文件。

补充说明：

- `out/ooxml_demo.pptx` 是最终 PPT 文件。
- `out/` 旁边的 XML 不是完整解压目录，而是从 `.pptx` 中抽出的关键部件，便于按链路学习。
- 文件名做了拍平处理，例如 `ppt/slides/_rels/slide1.xml.rels` 会显示为 `ppt__slides___rels__slide1.xml.rels`。

本目录主要帮助理解 PPTX 底层结构，不直接承载课程正文。
