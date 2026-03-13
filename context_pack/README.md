# 课程素材包（Context Pack）

本文件夹用于**集中存放课程开发所需的参考材料**，避免 PDF / 图片 / 文字稿分散在仓库各处导致混乱。

## 目录结构

- `PDF/`：历史核心 PPT 的 PDF（用于复用版式/截图/结构）。
- `extracted_ppt_images/`：从 PDF 提取的逐页图片（用于快速查看版式与视觉风格）。
- `transcripts/`：上课转写文字稿（用于学习讲师语气、节奏与互动方式）。

## `extracted_ppt_images/` 命名规则（约定）

示例：`ch6_p27_41-27.png`

- `ch6`：来源（这里表示《第六章：大模型怎么用》）
- `p27_41`：该批次提取的页码范围
- `-27`：当前图片对应的具体页码

## 映射文件（PPT 页 ↔ 讲稿）

已提供两类映射文件：

- `./context_pack/mappings/ppt_transcript_map.yml`：时间段映射源文件（人工维护）。
- `./context_pack/mappings/ppt_transcript_map_expanded.yml`：自动展开后的富文本映射（含 `excerpt`）。

生成命令：

```bash
python3 tools/expand_ppt_transcript_map.py
```
