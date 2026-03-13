# 映射文件说明：PPT 页 ↔ 讲稿（转写）

本目录用于维护“PPT 每一页 ↔ 讲师在讲哪一段”的对应关系，目标是让 AI 能直接读取对应内容，而不是只看到时间戳。

## 文件说明

- `ppt_transcript_map.yml`：人工维护的主映射文件，核心是 `start/end` 时间段。
- `ppt_transcript_map_expanded.yml`：自动生成文件，在每个 `transcript_refs` 下增加 `excerpt`（该时间段对应的真实转写文本）。

## 推荐工作流

1. 先在 `ppt_transcript_map.yml` 维护好 `start/end/speaker/note`。
2. 运行脚本生成富文本映射文件：

```bash
python3 tools/expand_ppt_transcript_map.py
```

3. 默认输出为 `ppt_transcript_map_expanded.yml`；如果要直接覆盖源文件可用：

```bash
python3 tools/expand_ppt_transcript_map.py --inplace
```

## 字段示例

```yml
transcript_refs:
  - start: "00:10:42"
    end: "00:12:09"
    speaker: "聂家辉"
    note: "核心心法：把 AI 当成高材生下属"
    excerpt: "首先来细讲一下核心心法……"
```
