#!/usr/bin/env python3
from __future__ import annotations

import argparse
import dataclasses
import re
from pathlib import Path
from typing import Any

import yaml


TIME_RE = re.compile(r"^\d{2}:\d{2}:\d{2}$")
LINE_RE = re.compile(
    r"^\s*(?P<speaker>[^\n()]+?)\((?P<time>\d{2}:\d{2}:\d{2})\)\s*[：:]\s*(?P<content>.*)$"
)


@dataclasses.dataclass
class Segment:
    speaker: str
    timecode: str
    start_sec: int
    end_sec: int
    text: str


def parse_timecode(value: str) -> int:
    if not TIME_RE.match(value):
        raise ValueError(f"Invalid timecode: {value}")
    hours, minutes, seconds = (int(part) for part in value.split(":"))
    return hours * 3600 + minutes * 60 + seconds


def normalize_text(value: str) -> str:
    return re.sub(r"\s+", " ", value).strip()


def parse_transcript(path: Path) -> list[Segment]:
    segments: list[Segment] = []
    current: dict[str, Any] | None = None
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line:
            continue
        match = LINE_RE.match(line)
        if match:
            if current is not None:
                segments.append(
                    Segment(
                        speaker=current["speaker"],
                        timecode=current["timecode"],
                        start_sec=current["start_sec"],
                        end_sec=0,
                        text=normalize_text(" ".join(current["chunks"])),
                    )
                )
            current = {
                "speaker": match.group("speaker").strip(),
                "timecode": match.group("time"),
                "start_sec": parse_timecode(match.group("time")),
                "chunks": [match.group("content").strip()],
            }
            continue
        if current is not None:
            current["chunks"].append(line)
    if current is not None:
        segments.append(
            Segment(
                speaker=current["speaker"],
                timecode=current["timecode"],
                start_sec=current["start_sec"],
                end_sec=0,
                text=normalize_text(" ".join(current["chunks"])),
            )
        )
    for index, segment in enumerate(segments):
        if index + 1 < len(segments):
            segment.end_sec = segments[index + 1].start_sec
        else:
            segment.end_sec = 24 * 3600
    return segments


def resolve_path(raw_path: str, mapping_path: Path) -> Path:
    candidate = Path(raw_path)
    if candidate.is_absolute():
        return candidate
    cwd_candidate = Path.cwd() / candidate
    if cwd_candidate.exists():
        return cwd_candidate
    mapping_candidate = mapping_path.parent / candidate
    if mapping_candidate.exists():
        return mapping_candidate
    return cwd_candidate


def collect_excerpt(
    segments: list[Segment],
    start_sec: int,
    end_sec: int,
    speaker: str | None,
) -> str:
    matched: list[str] = []
    for segment in segments:
        if segment.start_sec >= end_sec:
            break
        if segment.end_sec <= start_sec:
            continue
        if speaker and segment.speaker != speaker:
            continue
        if segment.text:
            matched.append(segment.text)
    return normalize_text(" ".join(matched))


def expand_mapping(mapping: dict[str, Any], segments: list[Segment]) -> tuple[int, list[str]]:
    updated_count = 0
    missing: list[str] = []
    for slide in mapping.get("slides", []):
        refs = slide.get("transcript_refs", [])
        for index, ref in enumerate(refs, start=1):
            start = ref.get("start")
            end = ref.get("end")
            if not isinstance(start, str) or not isinstance(end, str):
                missing.append(f"{slide.get('id', 'unknown')} ref#{index}: missing start/end")
                ref["excerpt"] = ""
                continue
            try:
                start_sec = parse_timecode(start)
                end_sec = parse_timecode(end)
            except ValueError:
                missing.append(f"{slide.get('id', 'unknown')} ref#{index}: invalid timecode")
                ref["excerpt"] = ""
                continue
            if end_sec <= start_sec:
                missing.append(f"{slide.get('id', 'unknown')} ref#{index}: end <= start")
                ref["excerpt"] = ""
                continue
            speaker = ref.get("speaker")
            excerpt = collect_excerpt(
                segments=segments,
                start_sec=start_sec,
                end_sec=end_sec,
                speaker=speaker if isinstance(speaker, str) else None,
            )
            ref["excerpt"] = excerpt
            if excerpt:
                updated_count += 1
            else:
                missing.append(f"{slide.get('id', 'unknown')} ref#{index}: no transcript hit")
    return updated_count, missing


def default_output_path(mapping_path: Path) -> Path:
    return mapping_path.with_name(f"{mapping_path.stem}_expanded{mapping_path.suffix}")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Expand ppt_transcript_map.yml by adding text excerpts for each transcript_refs range."
    )
    parser.add_argument(
        "--mapping",
        default="context_pack/mappings/ppt_transcript_map.yml",
        help="Input mapping yaml path.",
    )
    parser.add_argument(
        "--output",
        help="Output path. Default: <mapping>_expanded.yml",
    )
    parser.add_argument(
        "--inplace",
        action="store_true",
        help="Write back to the input mapping file.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    mapping_path = Path(args.mapping)
    if not mapping_path.exists():
        raise FileNotFoundError(f"Mapping file not found: {mapping_path}")

    mapping = yaml.safe_load(mapping_path.read_text(encoding="utf-8"))
    if not isinstance(mapping, dict):
        raise ValueError("Mapping YAML root must be an object")
    transcript_meta = mapping.get("transcript", {})
    if not isinstance(transcript_meta, dict) or "path" not in transcript_meta:
        raise ValueError("Mapping YAML requires transcript.path")

    transcript_path = resolve_path(str(transcript_meta["path"]), mapping_path)
    if not transcript_path.exists():
        raise FileNotFoundError(f"Transcript file not found: {transcript_path}")
    segments = parse_transcript(transcript_path)
    if not segments:
        raise ValueError("Transcript parsing returned zero segments")

    updated_count, missing = expand_mapping(mapping, segments)

    output_path = mapping_path if args.inplace else Path(args.output) if args.output else default_output_path(mapping_path)
    output_path.write_text(
        yaml.safe_dump(mapping, allow_unicode=True, sort_keys=False, width=120),
        encoding="utf-8",
    )

    refs_total = sum(len(slide.get("transcript_refs", [])) for slide in mapping.get("slides", []))
    print(f"Transcript segments: {len(segments)}")
    print(f"Transcript refs: {refs_total}")
    print(f"Refs with excerpt: {updated_count}")
    print(f"Output: {output_path}")
    if missing:
        print("Warnings:")
        for item in missing:
            print(f"- {item}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
