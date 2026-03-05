#!/usr/bin/env python3
"""Convert a meeting transcript into a Word meeting report using a DOCX template.

The template should contain placeholders like {{MEETING_TITLE}}.
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List


PLACEHOLDERS = {
    "MEETING_TITLE",
    "MEETING_DATE",
    "ATTENDEES",
    "SUMMARY",
    "DECISIONS",
    "ACTION_ITEMS",
    "TRANSCRIPT",
    "GENERATED_AT",
}


@dataclass
class MeetingData:
    title: str
    date: str
    attendees: List[str]
    summary: List[str]
    decisions: List[str]
    action_items: List[str]
    transcript_lines: List[str]


def normalize_whitespace(value: str) -> str:
    return re.sub(r"\s+", " ", value).strip()


def parse_transcript(path: Path) -> MeetingData:
    text = path.read_text(encoding="utf-8")
    raw_lines = [line.rstrip() for line in text.splitlines()]
    lines = [line for line in raw_lines if line.strip()]

    title = "Meeting Report"
    date = ""
    attendees: List[str] = []
    decisions: List[str] = []
    actions: List[str] = []
    discussion: List[str] = []

    speaker_pattern = re.compile(r"^([A-Za-z][\w .'-]{0,40}):\s*(.+)$")

    for line in lines:
        lowered = line.lower()

        if lowered.startswith("title:") or lowered.startswith("meeting:"):
            title = normalize_whitespace(line.split(":", 1)[1])
            continue
        if lowered.startswith("date:"):
            date = normalize_whitespace(line.split(":", 1)[1])
            continue
        if lowered.startswith("attendees:"):
            attendees = [normalize_whitespace(v) for v in line.split(":", 1)[1].split(",") if normalize_whitespace(v)]
            continue
        if lowered.startswith("decision:"):
            decisions.append(normalize_whitespace(line.split(":", 1)[1]))
            continue
        if lowered.startswith("action:") or lowered.startswith("action item:"):
            actions.append(normalize_whitespace(line.split(":", 1)[1]))
            continue

        m = speaker_pattern.match(line)
        if m:
            speaker, content = m.group(1), m.group(2)
            discussion.append(f"{speaker}: {normalize_whitespace(content)}")
        else:
            discussion.append(normalize_whitespace(line))

    if not date:
        date = dt.date.today().isoformat()

    if title == "Meeting Report" and discussion:
        title = discussion[0][:90]

    if not attendees:
        # Lightweight heuristic: gather unique speaker labels.
        speakers = []
        seen = set()
        for line in discussion:
            if ":" not in line:
                continue
            speaker = line.split(":", 1)[0].strip()
            if speaker and speaker not in seen:
                seen.add(speaker)
                speakers.append(speaker)
        attendees = speakers

    summary = build_summary(discussion)

    if not decisions:
        decisions = ["No explicit decisions captured in transcript."]
    if not actions:
        actions = ["No explicit action items captured in transcript."]

    return MeetingData(
        title=title,
        date=date,
        attendees=attendees,
        summary=summary,
        decisions=decisions,
        action_items=actions,
        transcript_lines=discussion,
    )


def build_summary(lines: List[str], max_points: int = 5) -> List[str]:
    """Extract lightweight summary points from discussion lines."""
    points: List[str] = []
    seen = set()

    keywords = ("need", "plan", "risk", "blocker", "deadline", "deliver", "next", "issue", "update")

    for line in lines:
        normalized = normalize_whitespace(line)
        lowered = normalized.lower()
        if len(normalized) < 20:
            continue
        if not any(k in lowered for k in keywords):
            continue
        sentence = normalized.rstrip(".") + "."
        if sentence in seen:
            continue
        seen.add(sentence)
        points.append(sentence)
        if len(points) >= max_points:
            break

    if not points:
        points = [normalize_whitespace(line).rstrip(".") + "." for line in lines[:max_points] if normalize_whitespace(line)]

    return points or ["Transcript contained no content to summarize."]


def to_template_values(data: MeetingData) -> Dict[str, str]:
    bullet = lambda items: "\n".join(f"• {item}" for item in items) if items else ""

    return {
        "MEETING_TITLE": data.title,
        "MEETING_DATE": data.date,
        "ATTENDEES": ", ".join(data.attendees) if data.attendees else "N/A",
        "SUMMARY": bullet(data.summary),
        "DECISIONS": bullet(data.decisions),
        "ACTION_ITEMS": bullet(data.action_items),
        "TRANSCRIPT": "\n".join(data.transcript_lines),
        "GENERATED_AT": dt.datetime.now().isoformat(timespec="seconds"),
    }


def replace_placeholders_in_docx(template_path: Path, output_path: Path, values: Dict[str, str]) -> None:
    with zipfile.ZipFile(template_path, "r") as zin:
        file_bytes = {name: zin.read(name) for name in zin.namelist()}

    text_targets = [
        name
        for name in file_bytes
        if name.startswith("word/") and name.endswith(".xml")
    ]

    for name in text_targets:
        xml = file_bytes[name].decode("utf-8")
        for key, value in values.items():
            xml = xml.replace(f"{{{{{key}}}}}", escape_xml(value))
        file_bytes[name] = xml.encode("utf-8")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, content in file_bytes.items():
            zout.writestr(name, content)


def escape_xml(value: str) -> str:
    return (
        value.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def validate_template_placeholders(template_path: Path) -> List[str]:
    with zipfile.ZipFile(template_path, "r") as zf:
        xml_data = ""
        for name in zf.namelist():
            if name.startswith("word/") and name.endswith(".xml"):
                xml_data += zf.read(name).decode("utf-8", errors="ignore")

    found = set(re.findall(r"\{\{([A-Z_]+)\}\}", xml_data))
    return sorted(found)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--transcript", required=True, type=Path, help="Path to plaintext transcript (.txt/.md)")
    parser.add_argument("--template", required=True, type=Path, help="Path to DOCX template")
    parser.add_argument("--output", required=True, type=Path, help="Output DOCX report file")
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Fail if template does not include any known placeholders",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    if not args.transcript.exists():
        raise SystemExit(f"Transcript file not found: {args.transcript}")
    if not args.template.exists():
        raise SystemExit(f"Template file not found: {args.template}")

    found = validate_template_placeholders(args.template)
    expected = sorted(PLACEHOLDERS.intersection(found))
    if args.strict and not expected:
        raise SystemExit(
            "No supported placeholders found in template. "
            f"Supported placeholders: {', '.join(sorted(PLACEHOLDERS))}"
        )

    data = parse_transcript(args.transcript)
    values = to_template_values(data)
    replace_placeholders_in_docx(args.template, args.output, values)

    print(f"Report written: {args.output}")
    if found:
        print(f"Detected template placeholders: {', '.join(found)}")


if __name__ == "__main__":
    main()
