# meeting-agent

## Transcript to Word report

Use `transcript_to_report.py` to convert a plaintext meeting transcript into a `.docx` meeting report from a Word template.

### Supported template placeholders
Add any of these placeholders in your template document:

- `{{MEETING_TITLE}}`
- `{{MEETING_DATE}}`
- `{{ATTENDEES}}`
- `{{SUMMARY}}`
- `{{DECISIONS}}`
- `{{ACTION_ITEMS}}`
- `{{TRANSCRIPT}}`
- `{{GENERATED_AT}}`

### Example transcript format

```text
Meeting: Sprint Planning
Date: 2026-03-05
Attendees: Alice, Bob, Carol

Alice: We need to finalize priorities for the release.
Decision: Move authentication refactor to next sprint.
Action: Bob to publish revised backlog by Friday.
```

### Usage

```bash
python3 transcript_to_report.py \
  --transcript notes.txt \
  --template meeting-template.docx \
  --output reports/sprint-planning-report.docx
```

Use `--strict` to fail if no supported placeholders are found in the template.
