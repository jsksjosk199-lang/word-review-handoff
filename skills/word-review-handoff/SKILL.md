---
name: word-review-handoff
description: Inspect a saved DOCX before distribution for open comment threads, tracked revisions and draft placeholders. Use when checking a Word review handoff or preparing a signing copy.
---

# Word review handoff

Run [the inspector](scripts/word_handoff.py) with Python 3.10+ on the saved DOCX. It produces a local, read-only review inventory.

```sh
python /path/to/word-review-handoff/scripts/word_handoff.py document.docx --format json
```

Use `--require-clean` only when the task asks for a clean review gate. Add any user-specified marker as `--marker "[TEXT]"`. Default text markers include TODO, TBD, FIXME, 待补充 and 待确认. A marker match still needs context when it could be valid final wording.

Group findings by review category and cite package part and paragraph number. These positions include table cells and blank paragraphs. Use a stored paragraph ID or comment ID when provided. Distinguish stored revision markup from the Track Changes setting, which controls future edits. Annotate any finding with only a part-level location. Stored done markers can resolve comment threads, and unsaved cloud or desktop state is outside the inspection.

When asked to deliver a clean copy, use the report to locate changes in the editor. Resolve substantive edits and comments according to the user's directions. Verify the resulting saved copy with a second inspection and check visual layout separately when the task requires it.
