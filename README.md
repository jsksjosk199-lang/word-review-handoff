# Word Review Handoff

Before sending a Word document out, find open review threads, tracked edits and draft placeholders with their paragraph locations. The checker reads a local DOCX without changing it. Its reports omit paragraph and comment text.

## Try it locally

From a checkout, run this with Python 3.10 or newer. The checker uses the standard library.

```sh
python skills/word-review-handoff/scripts/word_handoff.py examples/partner-briefing.docx --require-clean
```

The synthetic briefing exits `1` with four findings. It locates an open comment on a sentence, an unresolved insertion, `TBD` split across ordinary Word runs, and `待确认` in a footer. See the [complete sample report](examples/sample-report.md).

## Check a handoff

```sh
python skills/word-review-handoff/scripts/word_handoff.py briefing.docx --format json --marker '[ADD FIGURE]' --require-clean
```

Default markers are `TODO`, `TBD`, `FIXME`, `待补充`, and `待确认`. Add a repeatable `--marker` for your team's literal phrases. Reports include stored Word content-control placeholders and any marker found in inspected paragraph text. Human review can distinguish a placeholder from a legitimate use of the same phrase.

Reports name the package part and its 1-based paragraph position. Paragraph order includes table cells, text boxes and blank paragraphs. For structural revision marks outside paragraphs, the package part is the available location. The JSON report adds Word's stored paragraph IDs when available.

Exit codes are `0` for a successful inventory or an empty `--require-clean` gate, `1` when that gate finds remaining items, and `2` when the input cannot be inspected. The reports also show whether Track Changes is on for future edits.

For an Agent Skills client, add [the `word-review-handoff` folder](skills/word-review-handoff/) to its skills directory. Ask, “Check the signing copy for open comments, tracked edits and draft placeholders.”

## Scope

The checker inspects the main document and related headers, footers, footnotes and endnotes. Stored Word comment extensions can group replies and mark threads done. Legacy threads without a stored done flag are counted open. The checker reports tracked markup and does not infer how accepting or rejecting each change would affect the document. It inspects the stored package and cannot see unsaved cloud or desktop review changes. Use Word or your target viewer separately to check pagination, rendering and final appearance.

References for [Word comment extraction](https://learn.microsoft.com/en-us/office/open-xml/word/how-to-retrieve-comments-from-a-word-processing-document) and [extended comment metadata](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/9660dacc-2ceb-4352-87d2-42ba1184f522).

## 中文速览

用于发出 Word 文件前检查未解决的批注、未处理的修订、内容控件占位符和自定义待办词。报告按正文、页眉页脚及脚注等文档部分定位，给出其中的段落序号。工具只读本地保存件。

## Tests

```sh
python -m unittest discover -s tests -v
```
