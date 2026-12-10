# DOCX Bidi Diff

A standard-library Python CLI that catches changes to direct right-to-left settings between Word documents with identical paragraph text.

## Run the demo

Requires Python 3.10 or later.

```bash
python docx_bidi_diff.py before.docx after.docx
```

Both sample documents contain the same Urdu text, `سلام دنیا`. The CLI reports two changes:

| Paragraph | Run | Setting | Before | After |
| --- | --- | --- | --- | --- |
| 1 | — | `w:bidi` | `false` | `true` |
| 1 | 1 | `w:rtl` | `null` | `true` |

In the JSON report, `null` means the setting is absent and may be inherited. An explicit `false` turns off the direct setting. Use `python make_demo.py` to regenerate the samples.

## Scope and exit codes

This CLI compares direct `w:bidi` paragraph properties and `w:rtl` properties of immediate runs in the main document body, including table paragraphs. It supports Transitional OOXML. Inherited styles, effective rendering, headers, footers, and runs inside hyperlinks and revision wrappers are outside its scope.

Paragraphs are matched by position with identical text. If Word splits or joins immediate runs, the affected paragraph appears in `skipped_run_alignment`, and its paragraph-level flag is still compared. Exit code 0 means no reported differences, 1 means a change or skipped alignment, and 2 means input could not be compared.

Run tests with `python -m unittest -v`.
