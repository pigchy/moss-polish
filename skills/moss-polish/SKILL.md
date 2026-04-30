---
name: moss-polish
description: >-
  Produce polished Microsoft Word `.docx` files using real Word tracked changes
  and anchored comments. Use when a user asks an AI agent to polish, revise,
  proofread, edit, redline, or 审校/润色 a Word document while preserving original
  formatting and showing changes as Word revisions that can be accepted/rejected.
  This skill is a formatting/revision execution layer: combine it with any
  writing-style skill or user instruction that decides what the text should
  become, then use this skill to write those edits back as true DOCX tracked
  insertions/deletions and comments.
---

# Moss Polish

## Overview

Use this skill to turn text edits into true Word review markup. The output must be `.docx` files with real tracked changes, not colored text, simulated strikethrough, endnotes, or a separate rewritten copy.

This skill does not decide the document genre or writing style. If another writing skill applies, let that skill determine the revision target, then use this skill to apply the target text as local Word revisions while preserving the source document's formatting.

## Required Outputs

By default, deliver two files next to or derived from the original file name:

- `原文件名_修订批注版.docx`: preserve all existing revisions/comments and add Moss revisions/comments.
- `原文件名_仅修订版.docx`: preserve tracked changes but remove comments.

Use `Moss` as the default author for new tracked changes and comments.

## Core Rules

- Create real Word revisions by editing OOXML, usually `<w:del>`/`<w:delText>` for deletions and `<w:ins>`/`<w:t>` for insertions, with `<w:trackRevisions/>` enabled in `word/settings.xml`.
- Preserve the original file's layout and formatting: fonts, sizes, run properties, paragraph styles, numbering, tables, headers/footers, footnotes, and existing review markup.
- Preserve all existing tracked changes and comments in the annotated version. Append Moss changes with noncolliding revision/comment IDs.
- Do not accept, reject, flatten, or delete existing review markup unless the user explicitly asks.
- Never simulate revisions with color, strikethrough, brackets, or copied "before/after" blocks.
- Prefer the smallest clear edit that lets the user see exactly what changed. For `大力推进` -> `加快推进`, delete only `大力` and insert only `加快`.
- Prioritize polishing quality over edit granularity. If a sentence is logically broken or local edits would produce worse prose, replace the whole sentence as one tracked deletion/insertion.
- Do not force structural edits. Reordering paragraphs, merging/splitting paragraphs, and restructuring are allowed only when the user's task or the applicable writing skill calls for them.
- Avoid changing formatting. New text should inherit the surrounding run/paragraph/table formatting.

## Workflow

1. Make a working copy of the source `.docx`.
   - Inspect the package parts before editing.
   - Remember that text may be split across many runs; do not assume one sentence equals one `w:t`.
   - Include relevant story parts when the task applies to the whole document: body, tables, headers, footers, footnotes, endnotes, comments, and text boxes where feasible.

2. Generate an internal edit manifest before patching.
   - Do not ask the model to output only a rewritten paragraph.
   - Represent edits as local operations anchored to source text.
   - Each operation should include the part/path, exact anchor text, operation type, original text, replacement/inserted text, and optional comment text.

   Example manifest:

   ```json
   [
     {
       "type": "replace",
       "part": "word/document.xml",
       "anchor": "大力推进重点项目建设",
       "old": "大力",
       "new": "加快"
     },
     {
       "type": "insert_after",
       "part": "word/document.xml",
       "anchor": "持续优化工作机制。",
       "text": "进一步提升工作闭环管理水平。"
     },
     {
       "type": "comment",
       "part": "word/document.xml",
       "anchor": "2023年完成全部任务",
       "comment": "请核实年份和完成口径。"
     }
   ]
   ```

3. Minimize each replacement.
   - When comparing original and revised text, compute the shared prefix and suffix, then track only the changed middle span when that remains readable.
   - Prefer word/phrase-level changes for ordinary polishing.
   - Use clause/sentence-level replacement only when needed for grammar, logic, tone, or coherence.
   - Avoid paragraph-level delete/insert unless the task is a rewrite or restructure.

4. Apply true revisions.
   - Prefer the bundled script:

     ```bash
     python skills/moss-polish/scripts/apply_tracked_edits.py input.docx edits.json \
       --out 原文件名_修订批注版.docx --author Moss
     ```

   - If the script cannot safely patch a location, patch OOXML manually with the same rules or add a targeted comment instead of risking corruption.
   - For deleted visible text, use `<w:del>` containing `<w:delText>`.
   - For inserted visible text, use `<w:ins>` containing `<w:t>`.
   - Clone nearby run properties (`w:rPr`) for inserted runs and unchanged split runs.
   - Preserve `xml:space="preserve"` when text has leading/trailing spaces.
   - Generate fresh integer `w:id` values by scanning existing IDs.
   - Set `w:author="Moss"` and a current ISO timestamp on new revisions.

5. Add comments sparingly.
   - Use anchored Word comments for uncertainty, multiple valid alternatives, factual/data/source risk, structural issues not suitable for direct editing, or a larger edit that needs explanation.
   - Ordinary wording improvements do not need comments.
   - Comments must be attached near the relevant text or paragraph, not collected at the end.
   - Use author `Moss` for new comments and preserve existing comments in the annotated version.

6. Handle complex structures conservatively.
   - Preserve tables, numbering, fields, hyperlinks, headers/footers, footnotes/endnotes, text boxes, and TOCs as much as possible.
   - If an edit location is technically risky, add a targeted comment rather than corrupting structure.
   - Do not rewrite fields such as TOC/REF/PAGEREF unless the task explicitly requires field maintenance.

7. Create the no-comment version.
   - Start from the annotated reviewed DOCX.
   - Remove comments/comment anchors while preserving tracked changes:

     ```bash
     python skills/moss-polish/scripts/strip_comments.py 原文件名_修订批注版.docx \
       --out 原文件名_仅修订版.docx
     ```

   - This derivative may remove both original and Moss comments because its purpose is "仅修订版"; do not remove comments from the annotated version.

8. Validate before delivery.
   - Run:

     ```bash
     python skills/moss-polish/scripts/validate_docx.py 原文件名_修订批注版.docx
     python skills/moss-polish/scripts/validate_docx.py 原文件名_仅修订版.docx
     ```

   - When the environment has a DOCX renderer or Word/LibreOffice available, render or open the files and visually inspect for broken layout, overlap, missing text, table corruption, pagination surprises, or unreadable review markup.
   - Do not deliver based only on XML/text inspection when visual rendering is available.

## Tooling Notes

- `python-docx` is not sufficient for true tracked changes. Use OOXML patching for revisions.
- The bundled scripts use only the Python standard library so the skill can travel across Claude Code, Claude.ai code execution, GitHub Copilot, Codex, and other agents with filesystem/script access.
- The bundled patcher is intentionally conservative. If it reports an unsafe cross-structure edit, use a smaller anchor, split the edit into safer operations, or add a comment.
- See `references/ooxml-tracked-changes.md` for the OOXML patterns used by this skill.

## Quality Checklist

- The delivered files are real `.docx` documents.
- Word can show Moss changes as revisions that users can accept/reject.
- Existing revisions/comments remain in the annotated version.
- Ordinary edits are local and readable; whole-sentence replacements are used only when justified.
- Formatting is preserved, and inserted text inherits surrounding style.
- Comments are useful and restrained.
- The annotated file is named `原文件名_修订批注版.docx`.
- The no-comment file is named `原文件名_仅修订版.docx`.
- Final files have passed script validation and visual QA when rendering/opening is available.
