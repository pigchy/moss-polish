# OOXML Tracked Changes Notes

Use this reference only when the bundled scripts are insufficient and manual OOXML patching is needed.

## Required Package Parts

A `.docx` file is a ZIP package. The main body is usually `word/document.xml`; headers, footers, footnotes, and endnotes are separate XML parts such as `word/header1.xml` and `word/footnotes.xml`.

To enable tracking mode, add this element to `word/settings.xml`:

```xml
<w:trackRevisions/>
```

If `word/settings.xml` is missing, create it and add an override for `/word/settings.xml` in `[Content_Types].xml`.

## Replacement Pattern

For a true tracked replacement, delete the old visible text and insert the new visible text:

```xml
<w:del w:id="101" w:author="Moss" w:date="2026-04-30T12:00:00Z">
  <w:r>
    <w:delText>大力</w:delText>
  </w:r>
</w:del>
<w:ins w:id="102" w:author="Moss" w:date="2026-04-30T12:00:00Z">
  <w:r>
    <w:t>加快</w:t>
  </w:r>
</w:ins>
```

## Important Rules

- Use `<w:delText>` inside deletions, not `<w:t>`.
- Use `<w:t>` inside insertions.
- Preserve run properties (`w:rPr`) when cloning runs.
- Add `xml:space="preserve"` on `w:t` or `w:delText` when text has leading or trailing spaces.
- Generate fresh integer `w:id` values by scanning existing IDs first.
- Preserve existing revisions and comments unless the user explicitly asks to remove them.
- Avoid nesting revisions inside complex fields, hyperlinks, content controls, or existing revisions unless you understand that structure.

## Comments Pattern

Comments use `word/comments.xml` plus anchors in the story part:

```xml
<w:commentRangeStart w:id="3"/>
<w:r><w:t>需要核实的数据</w:t></w:r>
<w:commentRangeEnd w:id="3"/>
<w:r><w:commentReference w:id="3"/></w:r>
```

The comment body lives in `word/comments.xml`:

```xml
<w:comment w:id="3" w:author="Moss" w:date="2026-04-30T12:00:00Z">
  <w:p>
    <w:r>
      <w:t>请核实该数据口径。</w:t>
    </w:r>
  </w:p>
</w:comment>
```
