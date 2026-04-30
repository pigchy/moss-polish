# Moss Polish

Moss Polish is a portable `SKILL.md` skill for polishing Microsoft Word `.docx` files with real Word tracked changes and anchored comments.

It is designed for AI coding/document agents such as Codex, Claude Code, Claude.ai with code execution, GitHub Copilot, VS Code Copilot, and other tools that can load Agent Skills.

## What It Does

- Preserves the original Word document formatting.
- Applies local text edits as true Word revisions that can be accepted or rejected.
- Uses `Moss` as the default review author.
- Adds anchored Word comments when judgment, uncertainty, or factual verification is needed.
- Produces two reviewed files by default:
  - `原文件名_修订批注版.docx`
  - `原文件名_仅修订版.docx`

## Repository Layout

```text
skills/
└── moss-polish/
    ├── SKILL.md
    ├── agents/
    │   └── openai.yaml
    ├── references/
    │   └── ooxml-tracked-changes.md
    └── scripts/
        ├── apply_tracked_edits.py
        ├── strip_comments.py
        └── validate_docx.py
```

The bundled scripts use only the Python standard library.

## Install

### Codex

```bash
cp -R skills/moss-polish ~/.codex/skills/moss-polish
```

### Claude Code

```bash
cp -R skills/moss-polish ~/.claude/skills/moss-polish
```

Then invoke it directly:

```text
/moss-polish Polish this Word document using true tracked changes.
```

### Claude.ai

Upload `dist/moss-polish.zip` in Claude's custom skills interface. The ZIP contains the skill folder:

```text
moss-polish/
├── SKILL.md
├── references/
└── scripts/
```

If you want to rebuild the ZIP:

```bash
python scripts/package_skill.py
```

### GitHub Copilot / VS Code Project Skill

```bash
mkdir -p .github/skills
cp -R skills/moss-polish .github/skills/moss-polish
```

### GitHub Copilot CLI Personal Skill

```bash
mkdir -p ~/.copilot/skills
cp -R skills/moss-polish ~/.copilot/skills/moss-polish
```

## Manual Script Usage

Create an edit manifest:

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
    "type": "comment",
    "part": "word/document.xml",
    "anchor": "2023年完成全部任务",
    "comment": "请核实年份和完成口径。"
  }
]
```

Apply tracked edits and comments:

```bash
python skills/moss-polish/scripts/apply_tracked_edits.py input.docx edits.json \
  --out output_修订批注版.docx --author Moss
```

Create the no-comment version:

```bash
python skills/moss-polish/scripts/strip_comments.py output_修订批注版.docx \
  --out output_仅修订版.docx
```

Validate both files:

```bash
python skills/moss-polish/scripts/validate_docx.py output_修订批注版.docx
python skills/moss-polish/scripts/validate_docx.py output_仅修订版.docx
```

## Notes

Moss Polish intentionally separates writing judgment from Word review mechanics. Use your preferred writing or domain-specific skill to decide what the text should become, then use Moss Polish to write those edits back as true DOCX tracked changes.

The patcher is conservative. If a requested edit crosses a complex XML boundary, use a smaller anchor, split the edit into multiple operations, or add a comment instead of risking document corruption.

## License

MIT
