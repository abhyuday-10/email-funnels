# .docx Generation Pattern

All three deliverables (Spaces, Long Funnel, Short Funnel) are generated as `.docx` files using the Node.js `docx` npm library. This guide contains the reusable pattern to follow.

---

## Setup

Check if `docx` is installed in the working directory:
```bash
node -e "require('docx')" 2>/dev/null && echo "installed" || npm install docx
```

The working directory for generation scripts is `/sessions/[session-id]/` (not the workspace folder). Save generated `.docx` files directly to the workspace folder (the user's mounted folder).

---

## Core Helper Functions (copy into every generation script)

```javascript
const { Document, Packer, Paragraph, TextRun, HeadingLevel, LevelFormat, AlignmentType } = require('docx');
const fs = require('fs');

const FONT = 'Arial';
const BODY_SIZE = 22;   // 11pt in half-points
const H1_SIZE = 32;     // 16pt in half-points

// Parse text with **bold** markers into TextRun array
// Use this whenever body text may contain **bold** markers
function parseRuns(text) {
  const parts = text.split('**');
  const runs = [];
  parts.forEach((part, i) => {
    if (part === '') return;
    runs.push(new TextRun({ text: part, bold: i % 2 === 1, font: FONT, size: BODY_SIZE }));
  });
  return runs;
}

// Empty spacer paragraph
function sp() {
  return new Paragraph({ children: [new TextRun({ text: '', font: FONT, size: BODY_SIZE })] });
}

// Heading 1
function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    children: [new TextRun({ text, font: FONT, size: H1_SIZE, bold: true })]
  });
}

// Plain paragraph (parses bold markers)
function para(text) {
  return new Paragraph({ children: parseRuns(text) });
}

// Bullet paragraph (parses bold markers)
function bullet(text) {
  return new Paragraph({
    numbering: { reference: 'bInline', level: 0 },
    children: parseRuns(text)
  });
}

// Numbered item: bold title + indented body + spacer
// refName allows multiple independent numbered lists (each restarts from 1)
function numberedItem(title, body, refName = 'nums') {
  return [
    new Paragraph({
      numbering: { reference: refName, level: 0 },
      children: [new TextRun({ text: title, bold: true, font: FONT, size: BODY_SIZE })]
    }),
    new Paragraph({
      indent: { left: 720 },
      children: [new TextRun({ text: body, font: FONT, size: BODY_SIZE })]
    }),
    sp()
  ];
}

// Message block: label line (bold) + body lines (auto-detects bullet lines starting with "- ")
function msg(label, body) {
  const children = [];
  children.push(new Paragraph({
    children: [new TextRun({ text: label, bold: true, font: FONT, size: BODY_SIZE })]
  }));
  body.split('\n').forEach(line => {
    const t = line.trim();
    if (t === '') {
      children.push(sp());
    } else if (t.startsWith('- ')) {
      children.push(new Paragraph({
        numbering: { reference: 'bInline', level: 0 },
        children: parseRuns(t.slice(2))
      }));
    } else {
      children.push(new Paragraph({ children: parseRuns(t) }));
    }
  });
  children.push(sp());
  children.push(new Paragraph({
    children: [new TextRun({ text: '---', font: FONT, size: BODY_SIZE, color: 'AAAAAA' })]
  }));
  children.push(sp());
  return children;
}
```

---

## Document Assembly

```javascript
// Build your sections array by pushing h1(), para(), bullet(), numberedItem(), msg() outputs
const sections = [];
// ... add your content ...

const doc = new Document({
  numbering: {
    config: [
      // Bullet list (used by bullet() and msg() for "- " lines)
      {
        reference: 'bInline',
        levels: [{
          level: 0,
          format: LevelFormat.BULLET,
          text: '-',
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      },
      // Numbered list - section 1 (restarts from 1)
      {
        reference: 'nums',
        levels: [{
          level: 0,
          format: LevelFormat.DECIMAL,
          text: '%1.',
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      },
      // Add 'nums2', 'nums3', etc. for each additional section with its own numbered list
      // that needs to restart from 1
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },  // US Letter in DXA units
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }  // 1 inch all sides
      }
    },
    children: sections
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync('/path/to/output/file.docx', buffer);
  console.log('Created successfully');
}).catch(err => { console.error(err); process.exit(1); });
```

---

## Multiple Independent Numbered Lists

If the document has multiple sections where numbered lists should each restart from 1 (e.g., Spaces document with Crisis 1-8, Opportunity 1-18, etc.), create separate numbering references:

```javascript
// In the numbering.config array, add one entry per section:
{ reference: 'nums',  levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', ... }] },
{ reference: 'nums2', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', ... }] },
{ reference: 'nums3', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', ... }] },
// etc.

// Then use the right reference for each section:
numberedItem('Title', 'Body', 'nums')   // Crisis section
numberedItem('Title', 'Body', 'nums2')  // Opportunity section
numberedItem('Title', 'Body', 'nums3')  // Doubts section
```

---

## Validation

After generating each `.docx`, run validation:
```bash
python3 /path/to/mnt/.skills/skills/docx/scripts/office/validate.py "/path/to/output.docx"
```

Expected output format: `Paragraphs: 0 → N (+N)` followed by `All validations PASSED!`

If validation fails, check:
1. All numbering references used in Paragraphs are declared in `numbering.config`
2. No undefined variables or missing imports
3. File path exists and has write permissions

---

## Formatting Rules (non-negotiable)

- **Heading 1 only** - no Heading 2, Heading 3, etc. Section dividers use H1.
- **Bold** for: label lines, key terms, the most important sentence in a message body
- **Bullet points** for: lists of 3+ parallel items
- **No tables** - if content looks like a table, convert to prose or a bulleted list
- **No extra formatting** - no colours, no highlighted text, no text boxes, no borders
- **Spacer paragraphs** - use `sp()` between sections to create visual breathing room
- **Separator lines** - use `---` in grey text (color: 'AAAAAA') between messages in funnel documents
