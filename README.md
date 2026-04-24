# docxflow

`docxflow` is a CLI for a style-first DOCX workflow: define styles first, then write content that references those styles through YAML.

## Install

Run it directly in this directory:

```powershell
python docxflow.py init spec.yaml
python docxflow.py build spec.yaml output.docx
```

Or install it as a command:

```powershell
pip install -e .
docxflow init spec.yaml
docxflow build spec.yaml output.docx
```

## Workflow

1. Define reusable numbering schemes under `numbering_definitions` when you need custom multilevel numbering
2. Define reusable styles under `styles`
3. Write document blocks under `content`
4. Reference styles from paragraphs, headings, list items, runs, and tables

## Commands

Create a starter spec:

```powershell
python docxflow.py init my-spec.yaml
```

Build a DOCX file:

```powershell
python docxflow.py build my-spec.yaml result.docx
```

Build from an existing template:

```powershell
python docxflow.py build my-spec.yaml result.docx --template template.docx
```

## Supported blocks

- `paragraph`: standard paragraph with `text` or `runs`
- `heading`: multi-level heading with `level` from `1` to `9`
- `list`: bullet or numbered list with per-item `level`
- `table`: uniform grid with column widths, repeated headers, merged cells, and rich cell content
- `page_break`: insert a page break
- `section_break`: start a new section and apply section-level settings such as page numbers

## Supported style targets

- Paragraph styles
- Character styles
- Table styles

## Numbering definitions

Custom multilevel numbering now lives in a separate top-level section:

```yaml
numbering_definitions:
  - name: report-outline
    levels:
      - level: 1
        format: chineseCounting
        text: "%1."
      - level: 2
        format: chineseCounting
        text: "(%2)"

styles:
  - name: ReportHeading1
    type: paragraph
    numbering:
      definition: report-outline
      level: 1

  - name: ReportHeading2
    type: paragraph
    numbering:
      definition: report-outline
      level: 2
```

Use this when you want the numbering rules defined once and shared by multiple paragraph styles.

## List fields

- `definition`: optional top-level numbering definition name for custom multilevel numbering
- `kind`: `"bullet"` or `"number"`
- `level`: default nesting level for the whole list
- `items`: each item can be a string or an object
- Item objects can override `level`, `style`, `text`, `runs`, and `alignment`

## Spec format

The CLI now uses YAML for specs. `init` writes a YAML starter file, and `build` reads YAML. JSON still parses in practice because YAML is a superset, but YAML is the intended format going forward.

Example:

```yaml
type: list
kind: number
items:
  - Top level item
  - text: Nested item
    level: 2
```

## Table fields

- `style`: table style name
- `alignment`: `"left"`, `"center"`, or `"right"`
- `autofit`: `true` or `false`
- `columns`: widths in inches
- `rows`: each row can be an array or an object with `cells`
- Row objects can also set `repeat_header`, `height`, and `height_rule`
- Cells can be strings or objects
- Cell objects support `text`, `runs`, `style`, `alignment`, `vertical_alignment`, `shading`, `width`, `grid_span`, and `row_span`
- Covered cells inside a merged region must be written as `null`

Example:

```yaml
type: table
style: DataTable
columns: [1.5, 2.5, 2.5]
rows:
  - repeat_header: true
    cells:
      - text: Header
        grid_span: 3
        alignment: center
      - null
      - null
  - - text: Group A
      row_span: 2
      vertical_alignment: center
    - Task 1
    - Notes
  - - null
    - Task 2
    - More notes
```

Custom numbering example:

```yaml
type: list
definition: report-outline
items:
  - text: Chapter One
    level: 1
  - text: Section One
    level: 2
```

## Notes

- YAML is the primary spec format
- Use `numbering_definitions` when you need stable custom multilevel numbering in styles or lists
- Built-in list fallback still works when you omit `definition`
- If a deeper built-in list style is missing, `docxflow` falls back to the nearest available list style
- Table merge placeholders must be `null`

## Document settings

- `document.core_properties`: metadata such as `title`, `author`, and `keywords`
- `document.default_section`: apply settings to the first section
- `document.sections`: append extra sections before content when needed

Section settings currently support:

- `margins.top|bottom|left|right`: numbers in inches or strings like `2cm`, `22pt`, `210mm`
- `page_size.width|height`: numbers in inches or strings with units
- `different_first_page`: `true` or `false`
- `page_number`: `{ "show": true, "alignment": "center", "start": 1 }`

Font specs currently support:

- `name`
- `ascii`
- `h_ansi`
- `east_asia`
- `cs`
- `size`, `bold`, `italic`, `underline`, `all_caps`, `small_caps`, `color`

Paragraph specs currently support:

- `space_before`, `space_after`, `left_indent`, `right_indent`, `first_line_indent`
- `line_spacing` for multiplier values such as `1.5`
- `line_spacing_pt` for exact spacing such as `22pt`
