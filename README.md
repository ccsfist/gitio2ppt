# gitio2ppt

Convert a GitHub.io / MkDocs Markdown `.zip` archive into a styled PowerPoint deck (`.pptx`) and a matching self-contained HTML presentation (`.html`) with live embedded Streamlit dashboards.

## Features

- **Deterministic Slide Mapping (1 Page = 1 Slide):** Maps each Markdown page in `mkdocs.yml` (or `docs/`) directly to a slide, scaling body text dynamically between `--font-size` and `--min-font-size` rather than automatically splitting content onto `(Cont.)` slides.
- **Explicit Slide Breaks & Layout Directives:** Supports HTML comment directives (`<!-- slide-break -->`, `<!-- page-break -->`, `<!-- slide-horizontal -->`) as well as standard horizontal rules (`---`) and LaTeX/HTML page breaks to control slide boundaries and image placement.
- **Clean PowerPoint Output:** Strips unused `"Click to add..."` / `"Click to edit..."` master placeholders, sizes tables proportionally, and places slide images on the right by default (or top-stacked when `<!-- slide-horizontal -->` is used).
- **Live HTML Deck:** Generates a matching 16:9 browser presentation with Slide/Scroll view modes, print-ready page breaks, and live interactive Streamlit `<iframe>` dashboards on results slides.
- **Template Support:** Optionally inherits slide masters, branding, and logos from an existing `.pptx` template.

## Installation

```bash
pip install python-pptx Pillow lxml pyyaml
```

*(Optional — only needed if using `--capture-live` to capture fresh Streamlit screenshots for the `.pptx`:)*
```bash
pip install playwright && playwright install chromium
```

## Markdown Formatting Commands

You can control slide splits and image layout directly inside your Markdown files using HTML comments (any other standard `<!-- ... -->` comments are automatically stripped from the rendered slides):

### 1. Explicit Slide / Page Breaks
By default, one Markdown file renders as one slide. To split a single Markdown page across multiple slides, insert any of the following directives:

- `<!-- slide-break -->` (also accepts `<!-- slide -->`, `<!-- page-break -->`, `<!-- pagebreak -->`, `<!-- new-page -->`, or `<!-- newpage -->`)
- Standard Markdown horizontal rules (`---`, `***`, or `___`) or HTML `<hr>`
- LaTeX `\newpage` or `\pagebreak`
- HTML/CSS elements with `page-break-after: always` or `class="slide-break"` / `class="page-break"`

If a new section starts with an `## Heading` immediately after a break, that heading becomes the title of the new slide.

### 2. Horizontal Image Layout (`<!-- slide-horizontal -->`)
By default, images on content slides are placed on the **right side** of the slide with text on the left. Add `<!-- slide-horizontal -->` anywhere within a slide section to switch to a **top-to-bottom stacked layout**, placing the image across the top with text centered beneath it:

```markdown
## Evacuation Route Map

<!-- slide-horizontal -->

![Evacuation Route](images/route_map.png)

Primary evacuation corridors and assembly points for Zone A.
```

> **Note:** The first image in `index.md` is automatically used as the cover graphic on Slide 1 (unless overridden with `--cover-image`).

---

## Usage

### 1. Basic Conversion (Simplest)
Convert a GitHub Pages / MkDocs `.zip` archive using default settings. This generates `<zip_name>.pptx` and `<zip_name>.html` (e.g., `hoopavalley.pptx` and `hoopavalley.html`) in the current directory:

```bash
python github_zip_to_pptx.py hoopavalley.zip
```

### 2. Custom Output Filenames
Specify a custom PowerPoint filename with `-o` (the matching `.html` presentation automatically uses the same base name unless `--html` is also set):

```bash
python github_zip_to_pptx.py hoopavalley.zip -o Workshop_Deck.pptx
```

To save the `.pptx` and `.html` files to separate paths:

```bash
python github_zip_to_pptx.py hoopavalley.zip -o dist/slides.pptx --html dist/interactive.html
```

### 3. Apply a Branded PowerPoint Template
Inherit the Slide Master, color theme, and logos from an existing `.pptx` template:

```bash
python github_zip_to_pptx.py hoopavalley.zip -o Workshop_Deck.pptx \
  --template "Scenario Course_NTICCReno_October 2026.pptx"
```

### 4. Typography, Cover Image & Live Dashboard Capture
Adjust text auto-fitting bounds, override the Slide 1 cover graphic, or capture fresh screenshots of embedded Streamlit dashboards (requires Playwright):

```bash
python github_zip_to_pptx.py hoopavalley.zip -o Workshop_Deck.pptx \
  --template "Scenario Course_NTICCReno_October 2026.pptx" \
  --font-size 13 \
  --min-font-size 10 \
  --cover-image hero_banner.png \
  --capture-live
```

---

## Command-Line Options

| Option | Default | Description |
| :--- | :--- | :--- |
| `zip_file` | *(Required)* | Path to the GitHub.io / MkDocs `.zip` archive (e.g., `hoopavalley.zip`). |
| `-o`, `--output` | `<zip_file>.pptx` | Output path for the generated PowerPoint (`.pptx`) deck. Defaults to the input `.zip` filename with a `.pptx` extension. |
| `--html` | `<output>.html` | Output path for the self-contained HTML presentation. Defaults to the `-o` filename with an `.html` extension. |
| `-t`, `--template` | `None` | Reference `.pptx` template used to inherit Slide Master layouts, theme colors, and logos. |
| `--font-size` | `13.5` | Preferred body text size (in points) before auto-fit scaling is applied. |
| `--min-font-size` | `11.0` | Minimum body text size (in points) allowed when auto-fitting dense content onto a slide. |
| `--cover-image` | First image in `index.md` | Custom image path or filename inside `docs/` to use on the Slide 1 cover. |
| `--capture-live` | `False` | Uses Playwright to render and capture fresh PNG screenshots of live Streamlit `<iframe>` embeds for the `.pptx` slides. |
