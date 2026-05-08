# Segmented Progress Bar for PowerPoint

[中文](README_zh.md) | English

A VBA macro that adds [Shibui Beamer](https://github.com/AmmarMian/Shibui-beamer)-style segmented progress bars to PowerPoint presentations.

## Preview

```
[████████][████░░░░]  [░░░░░░░░]  3 / 8
 ↑ Sec 1   ↑ Sec 2    ↑ Sec 3
 done       in progress  not started
```

- **Completed sections**: dimmed accent color
- **Current section**: accent color, partially filled by progress
- **Future sections**: gray background only

## Quick Start

### 1. Enable Macros

PowerPoint → File → Options → Trust Center → Trust Center Settings → Macro Settings → Enable all macros

### 2. Import VBA Code

1. Press `Alt + F11` to open VBA editor
2. File → Import File → Select `SegmentedProgressBar.bas`
3. Save as `.pptm` format

### 3. Mark Sections

1. Select a slide in PowerPoint
2. Press `Alt + F8` → Run `MarkSectionPage`
3. Choose **Yes** (Section START) or **No** (Section END)
4. Enter the section number (e.g. `1`)
5. Repeat for all section boundaries

Example marking:
```
Slide 4: SECTION_START:1
Slide 5: SECTION_END:1
Slide 6: SECTION_START:2
Slide 7: SECTION_END:2
```

### 4. Generate Progress Bars

1. Press `Alt + F8` → Run `UpdateAllProgressBars`
2. Progress bars appear on all slides covered by sections

## Available Macros

| Macro | Description |
|-------|-------------|
| `UpdateAllProgressBars` | Generate/update progress bars on all slides |
| `MarkSectionPage` | Mark current slide as section start or end |
| `ClearAllProgressBars` | Remove all progress bars |

## How It Works

### Section Marking

Marks are stored in slide notes as HTML comments:

```
&lt;!-- SECTION_START:1 --&gt;
&lt;!-- SECTION_END:1 --&gt;
```

Each `START:N` must have a matching `END:N`. Validation runs automatically when generating progress bars.

### Rendering Logic

```
For each slide covered by a section:
  1. Calculate which section it belongs to
  2. Calculate progress within that section (0.0 to 1.0)
  3. Segment width = (section slides / total slides) × available width
  4. Draw:
     - Past sections    → dimmed fill (full width)
     - Current section  → accent fill (partial width)
     - Future sections  → gray background only
  5. Page number = cumulative position / total
```

### What Gets a Progress Bar

Only slides within a marked section range get a progress bar. Slides outside all sections are left untouched.

## Customization

Edit the constants at the top of `SegmentedProgressBar.bas`:

```vba
' Position (points)
Private Const BAR_BOTTOM_MARGIN As Single = 20   ' Distance from bottom
Private Const BAR_HEIGHT As Single = 6           ' Bar height
Private Const BAR_LEFT_MARGIN As Single = 50     ' Left margin
Private Const BAR_RIGHT_MARGIN As Single = 100   ' Right margin (for page number)
Private Const SEGMENT_GAP As Single = 3          ' Gap between segments

' Accent color (RGB) - current section fill
Private Const COLOR_ACCENT_R As Integer = 160
Private Const COLOR_ACCENT_G As Integer = 0
Private Const COLOR_ACCENT_B As Integer = 0

' Dimmed color (RGB) - completed sections
Private Const COLOR_DIMMED_R As Integer = 180
Private Const COLOR_DIMMED_G As Integer = 140
Private Const COLOR_DIMMED_B As Integer = 140

' Gray color (RGB) - background
Private Const COLOR_GRAY_R As Integer = 204
Private Const COLOR_GRAY_G As Integer = 204
Private Const COLOR_GRAY_B As Integer = 204
```

## Troubleshooting

| Problem | Solution |
|---------|----------|
| Macros won't run | Check Trust Center settings, save as `.pptm` |
| Progress bar not showing | Ensure slides are within a marked section range |
| Section marks not recognized | Verify notes contain exact format: `<!-- SECTION_START:N -->` |
| Wrong page numbers | Re-run `UpdateAllProgressBars` after adding/removing slides |
| Bar position wrong | Adjust `BAR_BOTTOM_MARGIN` and `BAR_LEFT_MARGIN` |

## Inspired By

[Shibui Beamer Theme](https://github.com/AmmarMian/Shibui-beamer) by Ammar Mian — a minimalist LaTeX Beamer theme embodying the Japanese aesthetic of "shibui" (渋い): simple, subtle, and unobtrusive beauty through refined restraint.

## License

MIT
